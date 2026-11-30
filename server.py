#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Servidor local do "Controle de PO's".

Fluxo:
  - Serve o index.html em http://localhost:3080
  - GET  /api/pos     -> le db_po.controle_po e devolve JSON para a tela
  - POST /api/import  -> le o .xlsx exportado do SAP, mapeia as colunas,
                         grava em db_po.controle_po e devolve os dados atualizados
  - POST /api/clear   -> limpa a tabela (botao "Limpar tudo")

Nao precisa instalar nada: usa apenas stdlib + psycopg2 + openpyxl.
Iniciar manualmente:  python server.py
"""
import os
import re
import io
import csv
import sys
import glob
import json
import base64
import unicodedata
from datetime import datetime, date
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

import psycopg2
import psycopg2.extras
import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def _load_dotenv():
    """Carrega .env (se existir) sem dependencia externa.

    As variaveis de ambiente reais tem precedencia (setdefault nao sobrescreve
    o que ja foi definido pelo shell/PM2).
    """
    env_path = os.path.join(BASE_DIR, ".env")
    if not os.path.isfile(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, _, val = line.partition("=")
            os.environ.setdefault(key.strip(), val.strip())


_load_dotenv()

# pasta onde os arquivos importados sao salvos/lidos
FILES_DIR = os.path.join(BASE_DIR, "Files")

# ---- estado persistente do servidor (fora do banco) ----
# Guarda metadados que nao pertencem as POs, como a data/hora da ultima
# importacao do SAP (exibida no painel como "ultima atualizacao").
STATE_FILE = os.path.join(BASE_DIR, "state.json")


def _load_state():
    """Le o state.json e devolve um dict ({} se nao existir ou for invalido)."""
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as fh:
            dados = json.load(fh)
        return dados if isinstance(dados, dict) else {}
    except (FileNotFoundError, ValueError, OSError):
        return {}


def _save_state(state):
    """Grava o state.json de forma atomica (tmp + replace)."""
    tmp = STATE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(state, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, STATE_FILE)


def mark_imported():
    """Registra a data/hora local da ultima importacao do SAP bem-sucedida."""
    state = _load_state()
    state["ultima_atualizacao"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _save_state(state)
    return state["ultima_atualizacao"]


def get_ultima_atualizacao():
    """Data/hora da ultima importacao do SAP ('AAAA-MM-DD HH:MM:SS') ou None.

    Se o state.json ainda nao existir (primeira execucao desta versao) e houver
    planilhas em Files/, faz um backfill unico usando a data de modificacao do
    export mais recente (aproximacao do momento em que ele foi importado).
    """
    valor = _load_state().get("ultima_atualizacao")
    if valor:
        return valor
    # backfill unico (state.json ainda nao existia): usa o .xlsx mais recente
    # disponivel -- primeiro em Files/ (pasta de importacao) e, na falta dele,
    # na raiz do projeto -- como aproximacao do momento da importacao.
    candidatos = []
    latest = find_latest_xlsx()
    if latest:
        candidatos.append(latest)
    else:
        candidatos += [
            f for f in glob.glob(os.path.join(BASE_DIR, "*.xlsx"))
            if not os.path.basename(f).startswith("~$")
        ]
    if not candidatos:
        return None
    try:
        newest = max(candidatos, key=os.path.getmtime)
        ts = datetime.fromtimestamp(os.path.getmtime(newest)).strftime("%Y-%m-%d %H:%M:%S")
        state = _load_state()
        state["ultima_atualizacao"] = ts
        _save_state(state)
        return ts
    except OSError:
        return None

# ---- configuracao do banco (pode sobrescrever por variaveis de ambiente) ----
DB = dict(
    host=os.environ.get("DB_PGC_HOST", "10.230.43.181"),
    port=int(os.environ.get("DB_PGC_PORT", "5432")),
    user=os.environ.get("DB_PGC_USER", "jose_faria"),
    password=os.environ.get("DB_PGC_PASSWORD", ""),
    dbname=os.environ.get("DB_PGC_DATABASE", "db_gerencial"),
)

SCHEMA = "db_po"
TABLE = "controle_po"
# Modelo single-table: os dados vivem somente em db_po.controle_po.

# ---- mapeamento: CABECALHO NORMALIZADO da planilha -> CAMPO do banco ----
# IMPORTACAO = todas as colunas uteis do export "Export SAP": as 28 colunas SAP
# + as 14 colunas de controle interno (Concatenar, Projeto, Competencia, Obs,
# Status Pgto., Descricao da PO, ID HOT, PDF, Conferencia, REF NF, Status final,
# Protocolo NFS, Busca Contratos, Nome Projeto), que tambem vem no arquivo.
# Nenhuma delas e manual: o banco deve refletir exatamente a planilha.
# Fica de fora apenas APP_ONLY_COLUMNS (campos que existem so no app).
FIELD_MAP = {
    # --- identificacao da PO ---
    "documento de compras": "documento_de_compras",
    "item": "item",
    "contrato basico": "contrato_basico",
    "codigo de eliminacao": "codigo_eliminacao",
    # --- documento ---
    "tipo doc compras": "tipo_doc_compras",
    "data do documento": "data_documento",
    # --- fornecedor / contrato ---
    "no pacote": "numero_pacote",
    "fornecedor centro fornecedor": "fornecedor_centro_fornecedor",
    "nome de fornecedor": "nome_fornecedor",
    "it contrato superior": "it_contrato_superior",
    # --- material / texto ---
    "texto breve": "texto_breve",
    "material": "material",
    "grupo de mercadorias": "grupo_mercadorias",
    # --- organizacao ---
    "organizacao compras": "organizacao_compras",
    "grupo de compradores": "grupo_compradores",
    "ctg classcont": "ctg_class_cont",
    "no acompanhamento": "numero_acompanhamento",
    "centro": "centro",
    "domicilio fiscal": "domicilio_fiscal",
    # --- quantidades e precos ---
    "qtd pedido": "qtd_pedido",
    "unid prc pedido": "unid_prec_pedido",
    "num itens": "num_itens",
    "unidade preco": "unidade_preco",
    "moeda": "moeda",
    "preco liquido": "preco_liquido",
    "faturado ainda a faturar valor": "ainda_a_faturar_valor",
    "pendente a ser fornecido valor": "a_ser_fornecido_valor",
    "valor liquido pedido": "valor_liquido_pedido",
    # --- colunas de controle interno (vem na MESMA planilha, nao sao manuais) ---
    "concatenar": "concatenar",
    "busca contratos": "busca_contratos",
    "projeto": "projeto",
    "nome projeto": "nome_projeto",
    "competencia": "competencia",
    "obs": "obs",
    "status pgto": "status_pgto",
    "descricao da po": "descricao_po",
    "id hot": "id_hot",
    "pdf": "pdf",
    "conferencia": "conferencia",
    "ref nf": "ref_nf",
    "status final": "status_final",
    "protocolo nfs": "protocolo_nfs",
}

# Formato de saida das colunas que chegam como DATA no Excel.
# Competencia vem como 'mmm-yy' no arquivo (mes/ano) e a tela espera MM/AAAA
# (ehFutura/pesoComp usam a regex (\d{2})/(\d{4})).
DATE_FORMATS = {
    "competencia": "%m/%Y",
    "conferencia": "%d/%m/%Y",
}

# Cabecalho normalizado da celula que carrega a data da base (=HOJE() do Excel).
# Nao entra no FIELD_MAP: o valor existe so na primeira linha da planilha e e
# aplicado a TODAS as linhas do arquivo por import_file().
REF_HEADER = "data de referencia"

# Campos que apenas o app grava (modal de edicao da PO). A importacao nunca
# toca nestas colunas, entao uma nova base do SAP NAO sobrescreve o que foi
# digitado a mao. nome_do_servico sempre foi manual; os demais ja vieram do
# Excel em cargas antigas e a partir daqui passam a ser 100% manuais.
APP_ONLY_COLUMNS = (
    "nome_do_servico",
    "descricao_po",
    "obs",
    "id_hot",
    "pdf",
    "protocolo_nfs",
)

# ---- colunas do export CSV (mesma ordem e rotulos do arquivo "Export SAP") ----
# (coluna_no_banco, rotulo_original_no_arquivo)
EXPORT_COLUMNS = [
    ("documento_de_compras", "Documento de compras"),
    ("item", "Item"),
    ("codigo_eliminacao", "Código de eliminação"),
    ("tipo_doc_compras", "Tipo doc.compras"),
    ("data_documento", "Data do documento"),
    ("contrato_basico", "Contrato básico"),
    ("numero_pacote", "Nº pacote"),
    ("fornecedor_centro_fornecedor", "Fornecedor/centro fornecedor"),
    ("nome_fornecedor", "Nome de fornecedor"),
    ("texto_breve", "Texto breve"),
    ("qtd_pedido", "Qtd.pedido"),
    ("unid_prec_pedido", "Unid.prç.pedido"),
    ("grupo_mercadorias", "Grupo de mercadorias"),
    ("material", "Material"),
    ("organizacao_compras", "Organização compras"),
    ("grupo_compradores", "Grupo de compradores"),
    ("ctg_class_cont", "Ctg.ClassCont."),
    ("numero_acompanhamento", "Nº acompanhamento"),
    ("centro", "Centro"),
    ("it_contrato_superior", "It.contrato superior"),
    ("domicilio_fiscal", "Domicílio fiscal"),
    ("num_itens", "Núm.itens"),
    ("unidade_preco", "Unidade preço"),
    ("moeda", "Moeda"),
    ("preco_liquido", "Preço líquido"),
    ("ainda_a_faturar_valor", "Faturado / Ainda a faturar (valor)"),
    ("a_ser_fornecido_valor", "Pendente / a ser fornecido (valor"),
    ("valor_liquido_pedido", "Valor líquido pedido"),
    ("concatenar", "Concatenar"),
    ("busca_contratos", "Busca Contratos"),
    ("projeto", "Projeto"),
    ("nome_projeto", "Nome Projeto"),
    ("competencia", "Competência"),
    ("obs", "Obs.:"),
    ("status_pgto", "Status Pgto."),
    ("descricao_po", "Descrição da PO"),
    ("id_hot", "ID HOT"),
    ("pdf", "PDF"),
    ("conferencia", "Conferência"),
    ("ref_nf", "REF NF"),
    ("status_final", "Status final"),
    ("protocolo_nfs", "Protocolo NFS"),
    ("data_referencia", "Data de Referência"),
]


def get_conn():
    return psycopg2.connect(connect_timeout=8, **DB)


def ensure_table():
    """Garante a UNICA tabela: db_po.controle_po (todas as colunas sao TEXT).

    Modelo single-table: nao existem mais controle_po_aux / controle_po_arquivo.
    A coluna ``data_referencia`` guarda a data DA BASE (a data do export: celula
    "Data de Referencia" da planilha, ou a data no nome do arquivo). O
    import_file carimba esse valor em todas as linhas e o reescreve na
    reimportacao, entao a base acompanha o dia do arquivo. O DEFAULT
    current_date abaixo e apenas rede de seguranca para INSERTs sem o valor.
    """
    con = get_conn()
    cur = con.cursor()
    cur.execute("CREATE SCHEMA IF NOT EXISTS %s" % SCHEMA)
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS {s}.{t} (
            id                    BIGSERIAL PRIMARY KEY,
            documento_de_compras  TEXT,
            item                  TEXT,
            contrato_basico       TEXT,
            data_documento        TEXT,
            preco_liquido         TEXT,
            a_ser_fornecido_valor TEXT,
            ainda_a_faturar_valor TEXT,
            nome_do_servico       TEXT DEFAULT '-',
            competencia           TEXT DEFAULT '-',
            arquivo_origem        TEXT,
            data_referencia       TEXT DEFAULT to_char(current_date, 'YYYY-MM-DD'),
            codigo_eliminacao     TEXT,
            CONSTRAINT uq_controle_po UNIQUE (documento_de_compras, item, contrato_basico)
        )
        """.format(s=SCHEMA, t=TABLE)
    )
    # blindagem idempotente: garante que TODAS as colunas usadas pela importacao
    # e pelas edicoes manuais existam (cobre instalacao nova e tabela antiga).
    colunas = [
        "documento_de_compras", "item", "contrato_basico", "data_documento",
        "preco_liquido", "a_ser_fornecido_valor", "ainda_a_faturar_valor",
        "codigo_eliminacao", "codigo_imposto", "tipo_doc_compras", "ctg_doc_compras",
        "fornecedor_centro_fornecedor", "organizacao_compras", "grupo_compradores",
        "historico_pedido_docum_sol_rem", "material", "texto_breve", "grupo_mercadorias",
        "categoria_item", "categoria_item_2", "ctg_class_cont", "numero_acompanhamento",
        "centro", "deposito", "qtd_pedido", "um_pedido", "qtd_unid_gest_estoq",
        "unidade_manutencao_estoque", "moeda", "unidade_preco", "it_contrato_superior",
        "valor_fixado", "valor_global_pendente", "valor_pendente", "valor_solicitado",
        "quantidade_prevista", "qtd_prev_pendente", "qtd_solicit_anterior",
        "inicio_per_validade", "fim_validade", "a_ser_fornecida_quantidade",
        "ainda_a_faturar_quantidade", "prz_apresent_cotacao", "origem", "rfq_coletiva",
        "num_itens", "codigo_controle", "reg_info_compras", "numero_pacote",
        "grupo_liberacao", "estrat_de_liberacao", "estado_liberacao", "codigo_liberacao",
        "dep_saida_do_estq", "nome_fornecedor", "unid_prec_pedido", "domicilio_fiscal",
        "valor_liquido_pedido", "incompleto", "qtd_notificada", "numero_hierarquia",
        "numero_externo_ordenacao", "ctg_externa_hierarquia", "urgencia_necessidade",
        "prior_neces", "numero_documento_configuravel", "nome_do_servico",
        "competencia", "arquivo_origem",
        # colunas manuais novas (Excel laranja)
        "concatenar", "busca_contratos", "projeto", "nome_projeto", "ciclo", "obs",
        "status_pgto", "descricao_po", "id_hot", "pdf", "conferencia",
        "ref_nf", "status_final", "protocolo_nfs",
    ]
    for col in colunas:
        cur.execute(
            "ALTER TABLE {s}.{t} ADD COLUMN IF NOT EXISTS {c} TEXT".format(
                s=SCHEMA, t=TABLE, c=col
            )
        )
    # data_referencia: a data da base vem do proprio arquivo (ver import_file);
    # o DEFAULT so cobre INSERT feito fora da importacao.
    cur.execute(
        "ALTER TABLE {s}.{t} ADD COLUMN IF NOT EXISTS data_referencia TEXT "
        "DEFAULT to_char(current_date, 'YYYY-MM-DD')".format(s=SCHEMA, t=TABLE)
    )
    cur.execute(
        "ALTER TABLE {s}.{t} ALTER COLUMN data_referencia "
        "SET DEFAULT to_char(current_date, 'YYYY-MM-DD')".format(s=SCHEMA, t=TABLE)
    )
    # importado_em nao e mais usada (substituida por data_referencia).
    cur.execute(
        "ALTER TABLE {s}.{t} DROP COLUMN IF EXISTS importado_em".format(
            s=SCHEMA, t=TABLE
        )
    )
    con.commit()
    cur.close()
    con.close()


# ---------- normalizacao / parsing ----------
def norm(s):
    if s is None:
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.lower()
    # Remove a pontuacao usada pelos cabecalhos do SAP ("Tipo doc.compras",
    # "Ctg.ClassCont.", "Nº pacote", "Unid.prç.pedido", "Faturado / Ainda a
    # faturar (valor)"), para o mesmo campo casar independente do export.
    s = re.sub(r"[()./\-:%]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if s in ("", "-"):
        return None
    if "," in s:  # formato BR: 1.234,56
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if s in ("", "-"):
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _rows_from_xlsx_bytes(data):
    """Retorna (header_idx, col_map, linhas) a partir de bytes de um .xlsx."""
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            primeiras = list(ws.iter_rows(min_row=1, max_row=10, values_only=True))
            for hi, row in enumerate(primeiras):
                tmp = {}
                for idx, cell in enumerate(row):
                    if cell is not None and str(cell).strip():
                        tmp[norm(str(cell).strip())] = (idx, str(cell).strip())
                if len(tmp) >= 5:
                    linhas = list(ws.iter_rows(min_row=hi + 2, values_only=True))
                    return hi, tmp, linhas
        return None, None, None
    finally:
        wb.close()


def _rows_from_csv_bytes(data):
    """Retorna (header_idx, col_map, linhas) a partir de bytes de um .csv.

    col_map mapeia o CABEÇALHO NORMALIZADO -> (INDICE_DA_COLUNA, CABEÇALHO_RO),
    para TODOS os cabeçalhos do arquivo (nao so os de FIELD_MAP). O cabecalho
    cru eh guardado pra servir de chave no colunas_extra sem depender da
    normalizacao.
    """
    text = data.decode("utf-8-sig", errors="replace")
    amostra = text[:8192]
    try:
        delim = csv.Sniffer().sniff(amostra, delimiters=";,\t").delimiter
    except Exception:
        delim = ";" if amostra.count(";") >= amostra.count(",") else ","
    linhas = list(csv.reader(io.StringIO(text), delimiter=delim))
    for hi in range(min(10, len(linhas))):
        tmp = {}
        for idx, cell in enumerate(linhas[hi]):
            cell_str = "" if cell is None else str(cell).strip()
            if cell_str:
                tmp[norm(cell_str)] = (idx, cell_str)
        if any(k in FIELD_MAP for k in tmp):
            return hi, tmp, linhas[hi + 1:]
    return None, None, None


def _records_from_rows(col_map, rows):
    recs = []
    # Somente os campos realmente presentes no arquivo: se o export vier sem
    # alguma coluna, ela simplesmente nao entra no INSERT/UPDATE.
    presentes = [(k, c) for k, c in FIELD_MAP.items() if k in col_map]

    for row in rows:
        def val(header):
            item = col_map.get(header)
            if item is None:
                return None
            idx, _ = item
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        def get_str(header):
            v = val(header)
            if v is None:
                return None
            # Datas: o Excel entrega datetime; formata conforme a coluna.
            if hasattr(v, "strftime"):
                fmt = DATE_FORMATS.get(FIELD_MAP.get(header))
                return v.strftime(fmt) if fmt else str(v).strip()
            # numero inteiro guardado como float (ex.: 1958.0) -> "1958"
            if isinstance(v, float) and v.is_integer():
                return str(int(v))
            return str(v).strip()

        doc = get_str("documento de compras")
        if doc is None or doc == "":
            continue

        rec = {}
        for norm_key, db_col in presentes:
            rec[db_col] = get_str(norm_key)

        # A planilha traz uma UNICA "Data de Referencia" (formula =HOJE() na
        # primeira linha). O valor e guardado por registro so para o import_file
        # carimbar a base inteira com ele.
        if REF_HEADER in col_map:
            idx = col_map[REF_HEADER][0]
            v = row[idx] if idx is not None and idx < len(row) else None
            d = parse_date(v)
            rec["data_referencia"] = d.isoformat() if d else None

        recs.append(rec)
    return recs


def extract_records_bytes(name, data):
    """Extrai registros de um arquivo (bytes) .csv ou .xlsx."""
    ext = os.path.splitext(name)[1].lower()
    if ext == ".csv":
        _, col_map, rows = _rows_from_csv_bytes(data)
    else:
        _, col_map, rows = _rows_from_xlsx_bytes(data)
    if not col_map:
        raise ValueError("Colunas esperadas nao encontradas no arquivo.")
    return _records_from_rows(col_map, rows)


def _data_do_nome_arquivo(nome):
    """Extrai a data embutida no nome do export (ex.: 'Export SAP 27.11.2026.xlsx').

    Fallback para quando a planilha nao traz a celula "Data de Referencia".
    """
    m = re.search(r"(\d{2})[._\-/](\d{2})[._\-/](\d{4})", os.path.basename(nome or ""))
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def import_file(path):
    with open(path, "rb") as f:
        data = f.read()
    recs = extract_records_bytes(path, data)
    orig = os.path.basename(path)

    # ---- data de referencia da base (acompanha o arquivo, NAO fica congelada) ----
    # 1) celula "Data de Referencia" da planilha - o =HOJE() do Excel, que muda
    #    todo dia; 2) data no nome do arquivo; 3) data de hoje.
    # O valor e carimbado em TODAS as linhas do arquivo e entra no
    # ON CONFLICT DO UPDATE: ao importar o export do dia seguinte, a base inteira
    # passa para a nova data (inclusive as POs que ja existiam).
    ref = next((r.get("data_referencia") for r in recs if r.get("data_referencia")), None)
    fonte = "planilha (Data de Referencia)"
    if not ref:
        d = _data_do_nome_arquivo(orig)
        if d:
            ref = d.isoformat()
            fonte = "nome do arquivo"
    if not ref:
        ref = date.today().isoformat()
        fonte = "data de hoje (fallback)"

    for r in recs:
        r["arquivo_origem"] = orig
        r["data_referencia"] = ref
    con = get_conn()
    cur = con.cursor()
    if recs:
        # Todas as colunas presentes no arquivo (SAP + controle interno) +
        # arquivo_origem + data_referencia. Apenas APP_ONLY_COLUMNS fica de
        # fora: esses campos so existem no app e sao gravados pelo modal da PO.
        cols = [
            c for c in dict.fromkeys(
                list(FIELD_MAP.values()) + ["arquivo_origem", "data_referencia"]
            )
            if c in recs[0] and c not in APP_ONLY_COLUMNS
        ]
        chaves = ("documento_de_compras", "item", "contrato_basico")
        chunks = [tuple(r.get(c) for c in cols) for r in recs]
        insert_sql = (
            """
            INSERT INTO {s}.{t}
                ({columns})
            VALUES %s
            ON CONFLICT (documento_de_compras, item, contrato_basico) DO UPDATE SET
                {update_cols}
            """.format(
                s=SCHEMA,
                t=TABLE,
                columns=", ".join(cols),
                update_cols=", ".join(
                    [f"{c} = EXCLUDED.{c}" for c in cols if c not in chaves]
                )
            )
        )
        psycopg2.extras.execute_values(cur, insert_sql, chunks, page_size=1000)
        con.commit()

    cur.execute("SELECT COUNT(*) FROM {s}.{t}".format(s=SCHEMA, t=TABLE))
    total = cur.fetchone()[0]
    cur.close()
    con.close()
    return {
        "inserted": len(recs),
        "file": orig,
        "total": total,
        "data_referencia": ref,
        "origem_data": fonte,
    }


# ---------- base de referencia (Contrato -> Projeto / Nome Projeto / Ciclo) ----------
def _achar_referencia_cgc():
    """Localiza o .xlsx da base de referencia (Contrato -> Projeto/Nome/Ciclo).

    Procura primeiro em Files/ e depois na raiz do projeto, escolhendo o mais
    recente (mtime) cujo nome comece por 'Referencia_Base_CGC'.
    """
    candidatos = []
    for pasta in (FILES_DIR, BASE_DIR):
        candidatos += [
            f for f in glob.glob(os.path.join(pasta, "*.xlsx"))
            if os.path.basename(f).upper().startswith("REFERENCIA_BASE_CGC")
            and not os.path.basename(f).startswith("~$")
        ]
    if not candidatos:
        return None
    return max(candidatos, key=os.path.getmtime)


def _norm_contrato(v):
    """Normaliza o numero do contrato para comparar com contrato_basico (TEXT)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def load_referencia_cgc(path=None):
    """Le a base de referencia e devolve {contrato: {projeto, nome_projeto, ciclos}}.

    A planilha mapeia Contrato -> Projeto (numero), Nome Projeto e Ciclo, com o
    cabecalho em 'Contrato', 'Projeto', 'Nome Projeto' e 'Ciclo' (comparados por
    ``norm``). A primeira linha de titulo, se existir, e ignorada: localizamos o
    cabecalho pela presenca de 'contrato' e 'projeto'. Um mesmo contrato pode
    aparecer em varias linhas (projetos/ciclos distintos), por isso os ciclos
    sao agregados numa lista de valores unicos.
    """
    path = path or _achar_referencia_cgc()
    if not path or not os.path.exists(path):
        return {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            primeiras = list(ws.iter_rows(min_row=1, max_row=10, values_only=True))
            for hi, row in enumerate(primeiras):
                col = {}
                for idx, cell in enumerate(row):
                    if cell is not None and str(cell).strip():
                        col[norm(str(cell).strip())] = idx
                if "contrato" in col and "projeto" in col:
                    def _v(r, nome):
                        i = col.get(nome)
                        if i is None or i >= len(r):
                            return None
                        return r[i]

                    mapa = {}
                    for r in ws.iter_rows(min_row=hi + 2, values_only=True):
                        contrato = _norm_contrato(_v(r, "contrato"))
                        if not contrato:
                            continue
                        projeto = "" if _v(r, "projeto") is None else str(_v(r, "projeto")).strip()
                        nome = "" if _v(r, "nome projeto") is None else str(_v(r, "nome projeto")).strip()
                        ciclo = "" if _v(r, "ciclo") is None else str(_v(r, "ciclo")).strip()
                        d = mapa.setdefault(
                            contrato,
                            {"projeto": "", "nome_projeto": "", "ciclos": [], "pares": set()},
                        )
                        d["pares"].add((projeto, nome))
                        if not d["projeto"] and projeto:
                            d["projeto"] = projeto
                        if not d["nome_projeto"] and nome:
                            d["nome_projeto"] = nome
                        if ciclo and ciclo not in d["ciclos"]:
                            d["ciclos"].append(ciclo)
                    return mapa
        return {}
    finally:
        wb.close()


def _ordem_referencia_cgc(path=None):
    """Devolve {(contrato, numero_projeto): posicao} na planilha de referencia.

    A posicao e o numero da linha (1-based) em que o par (Contrato, Projeto)
    aparece pela primeira vez. Usada para exibir a aba Projetos na mesma ordem
    da planilha (e nao em ordem alfabetica). Contratos/projetos ausentes da
    referencia ficam de fora do dicionario (o chamador decide o fallback).
    """
    path = path or _achar_referencia_cgc()
    if not path or not os.path.exists(path):
        return {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            primeiras = list(ws.iter_rows(min_row=1, max_row=10, values_only=True))
            for hi, row in enumerate(primeiras):
                col = {}
                for idx, cell in enumerate(row):
                    if cell is not None and str(cell).strip():
                        col[norm(str(cell).strip())] = idx
                if "contrato" in col and "projeto" in col:
                    ci, pi = col["contrato"], col["projeto"]

                    def _cel(r, i):
                        return r[i] if i is not None and i < len(r) else None

                    ordem = {}
                    for pos, r in enumerate(ws.iter_rows(min_row=hi + 2, values_only=True), start=hi + 2):
                        contrato = _norm_contrato(_cel(r, ci))
                        if not contrato:
                            continue
                        v = _cel(r, pi)
                        numero = "" if v is None else str(v).strip()
                        # a primeira ocorrencia define a posicao exibida
                        ordem.setdefault((contrato, numero), pos)
                    return ordem
        return {}
    finally:
        wb.close()


def aplicar_referencia(path=None):
    """Aplica a base de referencia ao controle_po.

    - ``ciclo``: gravado a partir do Contrato. So e aplicado quando a referencia
      traz um UNICO ciclo para o contrato; se houver mais de um, nao mexe.
    - ``projeto`` / ``nome_projeto``: quando o contrato tem UMA UNICA combinacao
      (numero, nome) na referencia, a planilha e autoritativa e sobrescreve o
      valor vindo do SAP. Quando o contrato tem varias (contrato multiprojeto,
      ex.: 5700022801 com 3 projetos), nao ha como saber a qual PO cada linha
      pertence, entao apenas preenchemos lacunas ('-'/vazio) sem sobrescrever.

    O join e pelo contrato: ``trim(contrato_basico) = Contrato``. Devolve o
    total de linhas atualizadas.
    """
    ref = load_referencia_cgc(path)
    if not ref:
        return 0
    con = get_conn()
    cur = con.cursor()
    atualizadas = 0
    try:
        for contrato, dados in ref.items():
            ciclos = dados.get("ciclos") or []
            ciclo = ciclos[0] if len(ciclos) == 1 else None
            pares = dados.get("pares") or set()
            unico = len(pares) == 1
            projeto = nome = None
            if unico:
                projeto, nome = next(iter(pares))
                projeto = projeto or None
                nome = nome or None
            cur.execute(
                "UPDATE {s}.{t} SET "
                "ciclo = COALESCE(%s, ciclo), "
                "projeto = CASE "
                "  WHEN %s THEN COALESCE(NULLIF(%s, ''), projeto) "
                "  WHEN COALESCE(trim(projeto), '') IN ('', '-') "
                "    THEN COALESCE(NULLIF(%s, ''), projeto) "
                "  ELSE projeto END, "
                "nome_projeto = CASE "
                "  WHEN %s THEN COALESCE(NULLIF(%s, ''), nome_projeto) "
                "  WHEN COALESCE(trim(nome_projeto), '') IN ('', '-') "
                "    THEN COALESCE(NULLIF(%s, ''), nome_projeto) "
                "  ELSE nome_projeto END "
                "WHERE trim(contrato_basico) = %s".format(s=SCHEMA, t=TABLE),
                (
                    ciclo,
                    unico,
                    projeto or dados.get("projeto"),
                    dados.get("projeto") or None,
                    unico,
                    nome or dados.get("nome_projeto"),
                    dados.get("nome_projeto") or None,
                    contrato,
                ),
            )
            atualizadas += cur.rowcount
        con.commit()
    finally:
        cur.close()
        con.close()
    return atualizadas


def _to_cents(v):
    if v is None:
        return 0
    return int(round(float(v) * 100))


def _fmt_data(v):
    """Formata a coluna data_documento (TEXT) como DD/MM/AAAA.
    Aceita 'AAAA-MM-DD' (formato ISO gravado na importacao) e 'DD/MM/AAAA'."""
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    s = str(v).strip()
    if not s:
        return ""
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return "%s/%s/%s" % (m.group(3), m.group(2), m.group(1))
    m = re.match(r"^(\d{2})/(\d{2})/(\d{4})", s)
    if m:
        return s
    return s


def fetch_arquivos():
    """Lista as bases (arquivo_origem) importadas, com a contagem de POs.

    Modelo single-table: le a propria db_po.controle_po. A data devolvida e a
    ``data_referencia`` da base (a data do export, gravada pelo import_file),
    usada tambem para ordenar: a base mais recente vem primeiro.
    """
    con = get_conn()
    cur = con.cursor()
    try:
        cur.execute(
            """
            SELECT arquivo_origem, COUNT(*) AS qtd, MAX(data_referencia) AS ult
            FROM {s}.{t}
            WHERE arquivo_origem IS NOT NULL AND trim(arquivo_origem) <> ''
            GROUP BY arquivo_origem
            ORDER BY ult DESC NULLS LAST, arquivo_origem
            """.format(s=SCHEMA, t=TABLE)
        )
        return [
            {"arquivo": r[0], "count": r[1], "data_referencia": r[2]}
            for r in cur.fetchall()
        ]
    finally:
        cur.close()
        con.close()


# (removido) fetch_arquivos_por_po: no modelo single-table o vinculo PO<->arquivo
# vem da propria coluna arquivo_origem da tabela controle_po.




def fetch_pos(origem=None):
    """Carrega as POs da tabela unica db_po.controle_po.

    Quando 'origem' e informada, devolve apenas as POs daquele arquivo
    (coluna arquivo_origem). O projeto vem da propria tabela (nome_projeto)
    e as edicoes manuais sao preservadas por viverem na mesma linha.
    """
    con = get_conn()
    cur = con.cursor()
    filtro = ""
    params = []
    if origem:
        filtro += " AND cp.arquivo_origem = %s"
        params.append(origem)
    # Regra de eliminacao: traz somente as linhas em que codigo_eliminacao
    # NAO contem a letra L. Aplicado aqui, no SQL, para que o filtro de mes
    # (e qualquer outro recorte da tela) ja considere essa classificacao.
    # NULL e tratado como "sem L" (COALESCE) para nao perder linhas.
    filtro += " AND COALESCE(cp.codigo_eliminacao, '') NOT ILIKE '%%L%%'"
    cur.execute(
        """
        SELECT DISTINCT ON (cp.documento_de_compras, cp.item, cp.contrato_basico)
               cp.documento_de_compras, cp.item, cp.contrato_basico, cp.data_documento,
               cp.preco_liquido, cp.a_ser_fornecido_valor, cp.ainda_a_faturar_valor,
               cp.nome_do_servico, cp.competencia,
               cp.nome_projeto, cp.codigo_eliminacao, cp.arquivo_origem,
               cp.projeto,
               cp.descricao_po, cp.obs, cp.id_hot, cp.pdf, cp.protocolo_nfs
        FROM {s}.{t} cp
        WHERE 1=1 {filtro}
        ORDER BY cp.documento_de_compras, cp.item, cp.contrato_basico, cp.nome_projeto
        """.format(s=SCHEMA, t=TABLE, filtro=filtro),
        params,
    )
    rows = cur.fetchall()
    cur.close()
    con.close()

    pos = []
    for r in rows:
        arq = (r[11] or "").strip()
        pos.append(
            {
                "doc": r[0] or "",
                "item": r[1] or "",
                "contrato": r[2] or "",
                "data": _fmt_data(r[3]),
                "preco": _to_cents(r[4]),
                "aSerFornecido": _to_cents(r[5]),
                "aindaAFaturar": _to_cents(r[6]),
                "nomeServico": r[7] if r[7] is not None else "-",
                "competencia": r[8] if r[8] is not None else "-",
                "projeto": r[9] if r[9] is not None else "",
                # Numero do projeto (coluna "Projeto" da base de referencia).
                # Diferente de "projeto" (que carrega o NOME, vindo de
                # nome_projeto): aqui vai o codigo, ex.: 'NRJCLA1292'.
                "projetoNum": r[12] if r[12] is not None else "",
                # codigo de eliminacao do SAP: 'L' = PO cancelada,
                # 'S' = eliminacao parcial, '' = sem eliminacao
                "eliminacao": (r[10] or "").strip(),
                "arquivos": [arq] if arq else [],
                # campos manuais (modal da PO): a importacao do SAP nao toca
                "descricaoPo": r[13] if r[13] is not None else "",
                "obs": r[14] if r[14] is not None else "",
                "idHot": r[15] if r[15] is not None else "",
                "pdf": r[16] if r[16] is not None else "",
                "protocoloNfs": r[17] if r[17] is not None else "",
            }
        )
    return pos


def fetch_projetos():
    """Retorna os projetos (nome_projeto -> contrato) da tabela unica.

    No modelo single-table nao existe tabela auxiliar: um "projeto" e o
    rotulo ``nome_projeto`` aplicado as POs de um ``contrato_basico``.
    """
    con = get_conn()
    cur = con.cursor()
    # '-' e o marcador de "vazio" usado na planilha: precisa ficar fora da
    # lista, senao a aba Projetos exibiria ~180 linhas chamadas "-".
    cur.execute(
        """
        SELECT DISTINCT nome_projeto, contrato_basico, projeto
        FROM %s.%s
        WHERE nome_projeto IS NOT NULL
          AND trim(nome_projeto) <> ''
          AND trim(nome_projeto) <> '-'
        """ % (SCHEMA, TABLE)
    )
    rows = cur.fetchall()
    cur.close()
    con.close()
    projetos = [
        {
            "nome": r[0],
            "contrato": r[1] or "",
            "projetoNum": r[2] or "",
        }
        for r in rows if r[0]
    ]
    # A planilha de referencia e a fonte da ordem exibida na aba Projetos: cada
    # par (contrato, numero) recebe a posicao da sua primeira linha. O que nao
    # estiver na referencia vai para o fim (999999) e, entre empates, ordena por
    # nome e contrato para manter o resultado estavel.
    ordem = _ordem_referencia_cgc()
    projetos.sort(
        key=lambda p: (
            ordem.get(
                (str(p["contrato"]).strip(), str(p["projetoNum"]).strip()),
                999999,
            ),
            (p["nome"] or "").lower(),
            str(p["contrato"]).strip(),
        )
    )
    return projetos


def _norm_manual_texto(v):
    """Texto livre do modal: trim; vazio vira '-' (mesmo marcador da planilha)."""
    return (v or "").strip() or "-"


def _norm_id_hot(v):
    """ID HOT do modal: so digitos, normalizado para 4 posicoes (ex.: 0123)."""
    s = (v or "").strip()
    if not s or s == "-":
        return "-"
    if not s.isdigit():
        raise ValueError("ID HOT deve conter apenas numeros.")
    return s.zfill(4)


def _norm_pdf(v):
    """PDF do modal: aceita S/Sim e N/Nao; vazio vira '-'."""
    s = (v or "").strip().upper()
    if not s or s == "-":
        return "-"
    if s in ("S", "SIM", "1", "TRUE"):
        return "S"
    if s in ("N", "NAO", "NÃO", "0", "FALSE"):
        return "N"
    raise ValueError("PDF deve ser Sim (S) ou Nao (N).")


def update_po(doc, item, contrato, nome_servico, data_inicio, data_fim,
              descricao_po=None, obs=None, id_hot=None, pdf=None,
              protocolo_nfs=None):
    """Atualiza os campos editaveis da PO no banco.

    Alem de nome do servico e competencia (range), grava os campos manuais
    (descricao_po, obs, id_hot, pdf, protocolo_nfs), que a importacao do SAP
    NAO sobrescreve. Vazio vira '-' (mesmo marcador usado na planilha).
    Retorna o numero de linhas atualizadas.
    """
    nome_servico = (nome_servico or "").strip() or "-"
    ini = (data_inicio or "").strip()
    fim = (data_fim or "").strip()
    if ini and fim:
        competencia = "{} - {}".format(ini, fim)
    else:
        competencia = "-"
    descricao_po = _norm_manual_texto(descricao_po)
    obs = _norm_manual_texto(obs)
    id_hot = _norm_id_hot(id_hot)
    pdf = _norm_pdf(pdf)
    protocolo_nfs = _norm_manual_texto(protocolo_nfs)
    con = get_conn()
    cur = con.cursor()
    cur.execute(
        "UPDATE {s}.{t} SET nome_do_servico = %s, competencia = %s, "
        "descricao_po = %s, obs = %s, id_hot = %s, pdf = %s, protocolo_nfs = %s "
        "WHERE documento_de_compras = %s AND item = %s AND contrato_basico = %s".format(
            s=SCHEMA, t=TABLE
        ),
        (nome_servico, competencia, descricao_po, obs, id_hot, pdf, protocolo_nfs,
         doc, item, contrato),
    )
    con.commit()
    updated = cur.rowcount
    cur.close()
    con.close()
    print("[update] doc=%s item=%s contrato=%s | competencia=%s | linhas atualizadas: %s" % (
        doc, item, contrato, competencia, updated))
    return updated


def find_latest_xlsx():
    files = [f for f in glob.glob(os.path.join(FILES_DIR, "*.xlsx"))
             if not os.path.basename(f).startswith("~$")]
    if not files:
        return None
    exp = [f for f in files if os.path.basename(f).upper().startswith("EXPORT")]
    pool = exp if exp else files
    return max(pool, key=os.path.getmtime)


def fetch_export(data_inicio=None, data_fim=None):
    """Le as 43 colunas do export (SAP + controle interno + data_referencia).

    Diferente de fetch_pos, NAO aplica o filtro de eliminacao 'L': o CSV traz
    todas as POs. O filtro opcional e por data_documento (intervalo de/ate em
    AAAA-MM-DD); comparamos apenas os 10 primeiros caracteres da data para
    funcionar tanto se a coluna for TEXT quanto DATE.
    """
    con = get_conn()
    cur = con.cursor()
    cols = [c for c, _ in EXPORT_COLUMNS]
    sql = "SELECT " + ", ".join(cols) + " FROM " + SCHEMA + "." + TABLE
    cond = "left(data_documento::text, 10)"
    filtros = []
    params = []
    if data_inicio:
        filtros.append(cond + " >= %s")
        params.append(data_inicio)
    if data_fim:
        filtros.append(cond + " <= %s")
        params.append(data_fim)
    if filtros:
        sql += " WHERE " + " AND ".join(filtros)
    sql += " ORDER BY documento_de_compras, item"
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    con.close()
    return rows


class Handler(BaseHTTPRequestHandler):
    server_version = "ControlePO/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("%s - [%s] %s\n" % (self.client_address[0], self.log_date_time_string(), fmt % args))

    def _json(self, obj, status=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path, ctype):
        try:
            with open(path, "rb") as f:
                data = f.read()
        except FileNotFoundError:
            self.send_error(404, "Not Found")
            return
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        u = urlparse(self.path)
        if u.path == "/api/pos":
            try:
                origem = parse_qs(u.query).get("origem", [None])[0]
                pos = fetch_pos(origem if origem else None)
                self._json({"ok": True, "count": len(pos), "pos": pos})
            except Exception as e:
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/arquivos":
            try:
                arquivos = fetch_arquivos()
                self._json({"ok": True, "arquivos": arquivos})
            except Exception as e:
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/info":
            try:
                con = get_conn()
                cur = con.cursor()
                cur.execute("SELECT COUNT(*) FROM {s}.{t}".format(s=SCHEMA, t=TABLE))
                total = cur.fetchone()[0]
                # mes vigente: ultimo mes com dados na coluna data_documento
                # coluna eh TEXT (ex: '2026-09-09'), entao faz cast ::date antes do to_char
                cur.execute(
                    "SELECT to_char(MAX(data_documento::date), 'MM/YYYY') "
                    "FROM {s}.{t} WHERE data_documento IS NOT NULL".format(
                        s=SCHEMA, t=TABLE
                    )
                )
                mes_vigente_row = cur.fetchone()
                mes_vigente = mes_vigente_row[0] if mes_vigente_row and mes_vigente_row[0] else None
                cur.close()
                con.close()
                self._json({
                    "ok": True,
                    "host": DB["host"],
                    "port": DB["port"],
                    "database": DB["dbname"],
                    "schema": SCHEMA,
                    "table": TABLE,
                    "count": total,
                    "mes_vigente": mes_vigente,
                    "ultima_atualizacao": get_ultima_atualizacao(),
                })
            except Exception as e:
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/projetos":
            try:
                projetos = fetch_projetos()
                self._json({"ok": True, "projetos": projetos})
            except Exception as e:
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/export":
            try:
                qs = parse_qs(u.query)
                data_inicio = (qs.get("data_inicio", [""])[0] or "").strip()
                data_fim = (qs.get("data_fim", [""])[0] or "").strip()
                rows = fetch_export(data_inicio or None, data_fim or None)
                # CSV com separador ';' e BOM (acentos corretos no Excel)
                buf = io.StringIO()
                writer = csv.writer(buf, delimiter=";", lineterminator="\r\n")
                writer.writerow([label for _, label in EXPORT_COLUMNS])
                date_cols = ("data_documento", "data_referencia")
                for r in rows:
                    linha = []
                    for idx, (col, _label) in enumerate(EXPORT_COLUMNS):
                        v = r[idx]
                        if v is None:
                            linha.append("")
                        elif col in date_cols:
                            linha.append(_fmt_data(v))
                        else:
                            linha.append(str(v))
                    writer.writerow(linha)
                body = buf.getvalue().encode("utf-8-sig")
                fname = "controle_po_export.csv"
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Content-Disposition", 'attachment; filename="%s"' % fname)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path in ("/", "/index.html"):
            self._file(os.path.join(BASE_DIR, "index.html"), "text/html; charset=utf-8")
        elif u.path == "/favicon.ico":
            self.send_response(204)
            self.end_headers()
        else:
            self.send_error(404, "Not Found")

    def do_POST(self):
        u = urlparse(self.path)
        length = int(self.headers.get("Content-Length", 0) or 0)
        body = self.rfile.read(length) if length else b""
        if u.path == "/api/import":
            try:
                # Tenta ler arquivo enviado via corpo JSON (base64) ou por query ?file=
                qs = parse_qs(u.query)
                fname = qs.get("file", [None])[0]
                saved_name = None
                if body:
                    try:
                        payload = json.loads(body.decode("utf-8"))
                        data_b64 = payload.get("data_base64") or payload.get("data")
                        fname = payload.get("filename") or fname
                        if data_b64 and fname:
                            os.makedirs(FILES_DIR, exist_ok=True)
                            file_data = base64.b64decode(data_b64)
                            saved_path = os.path.join(FILES_DIR, fname)
                            with open(saved_path, "wb") as f:
                                f.write(file_data)
                            saved_name = fname
                    except Exception:
                        pass
                target = saved_name or fname or find_latest_xlsx()
                if not target:
                    self._json({"ok": False, "error": "Nenhum arquivo .xlsx encontrado na pasta Files."}, 404)
                    return
                full = target if os.path.isabs(target) else os.path.join(FILES_DIR, target)
                if not os.path.exists(full):
                    self._json({"ok": False, "error": "Arquivo nao encontrado: %s" % full}, 404)
                    return
                res = import_file(full)
                # registra a data/hora da ultima importacao do SAP (state.json),
                # devolvida tambem em /api/info como "ultima_atualizacao".
                try:
                    res["ultima_atualizacao"] = mark_imported()
                except OSError as e:
                    print("[aviso] nao foi possivel gravar state.json: %s" % e)
                # enriquece as POs com a base de referencia
                # (Contrato -> Projeto/Nome Projeto/Ciclo), se o arquivo existir.
                try:
                    res["referencia_atualizada"] = aplicar_referencia()
                except Exception as e:
                    print("[aviso] falha ao aplicar base de referencia: %s: %s"
                          % (type(e).__name__, e))
                pos = fetch_pos()
                res.update({"ok": True, "pos": pos, "count": len(pos)})
                self._json(res)
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/clear":
            try:
                con = get_conn()
                cur = con.cursor()
                cur.execute("TRUNCATE TABLE {s}.{t}".format(s=SCHEMA, t=TABLE))
                con.commit()
                cur.close()
                con.close()
                self._json({"ok": True, "cleared": True})
            except Exception as e:
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/update":
            try:
                payload = json.loads(body.decode("utf-8")) if body else {}
                doc = (payload.get("doc") or "").strip()
                if not doc:
                    self._json({"ok": False, "error": "Documento não informado."}, 400)
                    return
                updated = update_po(
                    doc,
                    (payload.get("item") or "").strip(),
                    (payload.get("contrato") or "").strip(),
                    payload.get("nome_servico"),
                    payload.get("data_inicio"),
                    payload.get("data_fim"),
                    descricao_po=payload.get("descricao_po"),
                    obs=payload.get("obs"),
                    id_hot=payload.get("id_hot"),
                    pdf=payload.get("pdf"),
                    protocolo_nfs=payload.get("protocolo_nfs"),
                )
                pos = fetch_pos()
                self._json({"ok": True, "updated": updated, "pos": pos, "count": len(pos)})
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/projetos":
            try:
                payload = json.loads(body.decode("utf-8")) if body else {}
                nome = (payload.get("nome") or "").strip()
                contrato = (payload.get("contrato") or "").strip()
                if not nome or not contrato:
                    self._json({"ok": False, "error": "Nome do projeto e contrato são obrigatórios."}, 400)
                    return
                con = get_conn()
                cur = con.cursor()
                # modelo single-table: "projeto" = rotulo nome_projeto
                # aplicado a todas as POs do contrato_basico informado.
                cur.execute(
                    """
                    UPDATE {s}.{t} SET nome_projeto = %s
                    WHERE contrato_basico = %s
                    """.format(s=SCHEMA, t=TABLE),
                    (nome, contrato),
                )
                con.commit()
                cur.close()
                con.close()
                self._json({"ok": True, "projeto": {"nome": nome, "contrato": contrato}})
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        elif u.path == "/api/referencia":
            # Reaplica a base de referencia (Contrato -> Projeto/Nome/Ciclo)
            # sem precisar reimportar o export do SAP.
            try:
                aplicado = aplicar_referencia()
                # ?leve=1: so aplica e devolve a contagem (sem o payload das POs).
                if (parse_qs(u.query).get("leve", [""])[0] or "") == "1":
                    self._json({"ok": True, "aplicado": aplicado})
                    return
                pos = fetch_pos()
                projetos = fetch_projetos()
                self._json({
                    "ok": True,
                    "aplicado": aplicado,
                    "pos": pos,
                    "count": len(pos),
                    "projetos": projetos,
                })
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        else:
            self.send_error(404, "Not Found")

    def do_DELETE(self):
        u = urlparse(self.path)
        length = int(self.headers.get("Content-Length", 0) or 0)
        body = self.rfile.read(length) if length else b""
        if u.path == "/api/projetos":
            try:
                payload = json.loads(body.decode("utf-8")) if body else {}
                nome = (payload.get("nome") or "").strip()
                contrato = (payload.get("contrato") or "").strip()
                if not nome or not contrato:
                    self._json({"ok": False, "error": "Nome e contrato são obrigatórios."}, 400)
                    return
                con = get_conn()
                cur = con.cursor()
                cur.execute(
                    """
                    UPDATE {s}.{t} SET nome_projeto = NULL
                    WHERE nome_projeto = %s AND contrato_basico = %s
                    """.format(s=SCHEMA, t=TABLE),
                    (nome, contrato),
                )
                deleted = cur.rowcount
                con.commit()
                cur.close()
                con.close()
                self._json({"ok": True, "deleted": deleted, "projeto": {"nome": nome, "contrato": contrato}})
            except Exception as e:
                import traceback
                traceback.print_exc()
                self._json({"ok": False, "error": "%s: %s" % (type(e).__name__, e)}, 500)
        else:
            self.send_error(404, "Not Found")


def main():
    port = int(os.environ.get("PORT", "3040"))
    try:
        os.makedirs(FILES_DIR, exist_ok=True)
        ensure_table()
        print("[ok] schema/tabela prontos: %s.%s" % (SCHEMA, TABLE))
    except Exception as e:
        print("[aviso] nao foi possivel preparar o banco agora: %s" % e)
    srv = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    print("Servidor em http://localhost:%d  (Ctrl+C para parar)" % port)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
