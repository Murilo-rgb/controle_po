# Controle de PO's

Painel web que lê as planilhas exportadas do SAP, grava tudo no PostgreSQL
(`db_po.controle_po`) e permite consultar, editar e **exportar** as POs.

## Arquitetura

- `server.py` — backend em Python (`ThreadingHTTPServer`) que serve o
  `index.html` e a API em `http://localhost:3040` (porta configurável por `PORT`).
- `index.html` — painel web (HTML/CSS/JS puro).
- `routes/controle_po-proxy.js` — proxy Express que publica o backend em
  `/controle_po` (o `BASE_URL` do frontend) e encaminha para a porta do backend.

> O `index.html` usa `BASE_URL = '/controle_po'`, então o acesso normal é pelo
> Express/proxy. Rodar apenas `python server.py` serve a página na porta 3040,
> mas as chamadas `/controle_po/api/*` dependem do proxy.

## Como usar

1. Configure as credenciais (veja a seção **Configuração**).
2. Inicie o servidor:

   ```
   python server.py
   ```

3. Acesse o painel pelo Express/proxy em `http://localhost:<porta-do-express>/controle_po`.

### Botões da aba POs

- **Importar dados do SAP** — importação automática: pega o `.xlsx` mais recente
  da subpasta `Files/` (prioriza arquivos cujo nome começa com `Export`) e grava
  tudo no banco (UPSERT por documento + item + contrato; reimportar não duplica).
- **Exportar CSV** — baixa um `.csv` (separador `;`, UTF-8 com BOM) com as **43
  colunas** do export SAP (42 originais + `Data de Referência`), filtrado por um
  intervalo **De / Até** sobre a `data_documento`. Ignora os filtros da tela e
  inclui **todas** as POs do período (inclusive as de código de eliminação `L`).
- Duplo clique em uma linha abre o modal de edição (projeto/contrato e competência).

## Configuração

As credenciais e a porta vêm de variáveis de ambiente. Crie um arquivo `.env`
na raiz (não versionado) a partir do exemplo:

```
copy .env.example .env
```

Variáveis:

| Variável          | Padrão           | Descrição                 |
|-------------------|------------------|---------------------------|
| `DB_PGC_HOST`     | `10.230.43.181`  | host do PostgreSQL        |
| `DB_PGC_PORT`     | `5432`           | porta do PostgreSQL       |
| `DB_PGC_USER`     | `jose_faria`     | usuário                   |
| `DB_PGC_PASSWORD` | *(vazio)*        | senha                     |
| `DB_PGC_DATABASE` | `db_gerencial`   | banco                     |
| `PORT`            | `3040`           | porta HTTP do backend     |

> O `.env` é lido automaticamente pelo `server.py` (sem dependências extras).
> Variáveis já definidas no shell/PM2 têm precedência sobre o `.env`.

## Modelo de dados

Modelo **single-table**: os dados vivem somente em `db_po.controle_po` (banco
`db_gerencial`), com as colunas em `TEXT` e restrição única
`(documento_de_compras, item, contrato_basico)`. A coluna `data_referencia`
guarda a data da base (a data do export do SAP).

### Mapeamento de colunas (arquivo → banco)

As colunas são mapeadas pelo cabeçalho normalizado do export do SAP
(acentos/maiúsculas/espaços são normalizados). Exemplos principais:

| Arquivo (cabeçalho)    | Banco (`db_po.controle_po`) |
|------------------------|-----------------------------|
| Documento de compras   | documento_de_compras        |
| Item                   | item                        |
| Contrato básico        | contrato_basico             |
| Data do documento      | data_documento              |
| Preço líquido          | preco_liquido               |
| a ser fornecido (valor)| a_ser_fornecido_valor       |
| Ainda a faturar (valor)| ainda_a_faturar_valor       |
| Data de Referência     | data_referencia             |

O CSV é lido em UTF-8 ou Latin-1/CP1252.

## Endpoints

- `GET  /` — página (`index.html`)
- `GET  /api/pos` — POs do banco (JSON)
- `GET  /api/arquivos` — bases importadas + contagem de POs
- `GET  /api/info` — destino da conexão (host/porta/banco/schema/tabela) + total
- `GET  /api/projetos` — lista de projetos
- `GET  /api/export?data_inicio=AAAA-MM-DD&data_fim=AAAA-MM-DD` — CSV (attachment)
- `POST /api/import` — recebe `{filename, data_base64}`, salva em `Files/` e importa
- `POST /api/clear` — esvazia a tabela
- `POST /api/update` — atualiza projeto/competência de uma PO
- `POST /api/projetos` — cria/atualiza projeto
- `DELETE /api/projetos` — remove projeto

## Requisitos

`psycopg2` e `openpyxl` (Python).
