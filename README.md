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
- **Filtro de ano/mês (data do documento)** — a barra da aba POs tem um campo
  **Ano** ("Todos os anos" ou um ano específico) que restringe os meses àquele
  ano, listados em checkboxes (ex.: Jan/2025 … Dez/2025). Em cada ano, marque
  **um ou vários** meses ou use **Todos os meses** (padrão), com o mesmo
  comportamento; combina com a busca, o filtro de competência e o "só com saldo
  a faturar".
- **Atualizar agora** — recarrega do servidor **projetos + POs + informações de
  conexão** (mês vigente e a última atualização) e reaplica a base de referência
  (`POST /api/referencia`), atualizando o **Número do Projeto** sem precisar
  reimportar o SAP. O chip "última atualização" mostra a data/hora do último
  import do SAP bem-sucedido, persistida em `state.json` (fora do banco e fora
  do Git).

### Ordenação das tabelas e ordem da aba Projetos

- **Clique no cabeçalho de qualquer coluna** para ordenar a tabela. Um novo
  clique na mesma coluna inverte o sentido (▲ crescente / ▼ decrescente; o
  indicador ↕ aparece em toda coluna ordenável).
- Colunas **numéricas** (Item, Preço líquido, A ser fornecido, Ainda a faturar
  e POs vinculadas) ordenam pelo **valor** — `1, 2, 10` e não `1, 10, 2`.
- Colunas de **texto** (Documento de compras, Contrato básico, Número do
  Projeto, Nome do serviço, Competência do pagamento, Nome do projeto) ordenam
  em ordem **alfabética** (A→Z / Z→A, sem diferenciar maiúsculas/minúsculas).
- **Data do documento** ordena cronologicamente: o `DD/MM/AAAA` exibido é
  convertido para `AAAAMMDD` antes da comparação.
- A ordenação é aplicada **sobre o resultado dos filtros** (busca, ano/mês,
  competência, só com saldo a faturar) e **não altera** os totais dos
  indicadores.
- A aba **Projetos** abre por padrão na **ordem da planilha de referência**
  (posição de cada par Contrato / Número do Projeto); projetos fora da
  referência vão para o fim, em ordem alfabética. O clique no cabeçalho
  sobrescreve essa ordem enquanto a página estiver aberta.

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

### Base de referência (Contrato → Projeto / Nome Projeto / Ciclo)

O arquivo `Referencia_Base_CGC*.xlsx` (procurado primeiro em `Files/`, depois na
raiz do projeto) mapeia `Contrato → Projeto (número)`, `Nome Projeto` e `Ciclo`.

Ela é aplicada por join de contrato (`trim(contrato_basico) = Contrato`) na
importação do SAP e em **Atualizar agora** (`POST /api/referencia`):

- `projeto` (**Número do Projeto**) e `nome_projeto` — quando o contrato tem
  **uma única** combinação (número, nome) na planilha, ela é **autoritativa** e
  sobrescreve o valor vindo do SAP. Quando o contrato tem **várias** (contrato
  multiprojeto, ex.: `5700022801` com `NSPCLA2891`, `NSPCLA2893` e `NSPNET314`),
  não há como saber a qual PO cada linha pertence: nesse caso só preenchemos
  lacunas (`-`/vazio), sem sobrescrever.
- `ciclo` — grava o ciclo do contrato (ex.: `2025 | 2026`) em
  `db_po.controle_po.ciclo`; só quando a planilha traz **um único** ciclo para o
  contrato. Fica **somente no banco de dados** (não aparece na tela nem no CSV).

O **Número do Projeto** é exibido nas abas **POs** (coluna “Número do Projeto”)
e **Projetos**. Contratos que não constam na referência permanecem como estão.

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
- `GET  /api/info` — destino da conexão (host/porta/banco/schema/tabela), total e `ultima_atualizacao`
- `GET  /api/projetos` — lista de projetos
- `GET  /api/export?data_inicio=AAAA-MM-DD&data_fim=AAAA-MM-DD` — CSV (attachment)
- `POST /api/import` — recebe `{filename, data_base64}`, salva em `Files/` e importa
  (e já aplica a base de referência)
- `POST /api/clear` — esvazia a tabela
- `POST /api/update` — atualiza projeto/competência de uma PO
- `POST /api/projetos` — cria/atualiza projeto
- `DELETE /api/projetos` — remove projeto
- `POST /api/referencia` — reaplica a base de referência
  (`Contrato → Projeto/Nome/Ciclo`); com `?leve=1` só aplica e devolve a contagem

## Requisitos

`psycopg2` e `openpyxl` (Python).
