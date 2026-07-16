# Preenchimento de DOCX API

API em **FastAPI** para preencher campos delimitados por chaves `{ }` em
documentos Word (`.docx`), **preservando integralmente a formatação
original de cada campo** (fonte, tamanho, cor, negrito, itálico,
sublinhado etc.).

É a versão "de produção" do notebook `preenchimento_docx.ipynb` (feito
para rodar interativamente no Google Colab): a mesma lógica de
localização de placeholders e substituição de texto em `runs` do
`python-docx` foi mantida, mas o preenchimento interativo via `input()`
foi trocado por um contrato HTTP, e o tudo foi empacotado em um
container Docker.

## Como funciona

No modelo `.docx`, qualquer trecho entre chaves é tratado como um campo,
por exemplo:

```
Nome: {Nome completo do cliente}
Data de nascimento: {Data no formato DD/MM/AAAA}
```

A API varre o documento inteiro — parágrafos do corpo, tabelas
(inclusive aninhadas), cabeçalhos e rodapés — localiza os campos e:

- **`POST /extract-fields`** — devolve a lista de rótulos únicos
  encontrados (útil para montar um formulário de preenchimento antes de
  chamar `/fill-fields`).
- **`POST /fill-fields`** — recebe o `.docx` original + um JSON
  `{rótulo: valor}` e devolve o `.docx` preenchido, com a formatação de
  cada campo idêntica à do modelo original (o texto é escrito nos
  mesmos `runs` do Word, sem criar formatação nova).

O arquivo original nunca é alterado em disco — tudo acontece em memória
durante a requisição.

## Subindo com Docker

```bash
docker compose up --build -d
```

ou, sem compose:

```bash
docker build -t docx-filler-api .
docker run -p 8000:8000 --name docx-filler-api docx-filler-api
```

A API sobe em `http://localhost:8000`. Documentação interativa (Swagger)
em `http://localhost:8000/docs`.

### Variáveis de ambiente

| Variável          | Padrão | Descrição                                             |
|-------------------|--------|---------------------------------------------------------|
| `MAX_FILE_SIZE_MB`| `20`   | Tamanho máximo aceito para o `.docx` enviado.            |
| `CORS_ORIGINS`    | `*`    | Origens permitidas, separadas por vírgula.               |
| `LOG_LEVEL`       | `INFO` | Nível de log do uvicorn/aplicação.                       |

## Endpoints

### `GET /health`
Healthcheck simples, usado também pelo `HEALTHCHECK` do Dockerfile.

### `POST /extract-fields`
Extrai os rótulos `{campo}` do documento.

```bash
curl -X POST http://localhost:8000/extract-fields \
  -F "file=@modelo.docx"
```

Resposta:
```json
{
  "fields": ["Nome completo do cliente", "Data no formato DD/MM/AAAA"],
  "count": 2
}
```

### `POST /fill-fields`
Preenche os campos e devolve o `.docx` resultante.

Parâmetros (multipart/form-data):
- `file` — o `.docx` original.
- `answers` — string JSON com o mapa `{rótulo: valor}`.
- `strict` (opcional, padrão `false`) — se `true`, retorna `422` quando
  falta resposta para algum campo do documento.
- `default` (opcional, padrão `""`) — valor usado para campos sem
  resposta, quando `strict=false`.
- `output_filename` (opcional) — nome do arquivo de saída.

```bash
curl -X POST http://localhost:8000/fill-fields \
  -F "file=@modelo.docx" \
  -F 'answers={"Nome completo do cliente":"Maria Silva","Data no formato DD/MM/AAAA":"15/07/2026"}' \
  -F "strict=true" \
  -o preenchido.docx
```

Se um rótulo do documento não tiver resposta e `strict=true`, a resposta
é `422` com o rótulo faltante:
```json
{"detail": "Falta resposta para o campo obrigatório: 'Data no formato DD/MM/AAAA'"}
```

## Rodando localmente sem Docker

```bash
pip install -r requirements.txt
uvicorn app.main:app --reload
```

## Estrutura do projeto

```
.
├── app/
│   ├── main.py          # rotas FastAPI
│   ├── docx_filler.py   # lógica de extração/preenchimento (do notebook original)
│   └── models.py        # schemas Pydantic
├── Dockerfile
├── docker-compose.yml
├── requirements.txt
└── README.md
```

## Diferenças em relação ao notebook original

- Delimitador de campo é `{rótulo}` (chaves), igual à última versão do
  notebook — havia uma versão anterior usando `<rótulo>` que foi
  descartada por conflitar com XML/HTML dentro do `.docx`.
- `input()` interativo → `answers` recebido no corpo da requisição.
- Corrigido um bug do notebook (variável `imput_nome_ de_saida_desejado`
  com nome inválido/erro de digitação, que quebrava a função `main()`).
- Adicionado modo `strict` para tornar explícito quando falta resposta
  para um campo, em vez de deixar o campo em branco silenciosamente.
- Removidas as dependências de Google Colab (`google.colab.files`).

## Melhorias possíveis (próximos passos)

Organizadas por impacto:

**Curto prazo / baixo esforço**
- **Validação de tipos por campo**: permitir anotar no próprio `{rótulo}`
  um tipo esperado (`{Data de nascimento:date}`, `{Valor:number}`) e
  validar/formatar a resposta antes de inserir no documento.
- **Endpoint único** que já recebe `file` + `answers` e devolve o
  resultado, mas também aceita `strict` fixo por padrão em produção.
- **Testes automatizados** (pytest + `TestClient` do FastAPI) cobrindo
  parágrafos, tabelas aninhadas, cabeçalho/rodapé e placeholders
  quebrados em múltiplos `runs`.
- **Rate limiting** (ex.: `slowapi`) e **autenticação por API key** para
  uso em produção.

**Médio prazo**
- **Suporte a outros locais do documento**: caixas de texto (`text
  box`), *content controls* nativos do Word e imagens/objetos incorporados,
  que a versão atual (e o notebook original) não varrem.
- **Preenchimento em lote**: endpoint que recebe um `.docx` modelo + uma
  lista de conjuntos de respostas (ex.: vindos de uma planilha) e devolve
  um `.zip` com um documento preenchido por linha.
- **Conversão opcional para PDF** após o preenchimento (via
  `libreoffice --headless` em um segundo container, ou serviço externo).
- **Persistência/rastreabilidade**: gravar em log estruturado (ou banco)
  qual conjunto de respostas gerou qual documento, atendendo ao ponto de
  "rastreabilidade" citado como limitação no notebook original.
- **Processamento assíncrono** com fila (Celery/RQ + Redis) para
  documentos grandes ou lotes, com endpoint de callback/webhook.

**Longo prazo / arquitetura**
- **Armazenamento em objeto** (S3/GCS) em vez de devolver o arquivo
  diretamente na resposta, retornando uma URL assinada — importante se
  os documentos forem grandes ou o preenchimento for assíncrono.
- **Editor de modelos**: endpoint para validar um `.docx` enviado como
  modelo (detectar chaves não fechadas, placeholders duplicados com
  formatação divergente etc.) antes de disponibilizá-lo para uso.
- **Suporte a múltiplos delimitadores configuráveis** por requisição ou
  por tenant (`{ }`, `[[ ]]`, `<< >>`), já que a regex está isolada em
  `PLACEHOLDER_PATTERN`.
- **Observabilidade**: métricas Prometheus (tempo de processamento,
  taxa de erro, tamanho médio dos arquivos) e tracing.
- **Multi-tenant / isolamento**: se a API for usada por várias equipes,
  separar limites de tamanho, autenticação e quotas por cliente.

## Limitações conhecidas (herdadas do notebook original)

- Não há suporte a chaves aninhadas (`{{...}}`).
- Apenas o padrão `{texto}` é reconhecido (configurável via
  `PLACEHOLDER_PATTERN` em `app/docx_filler.py`).
- Caixas de texto, *content controls* e imagens não são varridos —
  apenas parágrafos "comuns" de corpo, tabela, cabeçalho e rodapé.
