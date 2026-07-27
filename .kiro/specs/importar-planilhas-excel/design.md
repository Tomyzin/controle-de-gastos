# Documento de Design: Importação de Planilhas Excel

## Visão Geral

Esta funcionalidade permite que empresas importem lançamentos financeiros a partir de arquivos `.xlsx` ou `.csv`, facilitando a migração de dados já organizados em planilhas. O usuário faz upload do arquivo pelo navegador, o sistema lê as colunas, mapeia para os campos do sistema (descrição, valor, data, tipo, categoria, departamento) e insere os lançamentos em lote no banco de dados SQLite da empresa autenticada.

A implementação segue o padrão já estabelecido no projeto: backend Python puro com `http.server`, frontend HTML/CSS/JS sem frameworks, e autenticação por cookie de sessão. A leitura de `.xlsx` é feita no backend com a biblioteca `openpyxl` (sem dependências pesadas). Arquivos `.csv` são lidos com o módulo `csv` da biblioteca padrão do Python.

---

## Arquitetura

```mermaid
graph TD
    A[Usuário - Navegador] -->|Seleciona arquivo .xlsx ou .csv| B[Modal de Importação - index.html]
    B -->|FormData multipart/form-data POST /api/import| C[AppHandler.do_POST - server.py]
    C -->|Detecta extensão| D{Tipo de arquivo}
    D -->|.xlsx| E[parse_xlsx - openpyxl]
    D -->|.csv| F[parse_csv - módulo csv]
    E --> G[normalize_rows]
    F --> G
    G -->|Linhas normalizadas| H[validate_and_map_row]
    H -->|Lançamentos válidos| I[INSERT em lote - SQLite]
    H -->|Erros de linha| J[Lista de erros]
    I --> K[Resposta JSON: inseridos, erros]
    J --> K
    K -->|Atualiza UI| B
```

---

## Diagramas de Sequência

### Fluxo Principal: Upload e Importação

```mermaid
sequenceDiagram
    participant U as Usuário
    participant FE as Frontend (script.js)
    participant BE as Backend (server.py)
    participant DB as SQLite

    U->>FE: Clica em "Importar Planilha"
    FE->>FE: Abre modal de importação
    U->>FE: Seleciona arquivo .xlsx ou .csv
    FE->>FE: Exibe prévia das primeiras linhas
    U->>FE: Confirma importação
    FE->>BE: POST /api/import (multipart/form-data)
    BE->>BE: Valida sessão (cookie)
    BE->>BE: Lê e parseia arquivo
    BE->>BE: Normaliza e valida cada linha
    BE->>DB: INSERT em lote (executemany)
    DB-->>BE: Confirmação
    BE-->>FE: JSON { inserted: N, errors: [...] }
    FE->>FE: Recarrega lançamentos
    FE->>U: Exibe resultado (N inseridos, X erros)
```

### Fluxo de Erro: Arquivo Inválido

```mermaid
sequenceDiagram
    participant U as Usuário
    participant FE as Frontend (script.js)
    participant BE as Backend (server.py)

    U->>FE: Seleciona arquivo .pdf ou .txt
    FE->>FE: Valida extensão client-side
    FE->>U: Exibe erro "Formato não suportado"

    U->>FE: Seleciona .xlsx com colunas faltando
    FE->>BE: POST /api/import
    BE->>BE: Detecta colunas obrigatórias ausentes
    BE-->>FE: JSON { error: "Colunas obrigatórias não encontradas: valor, data" }
    FE->>U: Exibe mensagem de erro
```

---

## Componentes e Interfaces

### Componente 1: Endpoint de Importação (Backend)

**Propósito**: Receber o arquivo, parsear, validar e inserir os lançamentos no banco de dados.

**Interface**:
```
POST /api/import
Content-Type: multipart/form-data
Cookie: gestao_session=<token>

Body: arquivo binário (.xlsx ou .csv)

Resposta 200:
{
  "inserted": <int>,
  "errors": [
    { "row": <int>, "message": "<string>" },
    ...
  ]
}

Resposta 400:
{ "error": "<mensagem de erro>" }

Resposta 401:
{ "error": "Faca login para continuar." }
```

**Responsabilidades**:
- Autenticar o usuário via cookie de sessão
- Detectar o tipo de arquivo pela extensão
- Delegar parsing para `parse_xlsx` ou `parse_csv`
- Normalizar cabeçalhos (case-insensitive, strip de espaços)
- Validar cada linha e coletar erros sem interromper o lote
- Inserir lançamentos válidos em lote com `executemany`
- Retornar contagem de inseridos e lista de erros por linha

### Componente 2: Parser de Arquivo (Backend)

**Propósito**: Ler o arquivo binário e retornar uma lista de dicionários com os dados brutos de cada linha.

**Interface**:
```python
def parse_xlsx(file_bytes: bytes) -> list[dict]:
    """Lê arquivo .xlsx e retorna lista de dicts com cabeçalhos como chaves."""

def parse_csv(file_bytes: bytes) -> list[dict]:
    """Lê arquivo .csv (separador ; ou ,) e retorna lista de dicts."""
```

**Responsabilidades**:
- Ler o arquivo a partir de bytes (sem salvar em disco)
- Usar a primeira linha como cabeçalho
- Retornar cada linha como `dict` com chaves em minúsculas sem espaços extras
- Suportar separadores `;` e `,` no CSV (auto-detecção via `csv.Sniffer`)

### Componente 3: Validador e Mapeador de Linha (Backend)

**Propósito**: Converter uma linha bruta do arquivo para um lançamento válido do sistema.

**Interface**:
```python
def validate_and_map_row(row: dict, row_number: int) -> tuple[dict | None, str | None]:
    """
    Retorna (entry_dict, None) se válido,
    ou (None, mensagem_de_erro) se inválido.
    """
```

**Responsabilidades**:
- Mapear nomes de colunas flexíveis para campos canônicos
- Validar presença e formato de campos obrigatórios
- Normalizar valores: datas para `YYYY-MM-DD`, valores para `float`, tipo para `income`/`expense`
- Aplicar valores padrão para campos opcionais (categoria → "Outros", departamento → "Geral")
- Retornar erro descritivo com número da linha em caso de falha

### Componente 4: Modal de Importação (Frontend)

**Propósito**: Interface do usuário para selecionar o arquivo, visualizar prévia e confirmar a importação.

**Interface HTML** (elementos DOM):
```
#importModal          - container do modal (overlay)
#importFileInput      - <input type="file" accept=".xlsx,.csv">
#importPreviewTable   - tabela com prévia das primeiras 5 linhas
#importConfirmBtn     - botão "Importar"
#importCancelBtn      - botão "Cancelar"
#importResultMsg      - mensagem de resultado pós-importação
```

**Responsabilidades**:
- Validar extensão do arquivo antes do upload
- Exibir prévia das primeiras linhas (leitura client-side via FileReader para CSV, ou envio para `/api/import/preview` para XLSX)
- Enviar arquivo via `FormData` para `POST /api/import`
- Exibir resultado: "X lançamentos importados" e lista de erros por linha
- Recarregar a lista de lançamentos após importação bem-sucedida

---

## Modelos de Dados

### Mapeamento de Colunas da Planilha

O sistema aceita nomes de colunas flexíveis (case-insensitive). A tabela abaixo define os aliases reconhecidos para cada campo:

| Campo do Sistema | Aliases Aceitos na Planilha |
|---|---|
| `description` | `descricao`, `descrição`, `description`, `historico`, `histórico`, `memo` |
| `amount` | `valor`, `value`, `amount`, `quantia`, `preco`, `preço` |
| `date` | `data`, `date`, `dt`, `vencimento` |
| `type` | `tipo`, `type` |
| `category` | `categoria`, `category` |
| `department` | `departamento`, `department`, `depto`, `setor` |

### Normalização de Valores

```python
# Tipo (campo `type`)
TIPO_MAP = {
    "despesa": "expense", "expense": "expense", "saida": "expense",
    "saída": "expense", "d": "expense", "s": "expense",
    "receita": "income", "income": "income", "entrada": "income",
    "e": "income", "r": "income",
}

# Categorias válidas
VALID_CATEGORIES = {
    "Operacional", "Salarios", "Impostos",
    "Fornecedores", "Marketing", "Vendas", "Outros"
}

# Departamentos válidos
VALID_DEPARTMENTS = {
    "Geral", "Administrativo", "Financeiro", "Operacoes",
    "Comercial", "Marketing", "Recursos Humanos", "Tecnologia"
}

# Formatos de data aceitos
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"]
```

### Estrutura de Resposta da API

```python
# Sucesso parcial ou total
{
    "inserted": 42,          # int: lançamentos inseridos com sucesso
    "errors": [              # list: linhas com erro (pode ser vazia)
        {
            "row": 3,        # int: número da linha no arquivo (1-indexed, sem cabeçalho)
            "message": "Valor inválido: 'abc'"  # str: descrição do erro
        }
    ]
}

# Erro fatal (arquivo inválido, sem autenticação, etc.)
{
    "error": "Colunas obrigatórias não encontradas: valor, data"
}
```

---

## Pseudocódigo Algorítmico

### Algoritmo Principal: handle_import()

```python
ALGORITMO handle_import(request):
    ENTRADA: request HTTP com arquivo multipart
    SAÍDA: JSON com { inserted, errors } ou { error }

    INÍCIO
        # 1. Autenticação
        user ← require_user(request)
        SE user É None ENTÃO
            RETORNAR erro 401
        FIM SE

        # 2. Leitura do arquivo
        file_bytes, filename ← read_multipart(request)
        SE file_bytes É None ENTÃO
            RETORNAR erro 400 "Nenhum arquivo enviado."
        FIM SE

        # 3. Detecção de tipo
        ext ← filename.lower().rsplit('.', 1)[-1]
        SE ext = 'xlsx' ENTÃO
            rows ← parse_xlsx(file_bytes)
        SENÃO SE ext = 'csv' ENTÃO
            rows ← parse_csv(file_bytes)
        SENÃO
            RETORNAR erro 400 "Formato não suportado. Use .xlsx ou .csv."
        FIM SE

        # 4. Verificação de colunas obrigatórias
        SE rows ESTÁ VAZIO ENTÃO
            RETORNAR erro 400 "Arquivo vazio ou sem dados."
        FIM SE

        missing ← check_required_columns(rows[0].keys())
        SE missing NÃO ESTÁ VAZIO ENTÃO
            RETORNAR erro 400 f"Colunas obrigatórias não encontradas: {missing}"
        FIM SE

        # 5. Validação e mapeamento em lote
        valid_entries ← []
        errors ← []

        PARA CADA (i, row) EM enumerate(rows, start=1) FAÇA
            entry, error ← validate_and_map_row(row, i)
            SE error NÃO É None ENTÃO
                errors.append({ "row": i, "message": error })
            SENÃO
                valid_entries.append((
                    user["company_id"],
                    entry["description"],
                    entry["amount"],
                    entry["date"],
                    entry["type"],
                    entry["category"],
                    entry["department"]
                ))
            FIM SE
        FIM PARA

        # 6. Inserção em lote
        SE valid_entries NÃO ESTÁ VAZIO ENTÃO
            COM get_db() COMO db:
                db.executemany(
                    "INSERT INTO entries (company_id, description, amount, date, type, category, department)
                     VALUES (?, ?, ?, ?, ?, ?, ?)",
                    valid_entries
                )
        FIM SE

        RETORNAR { "inserted": len(valid_entries), "errors": errors }
    FIM
```

**Pré-condições:**
- Usuário autenticado com sessão válida
- Arquivo enviado via multipart/form-data
- Extensão do arquivo é `.xlsx` ou `.csv`

**Pós-condições:**
- Todos os lançamentos válidos foram inseridos no banco com o `company_id` correto
- Lançamentos inválidos não foram inseridos
- A resposta contém a contagem exata de inseridos e a lista completa de erros

**Invariante de loop:**
- A cada iteração, `len(valid_entries) + len(errors) = i` (toda linha é classificada como válida ou com erro)

---

### Algoritmo: validate_and_map_row()

```python
ALGORITMO validate_and_map_row(row: dict, row_number: int):
    ENTRADA: row (dict com dados brutos), row_number (int)
    SAÍDA: (entry_dict, None) se válido | (None, mensagem_erro) se inválido

    INÍCIO
        # Mapeamento de colunas (case-insensitive)
        normalized ← normalize_column_names(row)

        # Descrição
        description ← normalized.get("description", "").strip()
        SE description ESTÁ VAZIO ENTÃO
            RETORNAR (None, "Linha {row_number}: descrição ausente ou vazia.")
        FIM SE

        # Valor
        raw_amount ← normalized.get("amount", "")
        TENTE
            amount ← float(raw_amount.replace(",", ".").replace("R$", "").strip())
            SE amount <= 0 ENTÃO
                RETORNAR (None, "Linha {row_number}: valor deve ser maior que zero.")
            FIM SE
        EXCETO ValueError:
            RETORNAR (None, "Linha {row_number}: valor inválido '{raw_amount}'.")
        FIM TENTE

        # Data
        raw_date ← normalized.get("date", "").strip()
        date ← try_parse_date(raw_date)
        SE date É None ENTÃO
            RETORNAR (None, "Linha {row_number}: data inválida '{raw_date}'.")
        FIM SE

        # Tipo
        raw_type ← normalized.get("type", "despesa").strip().lower()
        entry_type ← TIPO_MAP.get(raw_type)
        SE entry_type É None ENTÃO
            RETORNAR (None, "Linha {row_number}: tipo inválido '{raw_type}'. Use 'receita' ou 'despesa'.")
        FIM SE

        # Categoria (opcional, padrão "Outros")
        raw_category ← normalized.get("category", "Outros").strip()
        category ← find_closest_category(raw_category) OU "Outros"

        # Departamento (opcional, padrão "Geral")
        raw_dept ← normalized.get("department", "Geral").strip()
        department ← find_closest_department(raw_dept) OU "Geral"

        RETORNAR ({
            "description": description,
            "amount": amount,
            "date": date,
            "type": entry_type,
            "category": category,
            "department": department
        }, None)
    FIM
```

**Pré-condições:**
- `row` é um dicionário com pelo menos as chaves mapeadas para `description`, `amount` e `date`
- `row_number` é um inteiro positivo representando a posição da linha no arquivo

**Pós-condições:**
- Se retornar `(entry_dict, None)`: todos os campos do dict são válidos e prontos para INSERT
- Se retornar `(None, mensagem)`: a mensagem contém o número da linha e descrição clara do problema
- Nenhuma mutação no `row` original

---

### Algoritmo: parse_multipart()

```python
ALGORITMO parse_multipart(handler):
    ENTRADA: handler (AppHandler com headers e rfile)
    SAÍDA: (file_bytes: bytes, filename: str) | (None, None)

    INÍCIO
        content_type ← handler.headers.get("Content-Type", "")
        SE "multipart/form-data" NÃO ESTÁ EM content_type ENTÃO
            RETORNAR (None, None)
        FIM SE

        boundary ← extrair boundary do content_type
        content_length ← int(handler.headers.get("Content-Length", 0))
        body ← handler.rfile.read(content_length)

        # Parsear partes do multipart manualmente
        PARA CADA parte EM split_multipart(body, boundary) FAÇA
            SE parte contém 'filename=' ENTÃO
                filename ← extrair filename dos headers da parte
                file_bytes ← extrair corpo binário da parte
                RETORNAR (file_bytes, filename)
            FIM SE
        FIM PARA

        RETORNAR (None, None)
    FIM
```

---

## Funções-Chave com Especificações Formais

### `parse_xlsx(file_bytes: bytes) -> list[dict]`

```python
def parse_xlsx(file_bytes: bytes) -> list[dict]:
    """
    Lê um arquivo .xlsx a partir de bytes e retorna lista de dicts.
    Usa openpyxl com read_only=True para eficiência.
    """
```

**Pré-condições:**
- `file_bytes` é um arquivo `.xlsx` válido (magic bytes PK\x03\x04)
- `len(file_bytes) > 0`
- `len(file_bytes) <= 10 * 1024 * 1024` (limite de 10 MB)

**Pós-condições:**
- Retorna lista de dicts onde cada dict representa uma linha de dados
- As chaves dos dicts são os valores da primeira linha (cabeçalho), em minúsculas e sem espaços extras
- Células vazias são representadas como string vazia `""`
- Datas do Excel são convertidas para string no formato `"YYYY-MM-DD"`

**Invariante de loop:**
- Todas as linhas processadas têm o mesmo conjunto de chaves (baseado no cabeçalho)

---

### `parse_csv(file_bytes: bytes) -> list[dict]`

```python
def parse_csv(file_bytes: bytes) -> list[dict]:
    """
    Lê um arquivo .csv a partir de bytes.
    Auto-detecta separador (vírgula ou ponto-e-vírgula) via csv.Sniffer.
    Tenta decodificação em UTF-8, depois latin-1.
    """
```

**Pré-condições:**
- `file_bytes` é um arquivo de texto CSV válido
- Primeira linha contém cabeçalhos
- Separador é `,` ou `;`

**Pós-condições:**
- Retorna lista de dicts com chaves normalizadas (minúsculas, sem espaços)
- Encoding detectado automaticamente (UTF-8 com BOM, UTF-8, latin-1)
- Linhas completamente vazias são ignoradas

---

### `check_required_columns(column_names: set) -> list[str]`

```python
def check_required_columns(column_names: set) -> list[str]:
    """
    Verifica se as colunas obrigatórias estão presentes.
    Retorna lista de campos obrigatórios ausentes (vazia se tudo OK).
    """
```

**Pré-condições:**
- `column_names` é um conjunto de strings com os nomes das colunas do arquivo

**Pós-condições:**
- Retorna lista vazia se todas as colunas obrigatórias (`description`, `amount`, `date`) estão mapeáveis
- Retorna lista com os nomes dos campos faltantes caso contrário
- Não modifica `column_names`

---

## Exemplo de Uso

### Planilha de Entrada (exemplo .xlsx ou .csv)

```
descricao;valor;data;tipo;categoria;departamento
Internet da matriz;299.90;01/03/2025;despesa;Operacional;Tecnologia
Salário dev;8500.00;05/03/2025;despesa;Salarios;Tecnologia
Venda produto X;15000.00;10/03/2025;receita;Vendas;Comercial
Nota fiscal errada;abc;15/03/2025;despesa;Fornecedores;Financeiro
```

### Resposta da API

```json
{
    "inserted": 3,
    "errors": [
        {
            "row": 4,
            "message": "Linha 4: valor inválido 'abc'."
        }
    ]
}
```

### Chamada Frontend

```javascript
async function importFile(file) {
    const formData = new FormData();
    formData.append("file", file);

    const response = await fetch("/api/import", {
        method: "POST",
        credentials: "same-origin",
        body: formData,  // sem Content-Type manual (browser define boundary)
    });

    const data = await response.json();

    if (!response.ok) {
        throw new Error(data.error || "Erro na importação.");
    }

    return data;  // { inserted: N, errors: [...] }
}
```

---

## Propriedades de Correção

1. **Isolamento por empresa**: Para todo arquivo importado, todos os lançamentos inseridos têm `company_id = user.company_id`. Nenhum lançamento de outra empresa é afetado.

2. **Atomicidade parcial**: Se N linhas são válidas e M são inválidas, exatamente N lançamentos são inseridos e M erros são reportados. `N + M = total_de_linhas`.

3. **Idempotência de validação**: Chamar `validate_and_map_row(row, i)` múltiplas vezes com os mesmos argumentos sempre retorna o mesmo resultado.

4. **Preservação de dados existentes**: A importação nunca modifica ou exclui lançamentos já existentes no banco.

5. **Autenticação obrigatória**: Requisições sem cookie de sessão válido sempre retornam 401, sem processar o arquivo.

6. **Limite de tamanho**: Arquivos maiores que 10 MB são rejeitados com erro 400 antes do parsing.

7. **Normalização de tipo**: Para todo valor de tipo aceito (ex: "Despesa", "DESPESA", "d", "saida"), o campo `type` inserido no banco é sempre `"expense"` ou `"income"`.

---

## Tratamento de Erros

### Cenário 1: Arquivo com formato inválido

**Condição**: Extensão diferente de `.xlsx` ou `.csv`, ou arquivo corrompido  
**Resposta**: HTTP 400 `{ "error": "Formato não suportado. Use .xlsx ou .csv." }`  
**Recuperação**: Usuário seleciona outro arquivo

### Cenário 2: Colunas obrigatórias ausentes

**Condição**: Arquivo não contém colunas mapeáveis para `description`, `amount` ou `date`  
**Resposta**: HTTP 400 `{ "error": "Colunas obrigatórias não encontradas: valor, data" }`  
**Recuperação**: Usuário ajusta a planilha e tenta novamente

### Cenário 3: Linhas com dados inválidos

**Condição**: Algumas linhas têm valores inválidos (valor não numérico, data inválida, etc.)  
**Resposta**: HTTP 200 `{ "inserted": N, "errors": [{ "row": X, "message": "..." }] }`  
**Recuperação**: Linhas válidas são inseridas; usuário corrige as linhas com erro e reimporta

### Cenário 4: Arquivo vazio

**Condição**: Arquivo enviado não contém linhas de dados (apenas cabeçalho ou completamente vazio)  
**Resposta**: HTTP 400 `{ "error": "Arquivo vazio ou sem dados." }`  
**Recuperação**: Usuário verifica o arquivo

### Cenário 5: Arquivo muito grande

**Condição**: Arquivo excede 10 MB  
**Resposta**: HTTP 400 `{ "error": "Arquivo muito grande. Limite: 10 MB." }`  
**Recuperação**: Usuário divide o arquivo em partes menores

### Cenário 6: Sessão expirada

**Condição**: Cookie de sessão ausente ou inválido  
**Resposta**: HTTP 401 `{ "error": "Faca login para continuar." }`  
**Recuperação**: Usuário faz login novamente

---

## Estratégia de Testes

### Testes Unitários

- `test_parse_csv_semicolon`: CSV com separador `;` é parseado corretamente
- `test_parse_csv_comma`: CSV com separador `,` é parseado corretamente
- `test_parse_csv_utf8_bom`: CSV com BOM UTF-8 é decodificado sem caracteres extras
- `test_parse_csv_latin1`: CSV com encoding latin-1 é decodificado corretamente
- `test_validate_row_valid`: Linha completa e válida retorna entry_dict sem erro
- `test_validate_row_missing_description`: Linha sem descrição retorna erro descritivo
- `test_validate_row_invalid_amount`: Valor "abc" retorna erro com número da linha
- `test_validate_row_invalid_date`: Data "32/13/2025" retorna erro
- `test_validate_row_type_normalization`: "Despesa", "DESPESA", "d", "saida" → "expense"
- `test_validate_row_category_fallback`: Categoria desconhecida → "Outros"
- `test_validate_row_department_fallback`: Departamento desconhecido → "Geral"
- `test_check_required_columns_all_present`: Retorna lista vazia
- `test_check_required_columns_missing`: Retorna campos faltantes

### Testes de Propriedade (Property-Based)

**Biblioteca**: `hypothesis`

- **Propriedade 1 — Isolamento por empresa**: Para qualquer arquivo válido importado por um usuário da empresa A, nenhum lançamento da empresa B é modificado.
- **Propriedade 2 — Contagem consistente**: Para qualquer lista de N linhas, `inserted + len(errors) == N`.
- **Propriedade 3 — Normalização de tipo**: Para qualquer string em `TIPO_MAP.keys()`, `validate_and_map_row` retorna `type` igual a `"income"` ou `"expense"`.
- **Propriedade 4 — Idempotência de validação**: Chamar `validate_and_map_row` duas vezes com os mesmos argumentos retorna resultados idênticos.

### Testes de Integração

- Upload de arquivo `.xlsx` real com 100 linhas → verifica contagem no banco
- Upload de arquivo `.csv` com linhas mistas (válidas e inválidas) → verifica inseridos e erros
- Upload sem autenticação → verifica HTTP 401
- Upload de arquivo `.pdf` → verifica HTTP 400

---

## Considerações de Performance

- Arquivos `.xlsx` são lidos com `openpyxl` em modo `read_only=True`, evitando carregar toda a planilha na memória de uma vez.
- A inserção usa `executemany` em uma única transação, que é significativamente mais rápida que múltiplos `INSERT` individuais.
- O limite de 10 MB cobre planilhas com aproximadamente 50.000 a 100.000 linhas, suficiente para o caso de uso de migração.
- O parsing é feito inteiramente em memória (sem arquivos temporários em disco), adequado para o servidor single-threaded com `ThreadingHTTPServer`.

---

## Considerações de Segurança

- **Autenticação**: Toda requisição a `/api/import` exige sessão válida; o `company_id` vem sempre da sessão, nunca do payload do cliente.
- **Path traversal**: O arquivo é lido diretamente dos bytes do multipart, sem ser salvo em disco, eliminando riscos de path traversal.
- **Tamanho máximo**: Limite de 10 MB aplicado antes do parsing para evitar DoS por arquivos gigantes.
- **Validação de conteúdo**: O conteúdo de cada célula é tratado como string não confiável; valores são convertidos para tipos primitivos (float, date) antes do INSERT.
- **Parameterized queries**: Todos os INSERTs usam placeholders `?` do sqlite3, prevenindo SQL injection.
- **XSS**: Mensagens de erro retornadas ao frontend são exibidas via `textContent`, não `innerHTML`.

---

## Dependências

| Dependência | Tipo | Justificativa |
|---|---|---|
| `openpyxl` | Externa (pip) | Leitura de arquivos `.xlsx` sem LibreOffice ou Excel |
| `csv` | Stdlib Python | Leitura de arquivos `.csv` com auto-detecção de separador |
| `io.BytesIO` | Stdlib Python | Leitura de bytes em memória sem arquivo temporário |
| `datetime` | Stdlib Python | Parsing e normalização de datas |

**Instalação da dependência externa:**
```bash
pip install openpyxl
```

Nenhuma outra dependência nova é necessária. O restante usa apenas a biblioteca padrão do Python, mantendo a filosofia do projeto.
