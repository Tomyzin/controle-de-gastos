from http import cookies
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
import csv
import hashlib
import html
import hmac
import io
import json
import mimetypes
import os
import secrets
import sqlite3
from datetime import datetime
from urllib.parse import parse_qs, urlparse


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "gestao_gastos.db")
SESSION_COOKIE = "gestao_session"


def get_db():
    connection = sqlite3.connect(DB_PATH, timeout=10)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA busy_timeout = 10000")
    return connection


def init_db():
    with get_db() as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS companies (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            );

            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                email TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (company_id) REFERENCES companies(id)
            );

            CREATE TABLE IF NOT EXISTS sessions (
                token TEXT PRIMARY KEY,
                user_id INTEGER NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users(id)
            );

            CREATE TABLE IF NOT EXISTS entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER NOT NULL,
                description TEXT NOT NULL,
                amount REAL NOT NULL,
                date TEXT NOT NULL,
                type TEXT NOT NULL CHECK (type IN ('income', 'expense')),
                category TEXT NOT NULL,
                department TEXT NOT NULL DEFAULT 'Geral',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (company_id) REFERENCES companies(id)
            );

            """
        )
        columns = [row["name"] for row in db.execute("PRAGMA table_info(entries)").fetchall()]
        if "department" not in columns:
            db.execute("ALTER TABLE entries ADD COLUMN department TEXT NOT NULL DEFAULT 'Geral'")


def hash_password(password):
    salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000)
    return f"{salt}${digest.hex()}"


def verify_password(password, stored_hash):
    try:
        salt, digest = stored_hash.split("$", 1)
    except ValueError:
        return False

    candidate = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120000).hex()
    return hmac.compare_digest(candidate, digest)


def public_user(row):
    return {
        "id": row["id"],
        "name": row["name"],
        "email": row["email"],
        "company": row["company_name"],
        "company_id": row["company_id"],
    }


def public_entry(row):
    return {
        "id": row["id"],
        "description": row["description"],
        "amount": row["amount"],
        "date": row["date"],
        "type": row["type"],
        "category": row["category"],
        "department": row["department"],
    }


def format_money(value):
    formatted = f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {formatted}"


def format_date(value):
    year, month, day = value.split("-")
    return f"{day}/{month}/{year}"


def month_label(value):
    if not value:
        return "Todos os periodos"

    names = [
        "Janeiro",
        "Fevereiro",
        "Marco",
        "Abril",
        "Maio",
        "Junho",
        "Julho",
        "Agosto",
        "Setembro",
        "Outubro",
        "Novembro",
        "Dezembro",
    ]
    year, month = value.split("-")
    return f"{names[int(month) - 1]} de {year}"


# ---------------------------------------------------------------------------
# Importação de planilhas
# ---------------------------------------------------------------------------

COLUMN_ALIASES = {
    "description": {"descricao", "descrição", "description", "historico", "histórico", "memo"},
    "amount":      {"valor", "value", "amount", "quantia", "preco", "preço"},
    "date":        {"data", "date", "dt", "vencimento"},
    "type":        {"tipo", "type"},
    "category":    {"categoria", "category"},
    "department":  {"departamento", "department", "depto", "setor"},
}

TIPO_MAP = {
    "despesa": "expense", "expense": "expense", "saida": "expense",
    "saída": "expense", "d": "expense", "s": "expense",
    "receita": "income", "income": "income", "entrada": "income",
    "e": "income", "r": "income",
}

VALID_CATEGORIES = {
    "Operacional", "Salarios", "Impostos",
    "Fornecedores", "Marketing", "Vendas", "Outros",
}

VALID_DEPARTMENTS = {
    "Geral", "Administrativo", "Financeiro", "Operacoes",
    "Comercial", "Marketing", "Recursos Humanos", "Tecnologia",
}

DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"]

MAX_IMPORT_BYTES = 10 * 1024 * 1024  # 10 MB


def _normalize_key(key):
    return str(key).strip().lower()


def _map_columns(raw_row):
    """Converte chaves brutas do arquivo para os nomes canônicos do sistema."""
    normalized = {_normalize_key(k): v for k, v in raw_row.items()}
    result = {}
    for canonical, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                result[canonical] = normalized[alias]
                break
    return result


def _try_parse_date(raw):
    raw = str(raw).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def _closest_match(value, valid_set):
    """Retorna o valor do conjunto se houver correspondência case-insensitive."""
    lower = value.strip().lower()
    for item in valid_set:
        if item.lower() == lower:
            return item
    return None


def parse_xlsx(file_bytes):
    """Lê arquivo .xlsx a partir de bytes e retorna lista de dicts."""
    try:
        import openpyxl
    except ImportError:
        raise ValueError("Biblioteca openpyxl não instalada. Execute: pip install openpyxl")

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        return []

    headers = [_normalize_key(h) if h is not None else "" for h in rows[0]]
    result = []
    for row in rows[1:]:
        if all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        cell_values = []
        for cell in row:
            if isinstance(cell, datetime):
                cell_values.append(cell.strftime("%Y-%m-%d"))
            elif cell is None:
                cell_values.append("")
            else:
                cell_values.append(str(cell))
        result.append(dict(zip(headers, cell_values)))
    return result


def parse_csv(file_bytes):
    """Lê arquivo .csv a partir de bytes, auto-detectando separador e encoding."""
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = file_bytes.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("Não foi possível decodificar o arquivo CSV.")

    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;")
    except csv.Error:
        dialect = csv.excel
        dialect.delimiter = ";"

    reader = csv.DictReader(io.StringIO(text), dialect=dialect)
    result = []
    for row in reader:
        if all(str(v).strip() == "" for v in row.values()):
            continue
        result.append({_normalize_key(k): v for k, v in row.items()})
    return result


def check_required_columns(column_names):
    """Retorna lista de campos obrigatórios ausentes."""
    missing = []
    for field in ("description", "amount", "date"):
        aliases = COLUMN_ALIASES[field]
        if not any(a in column_names for a in aliases):
            missing.append(field)
    return missing


def validate_and_map_row(raw_row, row_number):
    """
    Valida e mapeia uma linha bruta para um lançamento do sistema.
    Retorna (entry_dict, None) se válido, ou (None, mensagem) se inválido.
    """
    row = _map_columns(raw_row)

    # Descrição
    description = row.get("description", "").strip()
    if not description:
        return None, f"Linha {row_number}: descrição ausente ou vazia."

    # Valor
    raw_amount = str(row.get("amount", "")).strip()
    try:
        clean = raw_amount.replace("R$", "").replace(" ", "").replace(".", "").replace(",", ".")
        amount = float(clean)
        if amount <= 0:
            return None, f"Linha {row_number}: valor deve ser maior que zero."
    except ValueError:
        return None, f"Linha {row_number}: valor inválido '{raw_amount}'."

    # Data
    raw_date = str(row.get("date", "")).strip()
    date = _try_parse_date(raw_date)
    if not date:
        return None, f"Linha {row_number}: data inválida '{raw_date}'."

    # Tipo
    raw_type = str(row.get("type", "despesa")).strip().lower()
    entry_type = TIPO_MAP.get(raw_type)
    if not entry_type:
        return None, f"Linha {row_number}: tipo inválido '{raw_type}'. Use 'receita' ou 'despesa'."

    # Categoria (opcional, padrão "Outros")
    raw_category = str(row.get("category", "")).strip()
    category = _closest_match(raw_category, VALID_CATEGORIES) if raw_category else None
    if not category:
        category = "Outros"

    # Departamento (opcional, padrão "Geral")
    raw_dept = str(row.get("department", "")).strip()
    department = _closest_match(raw_dept, VALID_DEPARTMENTS) if raw_dept else None
    if not department:
        department = "Geral"

    return {
        "description": description,
        "amount": amount,
        "date": date,
        "type": entry_type,
        "category": category,
        "department": department,
    }, None


def parse_multipart(handler):
    """
    Extrai o arquivo de um request multipart/form-data.
    Retorna (file_bytes, filename) ou (None, None).
    """
    content_type = handler.headers.get("Content-Type", "")
    if "multipart/form-data" not in content_type:
        return None, None

    boundary = None
    for part in content_type.split(";"):
        part = part.strip()
        if part.startswith("boundary="):
            boundary = part[len("boundary="):].strip().encode("utf-8")
            break

    if not boundary:
        return None, None

    content_length = int(handler.headers.get("Content-Length", 0))
    if content_length > MAX_IMPORT_BYTES:
        raise ValueError("Arquivo muito grande. Limite: 10 MB.")

    body = handler.rfile.read(content_length)
    delimiter = b"--" + boundary

    parts = body.split(delimiter)
    for part in parts:
        if b"filename=" not in part:
            continue
        # Separar headers do corpo
        if b"\r\n\r\n" in part:
            header_section, file_data = part.split(b"\r\n\r\n", 1)
        elif b"\n\n" in part:
            header_section, file_data = part.split(b"\n\n", 1)
        else:
            continue

        # Extrair filename
        filename = None
        for line in header_section.decode("utf-8", errors="replace").splitlines():
            if "filename=" in line:
                for token in line.split(";"):
                    token = token.strip()
                    if token.startswith("filename="):
                        filename = token[len("filename="):].strip().strip('"')
                        break
                break

        if not filename:
            continue

        # Remover trailing boundary marker
        file_data = file_data.rstrip(b"\r\n--")
        return file_data, filename

    return None, None


class AppHandler(SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("X-Content-Type-Options", "nosniff")
        super().end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/api/me":
            user = self.current_user()
            if not user:
                return self.json_response({"error": "Sessao expirada."}, 401)
            return self.json_response({"user": public_user(user)})

        if path == "/api/entries":
            user = self.require_user()
            if not user:
                return

            with get_db() as db:
                rows = db.execute(
                    """
                    SELECT id, description, amount, date, type, category, department
                    FROM entries
                    WHERE company_id = ?
                    ORDER BY date DESC, id DESC
                    """,
                    (user["company_id"],),
                ).fetchall()

            return self.json_response({"entries": [public_entry(row) for row in rows]})

        if path == "/report":
            user = self.require_user()
            if not user:
                return

            params = parse_qs(parsed.query)
            selected_month = params.get("month", [""])[0]
            selected_type = params.get("type", ["all"])[0]
            selected_department = params.get("department", ["all"])[0]

            return self.report_response(user, selected_month, selected_type, selected_department)

        return self.serve_static(path)

    def do_POST(self):
        path = urlparse(self.path).path

        if path == "/api/register":
            data = self.read_json()
            required = ["company", "name", "email", "password"]
            if any(not str(data.get(field, "")).strip() for field in required):
                return self.json_response({"error": "Preencha todos os campos."}, 400)

            if len(data["password"]) < 6:
                return self.json_response({"error": "A senha precisa ter pelo menos 6 caracteres."}, 400)

            email = data["email"].strip().lower()

            try:
                with get_db() as db:
                    cursor = db.execute("INSERT INTO companies (name) VALUES (?)", (data["company"].strip(),))
                    company_id = cursor.lastrowid
                    cursor = db.execute(
                        """
                        INSERT INTO users (company_id, name, email, password_hash)
                        VALUES (?, ?, ?, ?)
                        """,
                        (company_id, data["name"].strip(), email, hash_password(data["password"])),
                    )
                    user_id = cursor.lastrowid
                    token = self.create_session(db, user_id)
            except sqlite3.IntegrityError:
                return self.json_response({"error": "Este email ja esta cadastrado."}, 409)

            user = self.find_user_by_token(token)
            return self.json_response({"user": public_user(user)}, headers=self.session_header(token))

        if path == "/api/login":
            data = self.read_json()
            email = str(data.get("email", "")).strip().lower()
            password = str(data.get("password", ""))

            with get_db() as db:
                row = db.execute(
                    """
                    SELECT users.*, companies.name AS company_name
                    FROM users
                    JOIN companies ON companies.id = users.company_id
                    WHERE users.email = ?
                    """,
                    (email,),
                ).fetchone()

                if not row or not verify_password(password, row["password_hash"]):
                    return self.json_response({"error": "Email ou senha invalidos."}, 401)

                token = self.create_session(db, row["id"])

            user = self.find_user_by_token(token)
            return self.json_response({"user": public_user(user)}, headers=self.session_header(token))

        if path == "/api/logout":
            token = self.session_token()
            if token:
                with get_db() as db:
                    db.execute("DELETE FROM sessions WHERE token = ?", (token,))

            return self.json_response({"ok": True}, headers=self.clear_session_header())

        if path == "/api/entries":
            user = self.require_user()
            if not user:
                return

            data = self.read_json()
            error = self.validate_entry(data)
            if error:
                return self.json_response({"error": error}, 400)

            with get_db() as db:
                cursor = db.execute(
                    """
                    INSERT INTO entries (company_id, description, amount, date, type, category, department)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        user["company_id"],
                        data["description"].strip(),
                        float(data["amount"]),
                        data["date"],
                        data["type"],
                        data["category"].strip(),
                        data["department"].strip(),
                    ),
                )
                row = db.execute(
                    "SELECT id, description, amount, date, type, category, department FROM entries WHERE id = ?",
                    (cursor.lastrowid,),
                ).fetchone()

            return self.json_response({"entry": public_entry(row)}, status=201)

        if path == "/api/import":
            user = self.require_user()
            if not user:
                return

            try:
                file_bytes, filename = parse_multipart(self)
            except ValueError as exc:
                return self.json_response({"error": str(exc)}, 400)
            except Exception as exc:
                import traceback
                traceback.print_exc()
                return self.json_response({"error": f"Erro ao ler arquivo: {exc}"}, 400)

            if not file_bytes or not filename:
                return self.json_response({"error": "Nenhum arquivo enviado."}, 400)

            ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
            try:
                if ext == "xlsx":
                    rows = parse_xlsx(file_bytes)
                elif ext == "csv":
                    rows = parse_csv(file_bytes)
                else:
                    return self.json_response({"error": "Formato não suportado. Use .xlsx ou .csv."}, 400)
            except ValueError as exc:
                return self.json_response({"error": str(exc)}, 400)
            except Exception as exc:
                import traceback
                traceback.print_exc()
                return self.json_response({"error": f"Não foi possível ler o arquivo: {exc}"}, 400)

            if not rows:
                return self.json_response({"error": "Arquivo vazio ou sem dados."}, 400)

            missing = check_required_columns(set(rows[0].keys()))
            if missing:
                return self.json_response(
                    {"error": f"Colunas obrigatórias não encontradas: {', '.join(missing)}. "
                               "A planilha precisa ter colunas de descrição, valor e data."},
                    400,
                )

            valid_entries = []
            errors = []
            for i, row in enumerate(rows, start=1):
                entry, error = validate_and_map_row(row, i)
                if error:
                    errors.append({"row": i, "message": error})
                else:
                    valid_entries.append((
                        user["company_id"],
                        entry["description"],
                        entry["amount"],
                        entry["date"],
                        entry["type"],
                        entry["category"],
                        entry["department"],
                    ))

            if valid_entries:
                with get_db() as db:
                    db.executemany(
                        """
                        INSERT INTO entries (company_id, description, amount, date, type, category, department)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        valid_entries,
                    )

            return self.json_response({"inserted": len(valid_entries), "errors": errors})

        return self.json_response({"error": "Rota nao encontrada."}, 404)

    def do_DELETE(self):
        path = urlparse(self.path).path
        user = self.require_user()
        if not user:
            return

        if path == "/api/entries":
            with get_db() as db:
                db.execute("DELETE FROM entries WHERE company_id = ?", (user["company_id"],))
            return self.json_response({"ok": True})

        if path.startswith("/api/entries/"):
            entry_id = path.rsplit("/", 1)[-1]
            if not entry_id.isdigit():
                return self.json_response({"error": "Lancamento invalido."}, 400)

            with get_db() as db:
                cursor = db.execute(
                    "DELETE FROM entries WHERE id = ? AND company_id = ?",
                    (int(entry_id), user["company_id"]),
                )

            if cursor.rowcount == 0:
                return self.json_response({"error": "Lancamento nao encontrado."}, 404)

            return self.json_response({"ok": True})

        return self.json_response({"error": "Rota nao encontrada."}, 404)

    def serve_static(self, path):
        if path == "/":
            path = "/index.html"

        safe_path = os.path.normpath(path.lstrip("/"))
        full_path = os.path.abspath(os.path.join(BASE_DIR, safe_path))

        if not full_path.startswith(BASE_DIR) or not os.path.isfile(full_path):
            return self.send_error(404, "Arquivo nao encontrado")

        content_type = mimetypes.guess_type(full_path)[0] or "application/octet-stream"
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.end_headers()

        with open(full_path, "rb") as file:
            self.wfile.write(file.read())

    def report_response(self, user, selected_month, selected_type, selected_department):
        filters = ["company_id = ?"]
        values = [user["company_id"]]

        if selected_month:
            filters.append("date LIKE ?")
            values.append(f"{selected_month}%")

        if selected_type in ("income", "expense"):
            filters.append("type = ?")
            values.append(selected_type)

        if selected_department and selected_department != "all":
            filters.append("department = ?")
            values.append(selected_department)

        where_clause = " AND ".join(filters)

        with get_db() as db:
            rows = db.execute(
                f"""
                SELECT id, description, amount, date, type, category, department
                FROM entries
                WHERE {where_clause}
                ORDER BY date DESC, id DESC
                """,
                values,
            ).fetchall()

        entries = [public_entry(row) for row in rows]
        income = sum(entry["amount"] for entry in entries if entry["type"] == "income")
        expense = sum(entry["amount"] for entry in entries if entry["type"] == "expense")
        balance = income - expense
        category_totals = {}
        department_totals = {}

        for entry in entries:
            if entry["type"] == "expense":
                category_totals[entry["category"]] = category_totals.get(entry["category"], 0) + entry["amount"]
                department_totals[entry["department"]] = department_totals.get(entry["department"], 0) + entry["amount"]

        categories = sorted(category_totals.items(), key=lambda item: item[1], reverse=True)
        departments = sorted(department_totals.items(), key=lambda item: item[1], reverse=True)
        type_label = {"all": "Todos", "income": "Receitas", "expense": "Despesas"}.get(selected_type, "Todos")
        department_label = selected_department if selected_department and selected_department != "all" else "Todos"

        category_rows = "".join(
            f"""
            <tr>
              <td>{html.escape(category)}</td>
              <td>{format_money(amount)}</td>
              <td>{round((amount / expense) * 100) if expense else 0}%</td>
            </tr>
            """
            for category, amount in categories
        ) or '<tr><td colspan="3" class="empty">Nenhuma despesa no periodo.</td></tr>'

        department_rows = "".join(
            f"""
            <tr>
              <td>{html.escape(department)}</td>
              <td>{format_money(amount)}</td>
              <td>{round((amount / expense) * 100) if expense else 0}%</td>
            </tr>
            """
            for department, amount in departments
        ) or '<tr><td colspan="3" class="empty">Nenhuma despesa no periodo.</td></tr>'

        entry_rows = "".join(
            f"""
            <tr>
              <td>{format_date(entry["date"])}</td>
              <td>{html.escape(entry["description"])}</td>
              <td>{html.escape(entry["category"])}</td>
              <td>{html.escape(entry["department"])}</td>
              <td>{'Receita' if entry["type"] == 'income' else 'Despesa'}</td>
              <td>{format_money(entry["amount"])}</td>
            </tr>
            """
            for entry in entries
        ) or '<tr><td colspan="5" class="empty">Nenhum lancamento encontrado.</td></tr>'

        body = f"""<!doctype html>
<html lang="pt-BR">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>Relatorio financeiro</title>
    <style>
      * {{ box-sizing: border-box; }}
      body {{
        color: #14213d;
        font-family: Arial, Helvetica, sans-serif;
        margin: 0;
        padding: 28px;
      }}
      .report {{
        margin: 0 auto;
        max-width: 980px;
      }}
      .actions {{
        display: flex;
        justify-content: flex-end;
        margin-bottom: 18px;
      }}
      button {{
        background: #0f766e;
        border: 0;
        border-radius: 6px;
        color: white;
        cursor: pointer;
        font: inherit;
        font-weight: 700;
        padding: 12px 16px;
      }}
      h1 {{
        font-size: 2rem;
        line-height: 1.1;
        margin: 0 0 8px;
      }}
      h2 {{
        font-size: 1.05rem;
        margin: 28px 0 10px;
      }}
      p {{
        color: #6b7280;
        margin: 0 0 6px;
      }}
      .summary {{
        display: grid;
        gap: 12px;
        grid-template-columns: repeat(4, 1fr);
        margin-top: 22px;
      }}
      .metric {{
        border: 1px solid #d9e2ec;
        border-radius: 8px;
        padding: 14px;
      }}
      .metric span {{
        color: #6b7280;
        display: block;
        font-size: 0.86rem;
        margin-bottom: 8px;
      }}
      .metric strong {{
        font-size: 1.15rem;
      }}
      table {{
        border-collapse: collapse;
        width: 100%;
      }}
      th, td {{
        border-bottom: 1px solid #d9e2ec;
        padding: 10px 8px;
        text-align: left;
      }}
      th {{
        color: #6b7280;
        font-size: 0.8rem;
        text-transform: uppercase;
      }}
      td:last-child, th:last-child {{
        text-align: right;
      }}
      .empty {{
        color: #6b7280;
        padding: 20px 8px;
        text-align: center;
      }}
      @media print {{
        body {{ padding: 0; }}
        .actions {{ display: none; }}
        .report {{ max-width: none; }}
      }}
    </style>
  </head>
  <body>
    <main class="report">
      <div class="actions">
        <button onclick="window.print()">Salvar como PDF</button>
      </div>

      <header>
        <h1>Relatorio financeiro</h1>
        <p><strong>Empresa:</strong> {html.escape(user["company_name"])}</p>
        <p><strong>Periodo:</strong> {html.escape(month_label(selected_month))}</p>
        <p><strong>Filtro:</strong> {html.escape(type_label)}</p>
        <p><strong>Departamento:</strong> {html.escape(department_label)}</p>
      </header>

      <section class="summary">
        <article class="metric">
          <span>Receitas</span>
          <strong>{format_money(income)}</strong>
        </article>
        <article class="metric">
          <span>Despesas</span>
          <strong>{format_money(expense)}</strong>
        </article>
        <article class="metric">
          <span>Saldo</span>
          <strong>{format_money(balance)}</strong>
        </article>
        <article class="metric">
          <span>Lancamentos</span>
          <strong>{len(entries)}</strong>
        </article>
      </section>

      <section>
        <h2>Despesas por categoria</h2>
        <table>
          <thead>
            <tr>
              <th>Categoria</th>
              <th>Valor</th>
              <th>%</th>
            </tr>
          </thead>
          <tbody>{category_rows}</tbody>
        </table>
      </section>

      <section>
        <h2>Despesas por departamento</h2>
        <table>
          <thead>
            <tr>
              <th>Departamento</th>
              <th>Valor</th>
              <th>%</th>
            </tr>
          </thead>
          <tbody>{department_rows}</tbody>
        </table>
      </section>

      <section>
        <h2>Lancamentos</h2>
        <table>
          <thead>
            <tr>
              <th>Data</th>
              <th>Descricao</th>
              <th>Categoria</th>
              <th>Departamento</th>
              <th>Tipo</th>
              <th>Valor</th>
            </tr>
          </thead>
          <tbody>{entry_rows}</tbody>
        </table>
      </section>
    </main>
  </body>
</html>"""

        return self.html_response(body)

    def read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        if length == 0:
            return {}

        try:
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except json.JSONDecodeError:
            return {}

    def json_response(self, payload, status=200, headers=None):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        for key, value in (headers or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def html_response(self, body, status=200):
        content = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def validate_entry(self, data):
        if not str(data.get("description", "")).strip():
            return "Informe a descricao."
        if not str(data.get("category", "")).strip():
            return "Informe a categoria."
        if not str(data.get("department", "")).strip():
            return "Informe o departamento."
        if data.get("type") not in ("income", "expense"):
            return "Tipo de lancamento invalido."
        if not str(data.get("date", "")).strip():
            return "Informe a data."

        try:
            amount = float(data.get("amount"))
        except (TypeError, ValueError):
            return "Informe um valor valido."

        if amount <= 0:
            return "O valor precisa ser maior que zero."

        return None

    def current_user(self):
        token = self.session_token()
        if not token:
            return None
        return self.find_user_by_token(token)

    def require_user(self):
        user = self.current_user()
        if not user:
            self.json_response({"error": "Faca login para continuar."}, 401)
            return None
        return user

    def session_token(self):
        header = self.headers.get("Cookie")
        if not header:
            return None

        jar = cookies.SimpleCookie()
        jar.load(header)
        morsel = jar.get(SESSION_COOKIE)
        return morsel.value if morsel else None

    def session_header(self, token):
        return {
            "Set-Cookie": f"{SESSION_COOKIE}={token}; Path=/; HttpOnly; SameSite=Lax",
        }

    def clear_session_header(self):
        return {
            "Set-Cookie": f"{SESSION_COOKIE}=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax",
        }

    def create_session(self, db, user_id):
        token = secrets.token_urlsafe(32)
        db.execute("INSERT INTO sessions (token, user_id) VALUES (?, ?)", (token, user_id))
        return token

    def find_user_by_token(self, token):
        with get_db() as db:
            return db.execute(
                """
                SELECT users.*, companies.name AS company_name
                FROM sessions
                JOIN users ON users.id = sessions.user_id
                JOIN companies ON companies.id = users.company_id
                WHERE sessions.token = ?
                """,
                (token,),
            ).fetchone()


if __name__ == "__main__":
    init_db()
    server = ThreadingHTTPServer(("127.0.0.1", 8000), AppHandler)
    print("Servidor rodando em http://127.0.0.1:8000")
    server.serve_forever()
