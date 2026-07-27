import sqlite3


DB_PATH = "gestao_gastos.db"


def rows(query, params=()):
    with sqlite3.connect(DB_PATH) as db:
        db.row_factory = sqlite3.Row
        return [dict(row) for row in db.execute(query, params).fetchall()]


def count(table):
    with sqlite3.connect(DB_PATH) as db:
        return db.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]


print("Tabelas:")
for table in rows("SELECT name FROM sqlite_master WHERE type = 'table' ORDER BY name"):
    print(f"- {table['name']}")

print("\nContagem:")
for table in ["companies", "users", "sessions", "entries"]:
    print(f"- {table}: {count(table)}")

print("\nEmpresas:")
for company in rows("SELECT id, name, created_at FROM companies ORDER BY id"):
    print(company)

print("\nUsuarios:")
for user in rows("SELECT id, company_id, name, email, created_at FROM users ORDER BY id"):
    print(user)

print("\nLancamentos por departamento:")
for department in rows(
    """
    SELECT department, COUNT(*) AS total
    FROM entries
    GROUP BY department
    ORDER BY total DESC
    """
):
    print(department)

print("\nSessoes:")
for session in rows("SELECT user_id, created_at FROM sessions ORDER BY created_at"):
    print(session)

print("\nSessoes sem usuario:")
orphans = rows(
    """
    SELECT sessions.user_id, sessions.created_at
    FROM sessions
    LEFT JOIN users ON users.id = sessions.user_id
    WHERE users.id IS NULL
    """
)
print(orphans or "Nenhuma")

print("\nUsuarios sem empresa:")
orphan_users = rows(
    """
    SELECT users.id, users.email, users.company_id
    FROM users
    LEFT JOIN companies ON companies.id = users.company_id
    WHERE companies.id IS NULL
    """
)
print(orphan_users or "Nenhum")
