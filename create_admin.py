import argparse
from datetime import datetime
from database import get_conn, init_db, hash_password


def main():
    parser = argparse.ArgumentParser(description="Create or promote an O-PMS Admin account.")
    parser.add_argument("--email", required=True, help="Admin email")
    parser.add_argument("--password", required=True, help="Admin password (min 8 chars)")
    parser.add_argument("--name", default="O-PMS Admin", help="Full name")
    args = parser.parse_args()

    if len(args.password) < 8:
        raise SystemExit("Password must be at least 8 characters.")

    init_db()
    conn = get_conn()
    email = args.email.strip().lower()
    now = datetime.now().isoformat(timespec="seconds")
    existing = conn.execute("SELECT id FROM users WHERE email = ?", (email,)).fetchone()
    if existing:
        conn.execute(
            "UPDATE users SET full_name=?, password_hash=?, role='admin', perm_check='edit', perm_monitoring='edit', is_active=1 WHERE email=?",
            (args.name.strip(), hash_password(args.password), email),
        )
        print(f"Updated existing user '{email}' to admin.")
    else:
        conn.execute(
            "INSERT INTO users (email, full_name, password_hash, role, perm_check, perm_monitoring, is_active, created_at) VALUES (?, ?, ?, 'admin', 'edit', 'edit', 1, ?)",
            (email, args.name.strip(), hash_password(args.password), now),
        )
        print(f"Created admin user '{email}'.")
    conn.commit()
    conn.close()


if __name__ == "__main__":
    main()
