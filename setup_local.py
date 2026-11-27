from pathlib import Path
import secrets

root = Path(__file__).resolve().parent
env_path = root / ".env"
if env_path.exists():
    print(".env already exists; leaving your current settings unchanged.")
    raise SystemExit(0)
password = secrets.token_urlsafe(18)
secret = secrets.token_urlsafe(48)
settings = f'''APP_ENV=development
ADMIN_USER=admin
ADMIN_PASSWORD={password}
SECRET_KEY={secret}
COOKIE_SECURE=0
PORT=5000
# Windows users: uncomment and set this if LibreOffice is not found automatically.
# SOFFICE=C:\\Program Files\\LibreOffice\\program\\soffice.exe
'''
env_path.write_text(settings, encoding="utf-8")
instance = root / "instance"
instance.mkdir(exist_ok=True)
credential_file = instance / "first-login.txt"
credential_file.write_text(f"Initial Workforce Desk login\nUsername: admin\nPassword: {password}\n\nChange this password after your first sign in. Keep this file private and delete it after saving the password securely.\n", encoding="utf-8")
print("Created .env and instance/first-login.txt with a unique initial administrator password.")
