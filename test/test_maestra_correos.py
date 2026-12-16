import sys
from pathlib import Path
import pandas as pd

MAIL_MASTER_PATH = Path(__file__).resolve().parent.parent / "mail_master" / "Maestra correos.xlsx"

def main():
    if not MAIL_MASTER_PATH.is_file():
        print(f"No existe la maestra de correos: {MAIL_MASTER_PATH}")
        return 1
    df = pd.read_excel(MAIL_MASTER_PATH, sheet_name='Correos')
    missing = [c for c in ('USUARIO RED', 'CORREO') if c not in df.columns]
    if missing:
        print(f"Faltan columnas: {missing}")
        return 1
    users = df['USUARIO RED'].astype(str).str.strip().str.upper()
    duplicated = sorted(users[users.duplicated()].unique())
    if duplicated:
        print(f"Usuarios duplicados: {duplicated}")
        return 1
    empty = sorted(users[df['CORREO'].isna() | (df['CORREO'].astype(str).str.strip() == '')])
    print(f"Archivo: {MAIL_MASTER_PATH}")
    print(f"Usuarios: {len(df)}")
    print(f"Sin correo: {empty}")
    return 0

if __name__ == "__main__":
    sys.exit(main())
