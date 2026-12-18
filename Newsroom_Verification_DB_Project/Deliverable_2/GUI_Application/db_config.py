# MS SQL Server connection settings and helper
import pyodbc

DEFAULT_SERVER = r"localhost\SQLEXPRESS"
DEFAULT_DATABASE = "NewsroomVerificationDB"
USE_WINDOWS_AUTH = True


def find_sql_server_driver():
    installed = pyodbc.drivers()
    preferred = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "ODBC Driver 13 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    ]
    for drv in preferred:
        if drv in installed:
            return drv
    raise RuntimeError(
        "No SQL Server ODBC driver found. Please install MS SQL Server / ODBC Driver 17 or 18."
    )


def get_connection(server=DEFAULT_SERVER, database=DEFAULT_DATABASE, trusted=True, user="", password=""):
    driver = find_sql_server_driver()
    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server.strip()}",
        f"DATABASE={database.strip()}",
    ]
    if trusted:
        parts.append("Trusted_Connection=yes")
    else:
        parts.append(f"UID={user.strip()}")
        parts.append(f"PWD={password}")

    # Driver 18 enables Encrypt=yes by default, so trust local self-signed certs
    if "Driver 18" in driver:
        parts.append("Encrypt=yes")
        parts.append("TrustServerCertificate=yes")

    conn_str = ";".join(parts) + ";"
    return pyodbc.connect(conn_str, timeout=5)
