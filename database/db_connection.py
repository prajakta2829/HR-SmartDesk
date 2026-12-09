
import pyodbc

def get_connection():
    try:
        connection = pyodbc.connect(
            "DRIVER={ODBC Driver 18 for SQL Server};"
            "SERVER=PRAJAKTABADHE\\SQLEXPRESS;"
            "DATABASE=HR_SmartDesk_DB;"
            "Trusted_Connection=yes;"
            "TrustServerCertificate=yes;"
        )
        print("SQL Server Connected Successfully!")
        return connection

    except Exception as e:
        print("Database Connection Failed:", e)
        return None


if __name__ == "__main__":
    conn = get_connection()

    if conn:
        cursor = conn.cursor()
        cursor.execute("SELECT DB_NAME()")
        print("Connected Database:", cursor.fetchone()[0])
        conn.close()
