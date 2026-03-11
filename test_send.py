import os
import pyodbc
import pandas as pd
from io import BytesIO
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from datetime import datetime

TEST_MAIL = "darioramadan@gmail.com"

def get_data():
    conn_str = (
        f"DRIVER={{ODBC Driver 18 for SQL Server}};"
        f"SERVER={os.environ['DB_SERVER']};"
        f"DATABASE=DataBI;"
        f"UID={os.environ['DB_USER']};"
        f"PWD={os.environ['DB_PWD']};"
        f"TrustServerCertificate=yes;"
    )
    conn = pyodbc.connect(conn_str)
    query = """
    SELECT
         Supervisor
        ,Responsable
        ,Documento
    FROM dbo.vw_documentos_contactados_sin_promesas WITH (NOLOCK)
    """
    df = pd.read_sql(query, conn)
    conn.close()
    return df

def df_to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Documentos')
    output.seek(0)
    return output

def send_email(attachment, filename, total_rows):
    gmail_user = os.environ['GMAIL_USER']
    gmail_pass = os.environ['GMAIL_APP_PASSWORD']

    msg = MIMEMultipart()
    msg['From'] = gmail_user
    msg['To'] = TEST_MAIL
    msg['Subject'] = f"[PRUEBA] Documentos sin promesa - {datetime.now().strftime('%d/%m/%Y %H:%M')}"

    body = (
        f"Mail de prueba — sin filtro de fecha.\n\n"
        f"Total registros: {total_rows}\n"
        f"Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M')}\n\n"
        f"Saludos,\nReportes Agencia Palmero"
    )
    msg.attach(MIMEText(body, 'plain'))

    part = MIMEBase('application', 'octet-stream')
    part.set_payload(attachment.read())
    encoders.encode_base64(part)
    part.add_header('Content-Disposition', f'attachment; filename="{filename}"')
    msg.attach(part)

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
        server.login(gmail_user, gmail_pass)
        server.send_message(msg)

def main():
    print(f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] Prueba iniciada...")

    df = get_data()
    print(f"Registros encontrados: {len(df)}")

    if df.empty:
        print("Sin registros. No se envía mail.")
        return

    excel = df_to_excel(df)
    filename = f"prueba_sin_promesa_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    send_email(excel, filename, len(df))
    print(f"Mail de prueba enviado a {TEST_MAIL}")

if __name__ == '__main__':
    main()
