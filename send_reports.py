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

SUPERVISORES = {
    "DEBORA ROMAN":     "droman@agenciapalmero.com",
    "FABRIZIO PAOLETTA":"fpaoletta@agenciapalmero.com",
    "FLORENCIA SUAREZ": "fsuarez@agenciapalmero.com",
    "JAHIR GORDILLO":   "jgordillo@agenciapalmero.com",
    "LAZARO ROBERTH":   "lroberth@agenciapalmero.com",
    "MARIANA LOPEZ":    "mlopez@agenciapalmero.com",
    "MAURICIO BUFFA":   "mbuffa@agenciapalmero.com",
    "PEDRO LAURIA":     "plauria@agenciapalmero.com",
    "SACHA DIAZ":       "sacdiaz@agenciapalmero.com",
    "SASHA LOPEZ":      "slopez@agenciapalmero.com",
}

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
    WHERE fecha_gestion >= DATEADD(MINUTE, -30, GETDATE())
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

def send_email(to_email, supervisor, attachment, filename):
    gmail_user = os.environ['GMAIL_USER']
    gmail_pass = os.environ['GMAIL_APP_PASSWORD']

    msg = MIMEMultipart()
    msg['From'] = gmail_user
    msg['To'] = to_email
    msg['Subject'] = f"Documentos contactados sin promesa - {supervisor} - {datetime.now().strftime('%d/%m/%Y %H:%M')}"

    body = (
        f"Hola,\n\n"
        f"Adjunto el listado de documentos contactados sin promesa de los últimos 30 minutos.\n\n"
        f"Supervisor: {supervisor}\n"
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
    print(f"[{datetime.now().strftime('%d/%m/%Y %H:%M:%S')}] Iniciando ejecución...")

    df = get_data()

    if df.empty:
        print("Sin registros en los últimos 30 minutos. No se envían mails.")
        return

    enviados = 0
    for supervisor, grupo in df.groupby('Supervisor'):
        email = SUPERVISORES.get(supervisor.strip().upper())
        if not email:
            print(f"Sin mail configurado para supervisor: {supervisor}")
            continue

        excel = df_to_excel(grupo[['Responsable', 'Documento']])
        filename = f"sin_promesa_{supervisor.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        send_email(email, supervisor, excel, filename)
        print(f"Mail enviado a {email} ({len(grupo)} registros)")
        enviados += 1

    print(f"Finalizado. {enviados} mail(s) enviado(s).")

if __name__ == '__main__':
    main()
