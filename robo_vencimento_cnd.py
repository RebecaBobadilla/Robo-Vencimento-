import os
import pandas as pd
from datetime import datetime
from plyer import notification
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.backends import default_backend
import win32com.client as win32

PASTA_CERTIFICADOS = 
ARQUIVO_EXCEL = 
SENHA_PFX =
EMAIL_DESTINATARIO = 
DIAS_ALERTA = 30  


def enviar_email_outlook(assunto, corpo, destinatarios):
    outlook = win32.Dispatch('Outlook.Application')
    mail = outlook.CreateItem(0)
    mail.Subject = assunto
    mail.Body = corpo
    mail.To = destinatarios
    mail.Send()
    print("E-mail enviado via Outlook:", assunto)


colunas = ['Nome_Certificado', 'Data_Emissao', 'Data_Vencimento', 'Dias_Restantes', 'Aviso_Enviado']

if os.path.exists(ARQUIVO_EXCEL):
    df = pd.read_excel(ARQUIVO_EXCEL, engine='openpyxl')
   
    for col in colunas:
        if col not in df.columns:
            df[col] = None
else:
    df = pd.DataFrame(columns=colunas)


arquivos_pasta = [f for f in os.listdir(PASTA_CERTIFICADOS) if f.endswith('.pfx')]


df = df[df['Nome_Certificado'].isin(arquivos_pasta)].copy()


for arquivo in arquivos_pasta:
    caminho = os.path.join(PASTA_CERTIFICADOS, arquivo)
    with open(caminho, 'rb') as f:
        pfx_data = f.read()

    try:
        pfx = pkcs12.load_key_and_certificates(
            pfx_data, SENHA_PFX, backend=default_backend()
        )
    except Exception as e:
        print(f"Erro ao ler {arquivo}: {e}")
        continue

    certificado = pfx[1]
    if certificado is None:
        print(f"Nenhum certificado principal encontrado em {arquivo}")
        continue

    data_emissao = certificado.not_valid_before.date()
    data_venc = certificado.not_valid_after.date()
    nome_certificado = arquivo

   
    if nome_certificado not in df['Nome_Certificado'].values:
        df = pd.concat([df, pd.DataFrame([{
            'Nome_Certificado': nome_certificado,
            'Data_Emissao': data_emissao,
            'Data_Vencimento': data_venc,
            'Dias_Restantes': None,
            'Aviso_Enviado': None
        }])], ignore_index=True)
    else:
        df.loc[df['Nome_Certificado'] == nome_certificado, ['Data_Emissao', 'Data_Vencimento']] = [
            data_emissao, data_venc
        ]


hoje = datetime.today().date()
mensagens_email = []

for index, row in df.iterrows():
    data_venc = pd.to_datetime(row['Data_Vencimento']).date()
    dias_restantes = (data_venc - hoje).days
    df.at[index, 'Dias_Restantes'] = dias_restantes

    if dias_restantes <= DIAS_ALERTA:
        df.at[index, 'Aviso_Enviado'] = hoje
        notification.notify(
            title="Certificado próximo do vencimento",
            message=f"Certificado: {row['Nome_Certificado']}\nVence em {dias_restantes} dias",
            timeout=10
        )
        mensagens_email.append(f"{row['Nome_Certificado']} — vence em {dias_restantes} dias")


colunas_ordem = ['Nome_Certificado', 'Data_Emissao', 'Data_Vencimento', 'Dias_Restantes', 'Aviso_Enviado']
df = df[colunas_ordem]


df['Data_Emissao'] = pd.to_datetime(df['Data_Emissao']).dt.date
df['Data_Vencimento'] = pd.to_datetime(df['Data_Vencimento']).dt.date
df.to_excel(ARQUIVO_EXCEL, index=False, engine='openpyxl')

if mensagens_email:
    assunto = f"Certificados próximos do vencimento - {hoje}"
    corpo = "Seguem os certificados próximos do vencimento:\n\n" + "\n".join(mensagens_email)
    enviar_email_outlook(assunto, corpo, EMAIL_DESTINATARIO)
else:
    print("Nenhum certificado com vencimento próximo.")

print("✅ Processo finalizado e planilha atualizada!")
