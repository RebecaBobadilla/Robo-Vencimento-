import os
import pandas as pd
from datetime import datetime
import re 
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.backends import default_backend
import win32com.client as win32 
import time
import subprocess
import configparser # <-- NOVO: Importa a biblioteca para ler o arquivo .ini

# ---------------------------------------------------
# CONFIGURAÇÕES (LENDO DE 'config.ini')
# ---------------------------------------------------
config = configparser.ConfigParser()
# Lê o arquivo de configuração
try:
    config.read('config.ini')
except Exception as e:
    print(f"ERRO: Não foi possível ler o arquivo de configuração 'config.ini'. Verifique se ele existe e está formatado corretamente. Erro: {e}")
    exit()

# Extrai os valores do arquivo
PASTA_CERTIFICADOS = config['CERTIFICADOS']['PASTA_CERTIFICADOS']
ARQUIVO_EXCEL = config['CERTIFICADOS']['ARQUIVO_EXCEL']
SENHA_PADRAO = config['CONFIGURACOES']['SENHA_PADRAO']
DIAS_AVISO = int(config['CONFIGURACOES']['DIAS_AVISO'])
EMAIL_DESTINATARIO = config['EMAILS']['EMAIL_DESTINATARIO']
# ---------------------------------------------------


# --- FUNÇÃO AUXILIAR PARA FECHAR O ARQUIVO EXCEL SE ABERTO ---
def fechar_excel_se_aberto(caminho_arquivo):
    """Tenta fechar a pasta de trabalho pelo win32com. Se falhar, mata o processo."""
    
    # === 1. TENTA FECHAR VIA WIN32COM (Método Seguro) ===
    try:
        excel_app = win32.GetActiveObject("Excel.Application")
        excel_app.DisplayAlerts = False 
        
        arquivo_base = os.path.basename(caminho_arquivo).lower()
        fechou = False
        
        for wb in excel_app.Workbooks:
            if wb.Name.lower() == arquivo_base or wb.FullName.lower() == caminho_arquivo.lower():
                print(f"Aviso: Tentativa de fechar pasta de trabalho '{wb.Name}' via COM.")
                wb.Close(SaveChanges=False) 
                fechou = True
        
        if fechou:
            time.sleep(1) 
            return True
        
    except Exception:
        pass
    
    # === 2. TENTA MATAR O PROCESSO ====
    try:
        print("AVISO CRÍTICO: Tentando encerrar o processo EXCEL.EXE para liberar o arquivo.")
        subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'], check=True, capture_output=True)
        time.sleep(2) 
        return True
    except subprocess.CalledProcessError as e:
        if "process not found" not in e.stdout.decode().lower():
             print(f"Erro ao tentar matar processo Excel: {e}")
        pass
    except Exception as e:
        print(f"Erro inesperado no fechamento: {e}")

    return False
# ---------------------------------------------------

# FUNÇÃO PARA LER VALIDADE DO CERTIFICADO
def ler_certificado(pfx_path, senha):
    try:
        with open(pfx_path, "rb") as f:
            pfx_data = f.read()

        private_key, certificate, add_certs = pkcs12.load_key_and_certificates(
            pfx_data, senha.encode('utf-8'), backend=default_backend()
        )

        empresa = certificate.subject.rfc4514_string()
        validade = certificate.not_valid_after.replace(tzinfo=None) 

        return empresa, validade 

    except Exception as e:
        print(f"Erro lendo certificado {pfx_path} com senha '{senha}': {e}")
        return None, None

# ---------------------------------------------------
# 1 — VARREDURA DA PASTA DOS CERTIFICADOS
# ---------------------------------------------------
lista_registros = []

print("Iniciando varredura e leitura dos certificados...")

for arquivo in os.listdir(PASTA_CERTIFICADOS):
    if arquivo.lower().endswith(".pfx"):
        caminho = os.path.join(PASTA_CERTIFICADOS, arquivo)

        # 1. TENTA EXTRAIR A SENHA DO NOME DO ARQUIVO (última parte)
        senha_arquivo = SENHA_PADRAO
        try:
            nome_sem_ext = arquivo.replace(".pfx", "")
            partes = [p.strip() for p in nome_sem_ext.split("-")]
            candidata = partes[-1]
            
            if candidata != "" and len(candidata) >= 3 and candidata != SENHA_PADRAO:
                senha_arquivo = candidata
        except Exception:
            pass
        
        empresa, vencimento = None, None
        senha_usada = ""
        
        # --- LÓGICA DE SENHA: PADRÃO > ARQUIVO ---

        # 2. 🥇 PRIMEIRA TENTATIVA: Senha Padrão
        print(f"Arquivo: {arquivo} | 1ª Tentativa: SENHA PADRÃO")
        empresa, vencimento = ler_certificado(caminho, SENHA_PADRAO)
        
        if vencimento:
            senha_usada = SENHA_PADRAO
        else:
            # 3. 🥈 SEGUNDA TENTATIVA: Senha do Arquivo
            if senha_arquivo != SENHA_PADRAO:
                print(f"Arquivo: {arquivo} | 2ª Tentativa: Senha do Arquivo ({senha_arquivo})")
                empresa, vencimento = ler_certificado(caminho, senha_arquivo)
                if vencimento:
                    senha_usada = senha_arquivo
                
        # 4. REGISTRO
        if vencimento:
            
            # --- EXTRAÇÃO DO CNPJ: SOMENTE DO NOME DO ARQUIVO (14 DÍGITOS) ---
            cnpj = ""
            print(f"Buscando 14 dígitos no nome do arquivo...")
            match = re.search(r'\d{14}', arquivo)
            if match:
                cnpj = match.group(0)
            else:
                print("AVISO: 14 dígitos (CNPJ) não encontrados no nome do arquivo. O campo CNPJ ficará vazio.")
            # ----------------------------------------------------------------------
            
            print(f"Sucesso! Certificado lido usando a senha: {senha_usada}. CNPJ Final: {cnpj}")

            lista_registros.append({
                "CNPJ": cnpj, 
                "Empresa": empresa, 
                "Data_Emissao": "",
                "Data_Vencimento": vencimento,
                "Aviso_Enviado": "Não",
                "Dias_Restantes": "",
                "Caminho": caminho
            })
        else:
             print(f"Falha ao ler o certificado {arquivo} com ambas as senhas.")
            
print("Varredura concluída.")

# cria DataFrame
df = pd.DataFrame(lista_registros)

if df.empty:
    print("Nenhum certificado válido foi lido. Processo encerrado.")
    exit()

# converte data para datetime
df["Data_Vencimento"] = pd.to_datetime(df["Data_Vencimento"], errors="coerce")

# calcula dias restantes
hoje = datetime.now()
df["Dias_Restantes"] = (df["Data_Vencimento"] - hoje).dt.days

# ---------------------------------------------------
# 2 — REMOVER CERTIFICADOS REPETIDOS
#    Mantém SOMENTE o mais novo por CNPJ
# ---------------------------------------------------
df_filtrado = df.loc[df.groupby("CNPJ")["Data_Vencimento"].idxmax()].reset_index(drop=True)

# ---------------------------------------------------
# 3 — ATUALIZAR/CRIAR PLANILHA (COM FECHAMENTO E PAUSA)
# ---------------------------------------------------
print("Atualizando planilha Excel...")

# *** 1ª CHAMADA: Garante que o arquivo esteja fechado antes da leitura ***
if fechar_excel_se_aberto(ARQUIVO_EXCEL):
    time.sleep(1) 

try:
    df_existente = pd.read_excel(ARQUIVO_EXCEL, engine="openpyxl")
    df_final = df_filtrado
except:
    df_final = df_filtrado

colunas_para_excel = ["CNPJ", "Empresa", "Data_Emissao", "Data_Vencimento", "Dias_Restantes", "Aviso_Enviado", "Caminho"]
for col in colunas_para_excel:
    if col not in df_final.columns:
        df_final[col] = ""

df_final = df_final[colunas_para_excel]
df_final.to_excel(ARQUIVO_EXCEL, index=False)

print("Planilha atualizada com sucesso.")

# ---------------------------------------------------
# 4 — ENVIAR E-MAIL AUTOMÁTICO (Outlook corporativo)
# ---------------------------------------------------
try:
    outlook = win32.Dispatch("Outlook.Application")
except Exception as e:
    print(f"Erro ao inicializar Outlook: {e}. O envio de e-mail será ignorado.")
    outlook = None

if outlook:
    for idx, row in df_final.iterrows():

        dias = row["Dias_Restantes"]

        if (dias <= DIAS_AVISO or dias < 0) and row["Aviso_Enviado"] == "Não":

            email = outlook.CreateItem(0)
            email.To = EMAIL_DESTINATARIO # <-- USANDO A VARIÁVEL DO ARQUIVO .INI
            email.Subject = f"⚠️ Certificado digital vencido / prestes a vencer"

            email.HTMLBody = f"""
            <p>Olá,</p>
            <p>O certificado digital do (CNPJ: {row['CNPJ']}) está com situação crítica.</p>
            <p><b>Data de Vencimento:</b> {row['Data_Vencimento'].strftime('%d/%m/%Y')}</p>
            <p><b>Dias Restantes:</b> {dias}</p>
            """

            email.Send()

            df_final.loc[idx, "Aviso_Enviado"] = "Sim"

# salva planilha (Garante o salvamento final)
if fechar_excel_se_aberto(ARQUIVO_EXCEL):
    time.sleep(1) 

df_final.to_excel(ARQUIVO_EXCEL, index=False)
print("Avisos enviados quando necessário.")
print("Processo concluído.")