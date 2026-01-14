import os
import sys
import time
from dotenv import load_dotenv

# IMPORTANTE: Usamos 'as' para dar apelidos às classes e evitar conflito de nomes
from Sap_login import LoginSaP
from QA32_MFG import SapQA32 as SapQA32_MFG
from QA32_SEM import SapQA32 as SapQA32_SEM
from Filter_SEM import FilterSEM
from Update_GD import UpdateGD 
from Sap_close import SapClose

def run():
    print("=== Iniciando o script de automação SAP ===")
    
    # 1. Realiza Login
    print(">> Etapa 1: Login")
    login_bot = LoginSaP()
    
    # PEGA OS DADOS DO ARQUIVO .ENV
    user_env = os.getenv("SAP_USER")
    pass_env = os.getenv("SAP_PASSWORD")
    
    # Passa as variáveis seguras
    session = login_bot.Login(usuario=user_env, senha=pass_env)
    
    if not session:
        print("Falha crítica: Não foi possível obter a sessão do SAP. Encerrando.")
        return

    print("Login verificado com sucesso.")

    # 2. Executa QA32 MFG
    print(">> Etapa 2: Transação QA32 (MFG)")
    try:
        qa32_mfg = SapQA32_MFG(session)
        qa32_mfg.run()
    except Exception as e:
        print(f"Erro na etapa MFG: {e}")

    # 3. Executa QA32 SEM 
    print(">> Etapa 3: Transação QA32 (SEM)")
    try:
        qa32_sem = SapQA32_SEM(session)
        qa32_sem.run()
    except Exception as e:
        print(f"Erro na etapa SEM: {e}")

    # 4. Filtragem da Planilha SEM
    print(">> Etapa 4: Filtrando Planilha SEM")
    
    # Força o fechamento do Excel para liberar os arquivos
    print("Fechando Excel para liberar arquivos...")
    try:
        os.system("taskkill /F /IM excel.exe")
        time.sleep(3) 
    except:
        pass

    try:
        FilterSEM.processar()
    except Exception as e:
        print(f"Erro ao filtrar planilha: {e}")

    # 5. Atualização da Planilha GD 
    print(">> Etapa 5: Atualizando Planilha GD (Romulo/Diego)")
    try:
        UpdateGD.processar()
    except Exception as e:
        print(f"Erro ao atualizar GD: {e}")

    print("Todas as transações e processamentos foram concluídos.")

    # 6. Fecha o SAP
    print(">> Etapa 6: Fechando o SAP")
    SapClose.fechar()
    
    print("=== Script de automação concluído ===")

if __name__ == "__main__":
    run()