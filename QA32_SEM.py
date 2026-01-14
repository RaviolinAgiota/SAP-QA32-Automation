import sys
import os
import datetime
import calendar
import time
from dotenv import load_dotenv

load_dotenv()

class SapQA32: 
    def __init__(self, session):
        # Recebe a sessão logada do main.py
        self.session = session

    def run(self):
        """Executa a transação QA32 (Variante SEM) na sessão fornecida."""
        
        if not self.session:
            print("Erro: Nenhuma sessão SAP válida fornecida para QA32_SEM.")
            return

        try:
            print("Iniciando passos da QA32 (SEM)...")
            
            # Pausa de segurança para garantir estabilidade do SAP
            time.sleep(2)
            
            try:
                self.session.findById("wnd[0]").maximize()
            except:
                pass

            # --- CORREÇÃO PRINCIPAL ---
            # Usamos '/nQA32' em vez de 'QA32'.
            # O '/n' força o SAP a sair da transação anterior e abrir a nova,
            # corrigindo o erro de "control not found" se ele estiver na tela errada.
            self.session.findById("wnd[0]/tbar[0]/okcd").text = "/nQA32"
            self.session.findById("wnd[0]").sendVKey(0)

            # Selecionar Radio Button
            # Adicionamos uma pequena espera caso a tela demore a carregar
            try:
                self.session.findById("wnd[0]/usr/radP_UD").select()
            except:
                time.sleep(2) # Espera carregar
                self.session.findById("wnd[0]/usr/radP_UD").select()

            # --- CÁLCULO DA DATA (1 mês atrás) ---
            hoje = datetime.date.today()
            mes_anterior = hoje.month - 1
            ano_corrigido = hoje.year

            if mes_anterior == 0:
                mes_anterior = 12
                ano_corrigido -= 1
            
            try:
                data_um_mes_atras = datetime.date(ano_corrigido, mes_anterior, hoje.day)
            except ValueError:
                ultimo_dia_mes = calendar.monthrange(ano_corrigido, mes_anterior)[1]
                data_um_mes_atras = datetime.date(ano_corrigido, mes_anterior, ultimo_dia_mes)
            
            data_formatada = data_um_mes_atras.strftime("%d.%m.%Y")
            print(f"Data calculada para filtro (SEM): {data_formatada}")
            # -------------------------------------

            # Preencher campos
            self.session.findById("wnd[0]/usr/ctxtQL_ENSTD-LOW").text = data_formatada
            self.session.findById("wnd[0]/usr/ctxtQL_WERKS-LOW").text = "5001"
            self.session.findById("wnd[0]/usr/ctxtQL_HERKT-LOW").text = "01"
            self.session.findById("wnd[0]/usr/txtQL_MAX_R").text = "" 

            # Variante /DEQF_IND
            self.session.findById("wnd[0]/usr/ctxtVARIANT").text = "/DEQF_IND"
            self.session.findById("wnd[0]/usr/ctxtVARIANT").setFocus()
            self.session.findById("wnd[0]/usr/ctxtVARIANT").caretPosition = 9

            # Executar (F8)
            self.session.findById("wnd[0]/tbar[1]/btn[8]").press()

            # Exportar
            try:
                self.session.findById("wnd[0]/tbar[1]/btn[47]").press()
            except:
                print("Botão de exportação não encontrado (SEM) - Talvez sem dados.")
                self.voltar_tela_inicial()
                return

            # Configurar nome do arquivo
            caminho_diretorio = os.getenv("PATH_TRABALHO")
            nome_arquivo = "SEM.XLSX"

            self.session.findById("wnd[1]/usr/ctxtDY_PATH").text = caminho_diretorio
            self.session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = nome_arquivo
            self.session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 8
            
            # Salvar
            self.session.findById("wnd[1]/tbar[0]/btn[11]").press()

            # Voltar para a tela inicial
            self.voltar_tela_inicial()

            print("QA32 SEM finalizado com sucesso.")

        except Exception as e:
            print(f"Erro na execução do QA32 SEM: {e}")

    def voltar_tela_inicial(self):
        """Função auxiliar para voltar à tela inicial do SAP"""
        try:
            self.session.findById("wnd[0]/tbar[0]/btn[3]").press() # Back
            self.session.findById("wnd[0]/tbar[0]/btn[3]").press() # Back
        except:
            pass