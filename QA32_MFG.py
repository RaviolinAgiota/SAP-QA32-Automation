import sys
import os
import datetime
import calendar
from dotenv import load_dotenv

load_dotenv()

class SapQA32: 
    def __init__(self, session):
        # Recebe a sessão logada do main.py
        self.session = session

    def run(self):
        """Executa a transação QA32 na sessão fornecida."""
        
        if not self.session:
            print("Erro: Nenhuma sessão SAP válida fornecida para o QA32.")
            return

        try:
            print("Iniciando passos da QA32...")
            # Maximizar a janela (garantia)
            self.session.findById("wnd[0]").maximize()

            # Inserir transação QA32
            self.session.findById("wnd[0]/tbar[0]/okcd").text = "QA32"
            self.session.findById("wnd[0]").sendVKey(0) # Enter


            # --- CÁLCULO DA DATA (1 mês atrás) ---
            hoje = datetime.date.today()
            
            # Subtrai 1 do mês atual
            mes_anterior = hoje.month - 1
            ano_corrigido = hoje.year

            # Se for Janeiro (1), volta para Dezembro (12) do ano anterior
            if mes_anterior == 0:
                mes_anterior = 12
                ano_corrigido -= 1
            
            # Tenta criar a data mantendo o dia. Se falhar (ex: 30 de Fev), pega o último dia do mês.
            try:
                data_um_mes_atras = datetime.date(ano_corrigido, mes_anterior, hoje.day)
            except ValueError:
                ultimo_dia_mes = calendar.monthrange(ano_corrigido, mes_anterior)[1]
                data_um_mes_atras = datetime.date(ano_corrigido, mes_anterior, ultimo_dia_mes)
            
            # Formata para DD.MM.AAAA (Padrão SAP BR geralmente)
            data_formatada = data_um_mes_atras.strftime("%d.%m.%Y")
            print(f"Data calculada para filtro: {data_formatada}")
            # -------------------------------------

            # Preencher campos de filtro
            self.session.findById("wnd[0]/usr/ctxtQL_ENSTD-LOW").text = data_formatada
            self.session.findById("wnd[0]/usr/ctxtQL_WERKS-LOW").text = "5001"
            self.session.findById("wnd[0]/usr/ctxtQL_HERKT-LOW").text = "01"
            self.session.findById("wnd[0]/usr/txtQL_MAX_R").text = "" 

            # Manipulação do campo VARIANT (Atualizado para inserção direta)
            self.session.findById("wnd[0]/usr/ctxtVARIANT").text = "/DEQF_MFG"
            self.session.findById("wnd[0]/usr/radP_UD").setFocus()

            # Executar o relatório (F8)
            self.session.findById("wnd[0]/tbar[1]/btn[8]").press()

            # Exportar
            try:
                self.session.findById("wnd[0]/tbar[1]/btn[47]").press()
            except:
                print("Botão de exportação não encontrado ou desabilitado (talvez relatório vazio?).")
                return

            # Configurar caminhos
            # Mantive a configuração do caminho para garantir que salva na pasta correta
            caminho_diretorio = os.getenv("PATH_TRABALHO")
            nome_arquivo = "COM.XLSX"

            # Janela de diálogo para salvar
            self.session.findById("wnd[1]/usr/ctxtDY_PATH").text = caminho_diretorio
            self.session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = nome_arquivo
            self.session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 8
            
            # Salvar (Botão 11)
            self.session.findById("wnd[1]/tbar[0]/btn[11]").press()

            # Voltar para a tela inicial (conforme o novo script)
            self.session.findById("wnd[0]/tbar[0]/btn[3]").press() # Back
            self.session.findById("wnd[0]/tbar[0]/btn[3]").press() # Back

            print("QA32 finalizado com sucesso.")

        except Exception as e:
            print(f"Ocorreu um erro durante a execução da QA32: {e}")