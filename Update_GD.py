import pandas as pd
import os
import win32com.client
import sys
import datetime
from dotenv import load_dotenv

load_dotenv()

class UpdateGD:
    @staticmethod
    def processar():
        print(">>> Iniciando atualização da planilha GD N2_FY 25_26 via Excel App...")

        # --- Configuração dos Caminhos ---
        base_path = os.getenv("PATH_TRABALHO")
        # Caminho da pasta compartilhada
        gd_path = os.getenv("PATH_GD_SHARED")
        
        arquivo_origem = os.path.join(base_path, "SEM_FILTRADO.xlsx")
        arquivo_com = os.path.join(base_path, "COM.XLSX") 
        arquivo_destino = os.path.join(base_path, "GD N2_FY 25_26.xlsx")

        # --- Configuração dos Usuários ---
        id_romulo = int(os.getenv("ID_ROMULO"))
        id_diego = int(os.getenv("ID_DIEGO"))
        id_rafaella = int(os.getenv("ID_RAFAELLA"))

        # Verificações de existência dos arquivos de LEITURA
        if not os.path.exists(arquivo_origem):
            print(f"Erro: Arquivo de origem não encontrado: {arquivo_origem}")
            return
        
        # O arquivo de destino precisa existir
        if not os.path.exists(arquivo_destino):
            print(f"Erro: Arquivo de destino não encontrado: {arquivo_destino}")
            return

        try:
            # ==========================================
            # 1. CÁLCULOS (Usando Pandas)
            # ==========================================
            print("Lendo dados e calculando métricas...")
            
            # --- Leitura SEM ---
            df = pd.read_excel(arquivo_origem)
            if 'Autor da DU' in df.columns:
                df['Autor da DU'] = pd.to_numeric(df['Autor da DU'], errors='coerce')
            
            def calcular_metricas(user_id):
                # Total Inspecionado (Todas as linhas do autor)
                total = len(df[df['Autor da DU'] == user_id])
                
                # Aprovados (Code DU = APRO)
                apro = 0
                if 'Code DU' in df.columns:
                    series_code = df['Code DU'].astype(str).str.strip().str.upper()
                    apro = len(df[(df['Autor da DU'] == user_id) & (series_code == 'APRO')])
                return total, apro

            # Cálculos individuais
            total_romulo, apro_romulo = calcular_metricas(id_romulo)
            total_diego, apro_diego = calcular_metricas(id_diego)
            total_rafaella, apro_rafaella = calcular_metricas(id_rafaella)
            
            # Soma dos totais de inspeção para o campo F66
            valor_total_sem = total_diego + total_romulo + total_rafaella

            print(f"SEM -> Total Geral: {valor_total_sem}")
            print(f"Romulo -> Total: {total_romulo} | Apro: {apro_romulo}")
            print(f"Diego  -> Total: {total_diego} | Apro: {apro_diego}")
            print(f"Rafaella -> Total: {total_rafaella} | Apro: {apro_rafaella}")

            # --- Leitura COM ---
            total_com_centro = 0
            data_mais_antiga_str = None
            
            if os.path.exists(arquivo_com):
                try:
                    df_com = pd.read_excel(arquivo_com)
                    # Contagem Centro
                    if 'Centro' in df_com.columns:
                        total_com_centro = df_com['Centro'].count()
                    
                    # Data mais antiga
                    if 'Fim do controle' in df_com.columns:
                        dates = pd.to_datetime(df_com['Fim do controle'], errors='coerce')
                        dates_validas = dates.dropna()
                        if not dates_validas.empty:
                            # Formata estritamente para DD/MM/AAAA
                            data_mais_antiga_str = dates_validas.min().strftime("%d/%m/%Y")
                            print(f"COM -> Data antiga encontrada: {data_mais_antiga_str}")
                except Exception as e:
                    print(f"Erro ao ler COM: {e}")
            
            # ==========================================
            # 2. ATUALIZAÇÃO VIA EXCEL APPLICATION (WIN32)
            # ==========================================
            print("Abrindo Excel para atualização segura na nuvem...")
            
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False 

            try:
                wb = excel.Workbooks.Open(arquivo_destino)
                
                try:
                    ws = wb.Sheets("GD FY 25_26")
                except:
                    print("Aba 'GD FY 25_26' não encontrada, usando a primeira aba.")
                    ws = wb.Sheets(1)

                # --- Escrita dos Dados ---
                
                # F66 -> Total Somado (Romulo + Diego + Rafaella)
                ws.Range("F66").Value = valor_total_sem
                
                # H66 -> Texto Romulo
                ws.Range("H66").Value = f"Romulo: {total_romulo}"
                
                # H67 -> Texto Diego
                ws.Range("H67").Value = f"Diego: {total_diego}"

                # H68 -> Texto Rafaella
                ws.Range("H68").Value = f"Rafaella: {total_rafaella}"

                # C62 -> Total COM
                if total_com_centro > 0:
                    ws.Range("C62").Value = total_com_centro
                
                # F62 -> Data Mais Antiga
                if data_mais_antiga_str:
                    # Usamos aspas simples antes da data para forçar o Excel a entender como texto
                    ws.Range("F62").Value = f"'{data_mais_antiga_str}"
                    print(f"Data escrita em F62: {data_mais_antiga_str}")

                # Salva e Fecha
                print("Salvando alterações...")
                wb.Save()
                print(">>> Sucesso! Arquivo atualizado via Excel.")

            except Exception as e:
                print(f"Erro durante a manipulação do Excel: {e}")
            finally:
                if 'wb' in locals():
                    wb.Close(SaveChanges=False) 
                excel.Quit()
                del excel

        except Exception as e:
            print(f"Erro crítico no processo: {e}")

if __name__ == "__main__":
    UpdateGD.processar()