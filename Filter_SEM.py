import pandas as pd
import datetime
import os
import sys
from dotenv import load_dotenv

load_dotenv()

class FilterSEM:
    @staticmethod
    def processar():
        print(">>> Iniciando processamento e filtragem da planilha SEM...")

        # Caminho do arquivo (ajustado para o seu caminho)
        caminho_diretorio = r"C:\Users\DIASDACOSTATIAGO\OneDrive - TK Elevator\Desktop\Trabalho"
        arquivo_entrada = os.path.join(caminho_diretorio, "SEM.XLSX")
        arquivo_saida = os.path.join(caminho_diretorio, "SEM_FILTRADO.xlsx")

        if not os.path.exists(arquivo_entrada):
            print(f"Erro: Arquivo {arquivo_entrada} não encontrado.")
            return

        try:
            # Lê o arquivo Excel
            # Nota: Requer 'pip install pandas openpyxl'
            df = pd.read_excel(arquivo_entrada)
            qtd_inicial = len(df)

            # --- REGRA 1: Filtra coluna 'Skip' vazias ---
            if 'Skip' in df.columns:
                df = df[df['Skip'].isna() | (df['Skip'] == '')]
            else:
                print("Aviso: Coluna 'Skip' não encontrada, pulando este filtro.")
            
            # --- REGRA 2: Filtros de Data e Hora ---
            # Prepara variáveis de comparação
            hoje = datetime.date.today()
            ontem = hoje - datetime.timedelta(days=1)
            
            # Definição dos horários limites
            meio_dia = datetime.time(12, 0, 0)
            oito_horas = datetime.time(8, 0, 0)

            print(f"Filtrando para datas: Hoje ({hoje}) até 12:00 | Ontem ({ontem}) após 08:00")

            def aplicar_logica_horario(row):
                # Extrai e converte a Data
                data_val = row['Data code DU']
                
                # Verifica se é nulo
                if pd.isna(data_val):
                    return False

                # Conversão segura de data
                if isinstance(data_val, pd.Timestamp):
                    data_val = data_val.date()
                elif isinstance(data_val, datetime.datetime):
                    data_val = data_val.date()
                elif isinstance(data_val, str):
                    # Tenta converter string para data caso o Excel tenha lido como texto
                    try:
                        data_val = datetime.datetime.strptime(data_val, "%Y-%m-%d").date()
                    except:
                        try:
                            data_val = datetime.datetime.strptime(data_val, "%d/%m/%Y").date()
                        except:
                            return False # Formato desconhecido
                
                # Extrai e converte a Hora ('DU entrada a')
                hora_val = row['DU entrada a']
                
                if pd.isna(hora_val):
                    return False

                # Conversão segura de hora
                if isinstance(hora_val, pd.Timestamp): 
                    hora_val = hora_val.time()
                elif isinstance(hora_val, datetime.datetime):
                    hora_val = hora_val.time()
                elif isinstance(hora_val, str):
                    try:
                        hora_val = datetime.datetime.strptime(hora_val, "%H:%M:%S").time()
                    except:
                        return False # Formato inválido
                
                # Garante que temos um objeto time para comparar
                if not isinstance(hora_val, datetime.time):
                    return False

                # --- LÓGICA DO FILTRO ---
                
                # 1. Se for HOJE: Aceitar apenas se for ANTES do meio dia (< 12:00)
                if data_val == hoje:
                    if hora_val < meio_dia:
                        return True
                    else:
                        return False
                
                # 2. Se for ONTEM: Aceitar apenas se for DEPOIS das 8 da manhã (> 08:00)
                if data_val == ontem:
                    if hora_val > oito_horas:
                        return True
                    else:
                        return False
                
                # Qualquer outra data (incluindo 2 dias atrás) retorna False e é removida
                return False

            # Aplica a função linha a linha
            if 'Data code DU' in df.columns and 'DU entrada a' in df.columns:
                mask = df.apply(aplicar_logica_horario, axis=1)
                df_final = df[mask]
            else:
                print("Erro: Colunas 'Data code DU' ou 'DU entrada a' não encontradas.")
                return

            # Salva o resultado
            df_final.to_excel(arquivo_saida, index=False)
            
            print(f"Filtro concluído.")
            print(f"Linhas iniciais: {qtd_inicial}")
            print(f"Linhas finais: {len(df_final)}")
            print(f"Arquivo salvo em: {arquivo_saida}")

        except Exception as e:
            print(f"Erro crítico ao filtrar planilha: {e}")
            print("Dica: Verifique se instalou o pandas: pip install pandas openpyxl")

if __name__ == "__main__":
    FilterSEM.processar()