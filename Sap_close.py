import os

class SapClose:
    @staticmethod
    def fechar():
        try: os.system("taskkill /F /IM saplogon.exe")
        except Exception as e: print(f"Erro ao fechar o SAP: {e}")
        
if __name__ == "__main__":
    SapClose.fechar()