import time
import subprocess
import win32com.client
import os
from dotenv import load_dotenv

load_dotenv()

class LoginSaP:
    def __init__(self):
        self.session = None

    def Login(self, usuario=None, senha=None):
        """
        Realiza o login no SAP GUI.
        Se já estiver aberto, conecta na sessão ativa.
        Se não, abre o SAP e faz login.
        """
        try:
            # Tenta conectar primeiro caso já esteja aberto para ganhar tempo
            SapGuiAuto = win32com.client.GetObject("SAPGUI")
            application = SapGuiAuto.GetScriptingEngine
            connection = application.Children(0)
            self.session = connection.Children(0)
            print("Já existe uma sessão SAP aberta. Conectando...")
            return self.session
        except:
            print("SAP não encontrado. Iniciando nova instância...")

        # Configurações
        Ambiente = "TPR"
        PathAcess = r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\sapshcut.exe"
        client = "010"
        
        # Verifica se o caminho do SAP está correto
        if not os.path.exists(PathAcess):
            print(f"Erro: Executável não encontrado em {PathAcess}")
            return None

        user = usuario if usuario else "8id"
        password = senha if senha else "senha"

        # Abre o SAP
        cmd = [PathAcess, f"-system={Ambiente}", f"-client={client}", f"-user={user}", f"-pw={password}", "-max"]
        subprocess.Popen(cmd)
        
        # Loop inteligente para aguardar o SAP abrir (em vez de sleep fixo)
        print("Aguardando inicialização do SAP...")
        for i in range(20):
            try:
                time.sleep(1)
                SapGuiAuto = win32com.client.GetObject("SAPGUI")
                application = SapGuiAuto.GetScriptingEngine
                connection = application.Children(0)
                self.session = connection.Children(0)
                print("Conexão estabelecida!")
                break
            except:
                if i == 19:
                    print("Erro: Timeout ao tentar conectar no SAP.")
                    return None
                continue

        # Tratamento de Popups iniciais (se houver)
        try:
            if self.session.ActiveWindow.Name == "wnd[1]":
                self.session.findById("wnd[1]/tbar[0]/btn[0]").press()
        except:
            pass

        self.session.findById("wnd[0]").maximize()
        
        return self.session

if __name__ == "__main__":
    login = LoginSaP()
    login.Login()