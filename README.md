# Automação de Relatórios de Qualidade SAP (QA32) 🚀

Este projeto é uma solução de RPA (Robotic Process Automation) desenvolvida em Python para automatizar a extração, tratamento e reporte de dados de qualidade (Transação QA32) do sistema SAP ERP.

O script reduz o tempo de execução manual, mitiga erros humanos na filtragem de dados e garante a atualização de indicadores de gestão (GD) em drives compartilhados.

## ⚙️ Funcionalidades

- **Login Automático SAP GUI:** Gerenciamento de sessão e reconexão automática caso o SAP já esteja aberto.
- **Extração de Dados (ETL):** - Executa a transação `QA32` com variantes específicas (`MFG` e `SEM`).
  - Calcula datas dinamicamente (ex: filtro automático do mês anterior).
  - Exporta relatórios brutos para Excel.
- **Filtragem Inteligente com Pandas:**
  - Aplicação de regras de negócio complexas baseadas em horário (ex: dados de "hoje" apenas até 12:00, dados de "ontem" apenas após 08:00).
- **Integração com Excel (Win32):**
  - Atualiza planilhas gerenciais existentes sem quebrar fórmulas ou formatação, utilizando a API COM do Windows.
- **Segurança:** Utilização de variáveis de ambiente para ocultar credenciais e caminhos sensíveis.

## 🛠️ Tecnologias Utilizadas

- **Python 3.x**
- **Pandas:** Manipulação e limpeza de dados.
- **PyWin32 (win32com):** Automação da interface do SAP GUI e do Microsoft Excel.
- **OpenPyXL:** Leitura/Escrita de arquivos .xlsx.
- **Dotenv:** Gerenciamento seguro de variáveis de ambiente.

## 📂 Estrutura do Projeto

- `main.py`: Orquestrador principal que executa o pipeline completo.
- `Sap_login.py`: Classe responsável pela conexão e autenticação segura no SAP.
- `QA32_MFG.py` / `QA32_SEM.py`: Scripts modulares para extração de diferentes variantes da transação.
- `Filter_SEM.py`: Processamento de dados usando Pandas (Data Cleaning).
- `Update_GD.py`: Consolidação dos dados e atualização do dashboard final.

## 🚀 Como Executar

### Pré-requisitos

- Windows OS (Devido à dependência do SAP GUI e Win32com).
- SAP GUI instalado e configurado.
- Python instalado.

### Passo a Passo

1. **Clone o repositório:**
   ```bash
   git clone [https://github.com/RaviolinAgiota/sap-qa32-automation.git](https://github.com/RaviolinAgiota/sap-qa32-automation.git)
   cd sap-qa32-automation
   ```
