# Dependências principais
customtkinter==5.2.0
pandas==2.0.3
openpyxl==3.1.2

# Dependências para leitura/escrita de Excel
XlsxWriter==3.1.2
xlrd==2.0.1

# Dependência para interface moderna
customtkinter>=5.2.0

# pip install -r requirements.txt
# Manualmente: 
- pip install customtkinter pandas openpyxl XlsxWriter xlrd
# Criar executável: 
- pyinstaller --onefile --noconsole --icon icons\icon.ico --name GeradorBMQ app.py