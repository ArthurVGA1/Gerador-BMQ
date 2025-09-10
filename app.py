import sys
import os
import platform
import subprocess
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QLabel, QPushButton, QLineEdit, QFileDialog, 
                             QMessageBox, QFrame, QHBoxLayout, QTableWidget,
                             QTableWidgetItem, QHeaderView, QAbstractItemView,
                             QProgressDialog)
from PyQt5.QtCore import Qt, QSize, QStandardPaths
from PyQt5.QtGui import QFont, QPalette, QColor, QIcon, QDragEnterEvent, QDropEvent

# Importe sua classe TransformadorPlanilha (mantida da versão original)
from transformador import TransformadorPlanilha


class App(QMainWindow):
    def __init__(self, parent=None):
        super().__init__()
        
        self.parent = parent  # Referência à janela principal

        self.arquivos_excel = []
        self.arquivos_gerados = []
        self.pasta_destino = self.obter_pasta_destino()
        self.processo_cancelado = False

        self.setup_ui()

    def setup_ui(self):
        self.setWindowTitle("Gerador .BMQ por Planilha - Modo Massa")
        self.setFixedSize(800, 800)  # Aumentei a altura para caber o novo botão
        
        # Remover a barra de título padrão
        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setWindowIcon(QIcon("./icons/icon.png"))

        # Configurar paleta de cores para tema escuro
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(40, 40, 40))
        palette.setColor(QPalette.WindowText, QColor(220, 220, 220))
        palette.setColor(QPalette.Base, QColor(50, 50, 50))
        palette.setColor(QPalette.Text, QColor(220, 220, 220))
        palette.setColor(QPalette.Button, QColor(70, 70, 70))
        palette.setColor(QPalette.ButtonText, QColor(220, 220, 220))
        palette.setColor(QPalette.Highlight, QColor(30, 144, 229))
        self.setPalette(palette)

        # Widget central
        central_widget = QWidget()
        central_widget.setObjectName("centralWidget")
        central_widget.setStyleSheet("""
            #centralWidget {
                background-color: #282828;
                border: 1px solid #3E3E3E;
                border-radius: 8px;
            }
        """)
        self.setCentralWidget(central_widget)

        # Layout principal
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # Barra de título personalizada
        title_bar = QWidget()
        title_bar.setFixedHeight(30)
        title_bar.setStyleSheet("background-color: #282828; border-top-left-radius: 8px; border-top-right-radius: 8px;")
        title_bar_layout = QHBoxLayout(title_bar)
        title_bar_layout.setContentsMargins(10, 0, 10, 0)
        
        # Ícone do aplicativo
        icon_label = QLabel()
        icon_label.setPixmap(QIcon("icons\icon.ico").pixmap(16, 16))
        icon_label.setStyleSheet("padding-right: 5px;")
        
        title_label = QLabel("Gerador .BMQ por Planilha - Modo Massa")
        title_label.setStyleSheet("color: #DEDEDE; font-weight: bold;")
        
        # Botões da barra de título
        btn_minimize = QPushButton(" − ")
        btn_minimize.setFixedSize(20, 20)
        btn_minimize.setStyleSheet("""
            QPushButton {
                background-color: #FFBD2E;
                color: black;
                border-radius: 10px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #E1A327;
            }
        """)
        btn_minimize.clicked.connect(self.showMinimized)
        
        # Botão de fechar
        close_btn = QPushButton(" × ")
        close_btn.setFixedSize(20, 20)
        close_btn.setStyleSheet("""
            QPushButton {
                background-color: #FF5F56;
                color: black;
                border-radius: 10px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #E0443E;
            }
        """)
        close_btn.clicked.connect(self.close)
        
        title_bar_layout.addWidget(icon_label)
        title_bar_layout.addWidget(title_label)
        title_bar_layout.addStretch()
        title_bar_layout.addWidget(btn_minimize)
        title_bar_layout.addWidget(close_btn)
        
        main_layout.addWidget(title_bar)

        # Frame com bordas arredondadas
        frame = QFrame()
        frame.setObjectName("mainFrame")
        frame.setStyleSheet("""
            #mainFrame {
                background-color: #2B2B2B;
                border-bottom-left-radius: 15px;
                border-bottom-right-radius: 15px;
            }
        """)
        frame_layout = QVBoxLayout(frame)
        frame_layout.setContentsMargins(20, 20, 20, 20)
        frame_layout.setSpacing(0)
        
        # Botão para voltar ao modo individual
        self.btn_modo_individual = QPushButton("📄 Modo Individual")
        self.btn_modo_individual.setFixedHeight(35)
        self.btn_modo_individual.setFont(QFont("Segoe UI", 11))
        self.btn_modo_individual.setStyleSheet("""
            QPushButton {
                background-color: #7B1FA2;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #6A1B9A;
            }
            QPushButton:pressed {
                background-color: #4A148C;
            }
        """)
        self.btn_modo_individual.clicked.connect(self.voltar_para_individual)
        frame_layout.addWidget(self.btn_modo_individual)
        frame_layout.addSpacing(10)

        # Título
        titulo = QLabel("📊 Gerador .BMQ - Modo Massa")
        titulo.setFont(QFont("Segoe UI", 18, QFont.Bold))
        titulo.setStyleSheet("color: #DEDEDE;")
        titulo.setAlignment(Qt.AlignCenter)
        frame_layout.addWidget(titulo)
        frame_layout.addSpacing(15)

        # Botão para selecionar múltiplos arquivos
        self.btn_arquivos = QPushButton("Selecionar Planilhas Excel")
        self.btn_arquivos.setFixedHeight(40)
        self.btn_arquivos.setFont(QFont("Segoe UI", 11))
        self.btn_arquivos.setStyleSheet("""
            QPushButton {
                background-color: #3B8ED0;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #3679B5;
            }
            QPushButton:pressed {
                background-color: #2C6399;
            }
        """)
        self.btn_arquivos.clicked.connect(self.escolher_arquivos)
        frame_layout.addWidget(self.btn_arquivos)
        frame_layout.addSpacing(5)

        # Label para mostrar arquivos selecionados
        self.label_arquivos = QLabel("Nenhum arquivo selecionado")
        self.label_arquivos.setFont(QFont("Segoe UI", 8))
        self.label_arquivos.setAlignment(Qt.AlignCenter)
        self.label_arquivos.setWordWrap(True)
        self.label_arquivos.setMinimumHeight(40)
        self.label_arquivos.setAcceptDrops(True)
        self.label_arquivos.dragEnterEvent = self.dragEnterEvent
        self.label_arquivos.dropEvent = self.dropEvent
        frame_layout.addWidget(self.label_arquivos)
        frame_layout.addSpacing(10)

        # Tabela para configurar códigos e documentos
        self.tabela_config = QTableWidget()
        self.tabela_config.setColumnCount(3)
        self.tabela_config.setHorizontalHeaderLabels(["Arquivo", "Código Lote", "Documento"])
        self.tabela_config.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tabela_config.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tabela_config.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tabela_config.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabela_config.cellDoubleClicked.connect(self.on_cell_double_clicked)
        self.tabela_config.setEditTriggers(QAbstractItemView.DoubleClicked)
        self.tabela_config.setStyleSheet("""
            QTableWidget {
                background-color: #343434;
                color: #DEDEDE;
                gridline-color: #4E4E4E;
                border: 1px solid #4E4E4E;
                border-radius: 5px;
            }
            QTableWidget::item {
                padding: 5px;
                border-bottom: 1px solid #4E4E4E;
            }
            QTableWidget::item:selected {
                background-color: #666666;
            }
            QHeaderView::section {
                background-color: #2B2B2B;
                color: #DEDEDE;
                padding: 5px;
                border: none;
                border-bottom: 2px solid #4E4E4E;
            }
        """)
        frame_layout.addWidget(self.tabela_config)
        frame_layout.addSpacing(15)

        # Botões de ação para a tabela
        botoes_layout = QHBoxLayout()
        
        # Botão para limpar toda a lista
        self.btn_limpar_tudo = QPushButton("🗑️ Limpar Tudo")
        self.btn_limpar_tudo.setFixedHeight(35)
        self.btn_limpar_tudo.setFont(QFont("Segoe UI", 10))
        self.btn_limpar_tudo.setStyleSheet("""
            QPushButton {
                background-color: #D32F2F;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #B71C1C;
            }
            QPushButton:pressed {
                background-color: #8B0000;
            }
            QPushButton:disabled {
                background-color: #4A4A4A;
                color: #7D7D7D;
            }
        """)
        self.btn_limpar_tudo.clicked.connect(self.limpar_tudo)
        self.btn_limpar_tudo.setEnabled(False)
        botoes_layout.addWidget(self.btn_limpar_tudo)
        
        # Botão para remover selecionados
        self.btn_remouter_selecionados = QPushButton("➖ Remover Selecionados")
        self.btn_remouter_selecionados.setFixedHeight(35)
        self.btn_remouter_selecionados.setFont(QFont("Segoe UI", 10))
        self.btn_remouter_selecionados.setStyleSheet("""
            QPushButton {
                background-color: #F57C00;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #E65100;
            }
            QPushButton:pressed {
                background-color: #BF360C;
            }
            QPushButton:disabled {
                background-color: #4A4A4A;
                color: #7D7D7D;
            }
        """)
        self.btn_remouter_selecionados.clicked.connect(self.remover_selecionados)
        self.btn_remouter_selecionados.setEnabled(False)
        botoes_layout.addWidget(self.btn_remouter_selecionados)
        
        # Botão para substituir arquivo
        self.btn_substituir_arquivo = QPushButton("🔄 Substituir Arquivo")
        self.btn_substituir_arquivo.setFixedHeight(35)
        self.btn_substituir_arquivo.setFont(QFont("Segoe UI", 10))
        self.btn_substituir_arquivo.setStyleSheet("""
            QPushButton {
                background-color: #0288D1;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #01579B;
            }
            QPushButton:pressed {
                background-color: #003C8F;
            }
            QPushButton:disabled {
                background-color: #4A4A4A;
                color: #7D7D7D;
            }
        """)
        self.btn_substituir_arquivo.clicked.connect(self.substituir_arquivo_selecionado)
        self.btn_substituir_arquivo.setEnabled(False)
        botoes_layout.addWidget(self.btn_substituir_arquivo)
        
        frame_layout.addLayout(botoes_layout)
        frame_layout.addSpacing(15)

        # Botão para gerar arquivos
        self.btn_gerar = QPushButton("🚀 Gerar .BMQ em Massa")
        self.btn_gerar.setFixedHeight(45)
        self.btn_gerar.setFont(QFont("Segoe UI", 11, QFont.Bold))
        self.btn_gerar.setStyleSheet("""
            QPushButton {
                background-color: #1E88E5;
                color: white;
                border: none;
                border-radius: 5px;
            }
            QPushButton:hover {
                background-color: #1565C0;
            }
            QPushButton:pressed {
                background-color: #0D47A1;
            }
            QPushButton:disabled {
                background-color: #4A4A4A;
                color: #7D7D7D;
            }
        """)
        self.btn_gerar.clicked.connect(self.gerar_em_massa)
        self.btn_gerar.setEnabled(False)
        frame_layout.addWidget(self.btn_gerar)
        frame_layout.addSpacing(10)

        # Botão para abrir pasta
        self.btn_abrir_pasta = QPushButton("📂 Abrir Pasta dos Arquivos Gerados")
        self.btn_abrir_pasta.setFixedHeight(35)
        self.btn_abrir_pasta.setFont(QFont("Segoe UI", 11))
        self.btn_abrir_pasta.setStyleSheet("""
            QPushButton {
                background-color: #1F5721;
                color: white;
                border: none;
                border-radius: 5px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #1c581f;
            }
            QPushButton:pressed {
                background-color: #164816;
            }
            QPushButton:disabled {
                background-color: #4A4A4A;
                color: #7D7D7D;
            }
        """)
        self.btn_abrir_pasta.clicked.connect(self.abrir_pasta)
        self.btn_abrir_pasta.setEnabled(False)
        frame_layout.addWidget(self.btn_abrir_pasta)

        # Adiciona o frame ao layout principal
        main_layout.addWidget(frame)

        # Rodapé
        rodape = QLabel("© 2025 - Gerador BMQ ")
        rodape.setFont(QFont("Segoe UI", 6))
        rodape.setStyleSheet("color: #7D7D7D; padding: 5px;")
        rodape.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(rodape)
        
        # Habilitar drag and drop para a janela principal também
        self.setAcceptDrops(True)
        
        # Conectar sinais da tabela
        self.tabela_config.itemSelectionChanged.connect(self.atualizar_botoes_habilitados)
        
        # Variáveis para arrastar a janela
        self.oldPos = None
    
    def on_cell_double_clicked(self, row, column):
        if column == 0:  # Verifica se foi na primeira coluna (coluna 0)
            self.substituir_arquivo_selecionado()

    def dragEnterEvent(self, event: QDragEnterEvent):
        # Verificar se os arquivos arrastados são arquivos Excel
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and all(url.isLocalFile() for url in urls):
                # Verificar se todos são arquivos Excel
                excel_files = all(url.toLocalFile().lower().endswith(('.xlsx', '.xls')) for url in urls)
                if excel_files:
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent):
        # Processar os arquivos soltos
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            excel_files = [url.toLocalFile() for url in urls if url.isLocalFile() and url.toLocalFile().lower().endswith(('.xlsx', '.xls'))]
            
            if excel_files:
                # Filtrar arquivos duplicados
                arquivos_nao_duplicados = []
                for caminho in excel_files:
                    if caminho not in self.arquivos_excel:
                        arquivos_nao_duplicados.append(caminho)
                    else:
                        QMessageBox.warning(self, "Arquivo Duplicado", 
                                          f"O arquivo {os.path.basename(caminho)} já está na lista e não será adicionado novamente.")
                
                # Adicionar apenas arquivos não duplicados
                if arquivos_nao_duplicados:
                    self.arquivos_excel.extend(arquivos_nao_duplicados)
                    self.atualizar_lista_arquivos()
                
                event.acceptProposedAction()
                return
        event.ignore()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.oldPos = event.globalPos()

    def mouseMoveEvent(self, event):
        if self.oldPos:
            delta = event.globalPos() - self.oldPos
            self.move(self.x() + delta.x(), self.y() + delta.y())
            self.oldPos = event.globalPos()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.oldPos = None

    def obter_pasta_destino(self):
        try:
            pasta_documentos = os.path.join(os.path.expanduser("~"), "Documents")

            if not os.path.exists(pasta_documentos):
                pasta_documentos = os.path.join(os.path.expanduser("~"), "Documentos")

            pasta_destino = os.path.join(pasta_documentos, "Importacoes prontas")

            if not os.path.exists(pasta_destino):
                os.makedirs(pasta_destino)
                print(f"Pasta criada: {pasta_destino}")

            return pasta_destino

        except Exception as e:
            print(f"Erro ao acessar pasta Documentos: {e}")
            pasta_destino = os.path.join(os.getcwd(), "Importacoes prontas")
            if not os.path.exists(pasta_destino):
                os.makedirs(pasta_destino)
            return pasta_destino

    def escolher_arquivos(self):
    # Obter o caminho da pasta de Downloads
        downloads_path = QStandardPaths.writableLocation(QStandardPaths.DownloadLocation)
        
        caminhos, _ = QFileDialog.getOpenFileNames(
            self, 
            "Selecione as planilhas", 
            downloads_path,  # Define o diretório inicial como Downloads
            "Excel (*.xlsx *.xls)"
        )
        
        if caminhos:
            # Filtrar arquivos duplicados
            arquivos_nao_duplicados = []
            for caminho in caminhos:
                if caminho not in self.arquivos_excel:
                    arquivos_nao_duplicados.append(caminho)
                else:
                    QMessageBox.warning(self, "Arquivo Duplicado", 
                                    f"O arquivo {os.path.basename(caminho)} já está na lista.")
            
            # Adicionar apenas arquivos não duplicados
            if arquivos_nao_duplicados:
                self.arquivos_excel.extend(arquivos_nao_duplicados)
                self.atualizar_lista_arquivos()
            else:
                QMessageBox.warning(self, "Arquivo Duplicado", 
                                    "Todos os arquivos selecionados já estão na lista.")

    def verificar_duplicatas_configuracoes(self):
        """Verifica se existem códigos ou documentos duplicados na tabela"""
        codigos = {}
        documentos = {}
        duplicatas_encontradas = False
        mensagem_duplicatas = ""
        
        for i in range(self.tabela_config.rowCount()):
            codigo_lote = self.tabela_config.item(i, 1)
            documento = self.tabela_config.item(i, 2)
            nome_arquivo = self.tabela_config.item(i, 0).text()
            
            if codigo_lote and codigo_lote.text().strip():
                codigo = codigo_lote.text().strip()
                if codigo in codigos:
                    codigos[codigo].append(nome_arquivo)
                    duplicatas_encontradas = True
                else:
                    codigos[codigo] = [nome_arquivo]
            
            if documento and documento.text().strip():
                doc = documento.text().strip()
                if doc in documentos:
                    documentos[doc].append(nome_arquivo)
                    duplicatas_encontradas = True
                else:
                    documentos[doc] = [nome_arquivo]
        
        # Construir mensagem de duplicatas
        if duplicatas_encontradas:
            mensagem_duplicatas = "Foram encontradas as seguintes duplicatas:\n\n"
            
            for codigo, arquivos in codigos.items():
                if len(arquivos) > 1:
                    mensagem_duplicatas += f"• Código '{codigo}' usado em: {', '.join(arquivos)}\n"
            
            for documento, arquivos in documentos.items():
                if len(arquivos) > 1:
                    mensagem_duplicatas += f"• Documento '{documento}' usado em: {', '.join(arquivos)}\n"
            
            mensagem_duplicatas += "\nDeseja continuar mesmo com duplicatas?"
        
        return duplicatas_encontradas, mensagem_duplicatas

    def atualizar_lista_arquivos(self):
        if self.arquivos_excel:
            nomes_arquivos = [os.path.basename(caminho) for caminho in self.arquivos_excel]
            self.label_arquivos.setText(f"{len(nomes_arquivos)} arquivo(s) selecionado(s):\n" + ", ".join(nomes_arquivos[:3]) + ("..." if len(nomes_arquivos) > 3 else ""))
            
            # Atualizar a tabela
            self.tabela_config.setRowCount(len(self.arquivos_excel))
            for i, caminho in enumerate(self.arquivos_excel):
                nome_arquivo = os.path.basename(caminho)
                
                # Nome do arquivo (não editável)
                item_arquivo = QTableWidgetItem(nome_arquivo)
                item_arquivo.setFlags(item_arquivo.flags() & ~Qt.ItemIsEditable)
                item_arquivo.setData(Qt.UserRole, caminho)  # Guardar caminho completo
                self.tabela_config.setItem(i, 0, item_arquivo)
                
                # Código do lote (editável)
                codigo_item = QTableWidgetItem("")
                self.tabela_config.setItem(i, 1, codigo_item)
                
                # Documento contábil (editável)
                doc_item = QTableWidgetItem("")
                self.tabela_config.setItem(i, 2, doc_item)
                
            
            # Habilitar/desabilitar botões conforme necessário
            self.atualizar_botoes_habilitados()
        else:
            self.label_arquivos.setText("Nenhum arquivo selecionado")
            self.tabela_config.setRowCount(0)
            self.atualizar_botoes_habilitados()

    def atualizar_botoes_habilitados(self):
        """Atualiza o estado dos botões baseado na seleção atual"""
        tem_arquivos = len(self.arquivos_excel) > 0
        tem_selecao = len(self.tabela_config.selectedItems()) > 0
        
        self.btn_limpar_tudo.setEnabled(tem_arquivos)
        self.btn_remouter_selecionados.setEnabled(tem_selecao)
        self.btn_substituir_arquivo.setEnabled(tem_selecao)
        self.btn_gerar.setEnabled(tem_arquivos)

    def substituir_arquivo_selecionado(self):
        """Substitui o arquivo da linha selecionada por um novo"""
        linhas_selecionadas = sorted(set(index.row() for index in self.tabela_config.selectedIndexes()))
        
        if not linhas_selecionadas:
            QMessageBox.warning(self, "Aviso", "Nenhuma linha selecionada para substituir.")
            return
        
        caminho, _ = QFileDialog.getOpenFileName(
            self, 
            "Selecione uma nova planilha", 
            "", 
            "Excel (*.xlsx *.xls)"
        )
        
        if caminho:
            for row in linhas_selecionadas:
                if 0 <= row < len(self.arquivos_excel):
                    # Atualizar o arquivo na lista
                    self.arquivos_excel[row] = caminho
                    # Atualizar a tabela
                    self.tabela_config.item(row, 0).setText(os.path.basename(caminho))
                    self.tabela_config.item(row, 0).setData(Qt.UserRole, caminho)

    def remover_linha(self, row):
        # Remover o arquivo da lista
        if 0 <= row < len(self.arquivos_excel):
            self.arquivos_excel.pop(row)
            self.atualizar_lista_arquivos()

    def remover_selecionados(self):
        # Obter linhas selecionadas (em ordem decrescente para remoção)
        linhas_selecionadas = sorted(set(index.row() for index in self.tabela_config.selectedIndexes()), reverse=True)
        
        if not linhas_selecionadas:
            QMessageBox.warning(self, "Aviso", "Nenhuma linha selecionada para remover.")
            return
        
        # Remover as linhas selecionadas
        for row in linhas_selecionadas:
            if 0 <= row < len(self.arquivos_excel):
                self.arquivos_excel.pop(row)
        
        self.atualizar_lista_arquivos()

    def limpar_tudo(self):
        resposta = QMessageBox.question(
            self, 
            "Confirmar", 
            "Tem certeza que deseja remover todos os arquivos da lista?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )
        
        if resposta == QMessageBox.Yes:
            self.arquivos_excel.clear()
            self.atualizar_lista_arquivos()

    def validar_configuracoes(self):
        if not self.arquivos_excel:
            return False, "Nenhum arquivo selecionado."
        
        for i in range(self.tabela_config.rowCount()):
            codigo_lote = self.tabela_config.item(i, 1)
            documento = self.tabela_config.item(i, 2)
            
            if not codigo_lote or not codigo_lote.text().strip():
                return False, f"Linha {i+1}: Código do Lote não preenchido."
            
            if not documento or not documento.text().strip():
                return False, f"Linha {i+1}: Documento Contábil não preenchido."
        
        return True, ""

    def gerar_em_massa(self):
        valido, mensagem = self.validar_configuracoes()
        if not valido:
            QMessageBox.critical(self, "Erro", mensagem)
            return

        # Verificar duplicatas antes de processar
        duplicatas_encontradas, mensagem_duplicatas = self.verificar_duplicatas_configuracoes()
        if duplicatas_encontradas:
            resposta = QMessageBox.question(
                self,
                "Duplicatas Encontradas",
                mensagem_duplicatas,
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )
            if resposta == QMessageBox.No:
                return

        try:
            self.arquivos_gerados = []
            total_arquivos = self.tabela_config.rowCount()
            sucessos = 0
            falhas = 0
            
            # Criar diálogo de progresso correto
            progress_dialog = QProgressDialog("Processando arquivos...", "Cancelar", 0, total_arquivos, self)
            progress_dialog.setWindowTitle("Processando")
            progress_dialog.setWindowModality(Qt.WindowModal)
            progress_dialog.setAutoClose(True)
            progress_dialog.show()
            
            self.processo_cancelado = False
            
            for i in range(total_arquivos):
                if self.processo_cancelado:
                    break
                    
                progress_dialog.setValue(i)
                progress_dialog.setLabelText(f"Processando {i+1} de {total_arquivos} arquivos...\n{os.path.basename(self.arquivos_excel[i])}")
                QApplication.processEvents()
                
                caminho_arquivo = self.arquivos_excel[i]
                codigo_lote = self.tabela_config.item(i, 1).text().strip()
                documento_contabil = self.tabela_config.item(i, 2).text().strip()
                
                try:
                    # Verificar se arquivo já existe
                    nome_arquivo_saida = f"{documento_contabil}.bmq"
                    caminho_completo_saida = os.path.join(self.pasta_destino, nome_arquivo_saida)
                    
                    if os.path.exists(caminho_completo_saida):
                        resposta = QMessageBox.question(
                            self,
                            "Arquivo Existente",
                            f"O arquivo '{nome_arquivo_saida}' já existe na pasta de destino.\n\n"
                            "O que deseja fazer?",
                            "Renomear",
                            "Substituir",
                            "Cancelar Processamento",
                            0,  # Default (Renomear)
                            2   # Escape (Cancelar Processamento)
                        )
                        
                        if resposta == 2:  # Cancelar Processamento
                            self.processo_cancelado = True
                            break
                        elif resposta == 1:  # Substituir
                            # Continuar com o processamento normal (substituirá o arquivo)
                            pass
                        else:  # Renomear (resposta == 0)
                            # Encontrar um nome único
                            contador = 1
                            while True:
                                novo_nome = f"{documento_contabil}_{contador}.bmq"
                                novo_caminho = os.path.join(self.pasta_destino, novo_nome)
                                if not os.path.exists(novo_caminho):
                                    documento_contabil = f"{documento_contabil}_{contador}"
                                    break
                                contador += 1
                    
                    t = TransformadorPlanilha(
                        caminho_arquivo,
                        codigo_lote,
                        documento_contabil,
                        pasta_destino=self.pasta_destino
                    )
                    saida = t.gerar_arquivo()
                    self.arquivos_gerados.append(saida)
                    sucessos += 1
                except Exception as e:
                    falhas += 1
                    # Não mostrar mensagem individual para cada falha para não interromper o processo
                
                # Verificar se o usuário cancelou
                if progress_dialog.wasCanceled():
                    self.processo_cancelado = True
                    break
            
            progress_dialog.close()
            
            # Habilitar botão de abrir pasta se pelo menos um arquivo foi gerado
            self.btn_abrir_pasta.setEnabled(sucessos > 0)
            
            # Mostrar resumo
            if self.processo_cancelado:
                QMessageBox.information(self, "Processamento Cancelado", 
                                      f"Processamento cancelado pelo usuário.\n\n"
                                      f"✓ Arquivos processados: {sucessos}\n"
                                      f"✗ Falhas: {falhas}\n\n"
                                      f"Arquivos salvos em: {self.pasta_destino}")
            elif falhas > 0:
                QMessageBox.warning(self, "Processamento Concluído com Erros", 
                                  f"Processamento concluído:\n\n"
                                  f"✓ Sucessos: {sucessos}\n"
                                  f"✗ Falhas: {falhas}\n\n"
                                  f"Arquivos salvos em: {self.pasta_destino}")
            else:
                QMessageBox.information(self, "Processamento Concluído", 
                                      f"Processamento concluído com sucesso!\n\n"
                                      f"✓ Arquivos processados: {sucessos}\n\n"
                                      f"Arquivos salvos em: {self.pasta_destino}")
            
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Ocorreu um problema durante o processamento:\n{e}")

    def abrir_pasta(self):
        if self.pasta_destino and os.path.exists(self.pasta_destino):
            try:
                if platform.system() == "Windows":
                    os.startfile(self.pasta_destino)
                elif platform.system() == "Darwin":
                    subprocess.Popen(["open", self.pasta_destino])
                else:
                    subprocess.Popen(["xdg-open", self.pasta_destino])
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Não foi possível abrir a pasta:\n{e}")
        else:
            QMessageBox.warning(self, "Aviso", "Nenhum arquivo foi gerado ainda ou a pasta não existe.")
            
    def voltar_para_individual(self):
        """Volta para a interface de modo individual"""
        if self.parent:
            self.parent.show()
            self.close()
        else:
            # Se não hparent, criar uma nova instância
            from main import App as IndividualApp
            self.individual_app = IndividualApp()
            self.hide()
            self.individual_app.show()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    
    # Aplicar estilo escuro para as caixas de diálogo
    dark_palette = QPalette()
    dark_palette.setColor(QPalette.Window, QColor(53, 53, 53))
    dark_palette.setColor(QPalette.WindowText, Qt.white)
    dark_palette.setColor(QPalette.Base, QColor(35, 35, 35))
    dark_palette.setColor(QPalette.AlternateBase, QColor(53, 53, 53))
    dark_palette.setColor(QPalette.ToolTipBase, QColor(25, 25, 25))
    dark_palette.setColor(QPalette.ToolTipText, Qt.white)
    dark_palette.setColor(QPalette.Text, Qt.white)
    dark_palette.setColor(QPalette.Button, QColor(53, 53, 53))
    dark_palette.setColor(QPalette.ButtonText, Qt.white)
    dark_palette.setColor(QPalette.BrightText, Qt.red)
    dark_palette.setColor(QPalette.Link, QColor(42, 130, 218))
    dark_palette.setColor(QPalette.Highlight, QColor(42, 130, 218))
    dark_palette.setColor(QPalette.HighlightedText, QColor(35, 35, 35))
    app.setPalette(dark_palette)
    
    window = App()
    window.show()
    sys.exit(app.exec_())