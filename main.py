import sys
import os
import platform
import subprocess
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QLabel, QPushButton, QLineEdit, QFileDialog, 
                             QMessageBox, QFrame, QHBoxLayout)
from PyQt5.QtCore import Qt, QSize, QStandardPaths
from PyQt5.QtGui import QFont, QPalette, QColor, QIcon, QDragEnterEvent, QDropEvent

# Importe sua classe TransformadorPlanilha (mantida da versão original)
from transformador import TransformadorPlanilha


class App(QMainWindow):
    def __init__(self, parent=None):
        super().__init__()
        self.parent = parent  # Referência ao alternador

        self.arquivo_excel = None
        self.arquivo_gerado = None
        self.pasta_destino = self.obter_pasta_destino()

        self.setup_ui()

    def setup_ui(self):
        self.setWindowTitle("Gerador .BMQ por Planilha")
        self.setFixedSize(540, 580)  # Aumentei a altura para caber o novo botão
        
        # Remover a barra de título padrão
        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setWindowIcon(QIcon("./icons/icon.png"))  # Adicione o caminho para o ícone do aplicativo

        # Configurar paleta de cores para tema escuro (igual ao customtkinter)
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
        
        title_label = QLabel("Gerador .BMQ por Planilha")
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
        close_btn.setToolTip("Fechar")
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
        frame.setFixedHeight(510)  # Aumentei a altura para caber o novo botão
        frame_layout = QVBoxLayout(frame)
        frame_layout.setContentsMargins(20, 20, 20, 20)
        frame_layout.setSpacing(0)

        # Botão para alternar para modo massa
        self.btn_modo_massa = QPushButton("📚 Modo em Massa")
        self.btn_modo_massa.setFixedHeight(35)
        self.btn_modo_massa.setFont(QFont("Segoe UI", 11))
        self.btn_modo_massa.setStyleSheet("""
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
        self.btn_modo_massa.clicked.connect(self.alternar_para_massa)
        frame_layout.addWidget(self.btn_modo_massa)
        frame_layout.addSpacing(10)

        # Título
        titulo = QLabel("📊 Gerador .BMQ")
        titulo.setFont(QFont("Segoe UI", 18, QFont.Bold))
        titulo.setStyleSheet("color: #DEDEDE;")
        titulo.setAlignment(Qt.AlignCenter)
        frame_layout.addWidget(titulo)
        frame_layout.addSpacing(25)

        # Botão para selecionar arquivo
        self.btn_arquivo = QPushButton("Selecionar Planilha Excel")
        self.btn_arquivo.setFixedHeight(40)
        self.btn_arquivo.setFont(QFont("Segoe UI", 11))
        self.btn_arquivo.setStyleSheet("""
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
        self.btn_arquivo.clicked.connect(self.escolher_arquivo)
        frame_layout.addWidget(self.btn_arquivo)
        frame_layout.addSpacing(0)

        # Label para mostrar arquivo selecionado
        self.label_arquivo = QLabel("Nenhum arquivo selecionado")
        self.label_arquivo.setFont(QFont("Segoe UI", 7))

        self.label_arquivo.setAlignment(Qt.AlignCenter)
        self.label_arquivo.setWordWrap(True)
        self.label_arquivo.setFixedWidth(400)
        self.label_arquivo.setMinimumHeight(60)
        
        # Habilitar drag and drop para o label
        self.label_arquivo.setAcceptDrops(True)
        self.label_arquivo.dragEnterEvent = self.dragEnterEvent
        self.label_arquivo.dropEvent = self.dropEvent
        
        frame_layout.addWidget(self.label_arquivo, alignment=Qt.AlignCenter)
        frame_layout.addSpacing(5)

        # Campo para código do lote
        self.entry_lote = QLineEdit()
        self.entry_lote.setPlaceholderText("Código do Lote")
        self.entry_lote.setFixedHeight(45)
        self.entry_lote.setFont(QFont("Segoe UI", 10))
        self.entry_lote.setStyleSheet("""
            QLineEdit {
                padding: 5px;
                border: 1px solid #4E4E4E;
                border-radius: 5px;
                background-color: #343434;
                color: #DEDEDE;
                selection-background-color: #1E88E5;
            }
            QLineEdit:placeholder {
                color: #7D7D7D;
            }
        """)
        frame_layout.addWidget(self.entry_lote)
        frame_layout.addSpacing(12)

        # Campo para documento contábil
        self.entry_doc = QLineEdit()
        self.entry_doc.setPlaceholderText("Documento Contábil")
        self.entry_doc.setFixedHeight(45)
        self.entry_doc.setFont(QFont("Segoe UI", 10))
        self.entry_doc.setStyleSheet("""
            QLineEdit {
                padding: 5px;
                border: 1px solid #4E4E4E;
                border-radius: 5px;
                background-color: #343434;
                color: #DEDEDE;
                selection-background-color: #1E88E5;
            }
            QLineEdit:placeholder {
                color: #7D7D7D;
            }
        """)
        frame_layout.addWidget(self.entry_doc)
        frame_layout.addSpacing(25)

        # Botão para gerar arquivo
        self.btn_gerar = QPushButton("🚀 Gerar .BMQ")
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
        """)
        self.btn_gerar.clicked.connect(self.gerar)
        frame_layout.addWidget(self.btn_gerar)
        frame_layout.addSpacing(20)

        # Botão para abrir pasta
        self.btn_abrir_pasta = QPushButton("📂 Abrir Pasta do Arquivo Gerado")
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
        rodape = QLabel("© 2025 - Gerador BMQ")
        rodape.setFont(QFont("Segoe UI", 6))
        rodape.setStyleSheet("color: #7D7D7D; padding: 5px;")
        rodape.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(rodape)
        
        # Habilitar drag and drop para a janela principal também
        self.setAcceptDrops(True)
        
        # Variáveis para arrastar a janela
        self.oldPos = None

    def dragEnterEvent(self, event: QDragEnterEvent):
        # Verificar se o arquivo arrastado é um arquivo Excel
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and urls[0].isLocalFile():
                file_path = urls[0].toLocalFile()
                if file_path.lower().endswith(('.xlsx', '.xls')):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event: QDropEvent):
        # Processar o arquivo solto
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and urls[0].isLocalFile():
                file_path = urls[0].toLocalFile()
                if file_path.lower().endswith(('.xlsx', '.xls')):
                    self.arquivo_excel = file_path
                    nome_arquivo = os.path.basename(file_path)
                    self.label_arquivo.setText(f"Arquivo selecionado: {nome_arquivo}")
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

    def escolher_arquivo(self):
        # Obter o caminho da pasta de Downloads
        downloads_path = QStandardPaths.writableLocation(QStandardPaths.DownloadLocation)
        
        caminho, _ = QFileDialog.getOpenFileName(
            self, 
            "Selecione a planilha", 
            downloads_path,  # Define o diretório inicial como Downloads
            "Excel (*.xlsx *.xls)"
        )
        
        if caminho:
            self.arquivo_excel = caminho
            nome_arquivo = os.path.basename(caminho)
            self.label_arquivo.setText(f"Arquivo selecionado: {nome_arquivo}")

    def gerar(self):
        if not self.arquivo_excel:
            QMessageBox.critical(self, "Erro", "Selecione a planilha.")
            return

        codigo_lote = self.entry_lote.text().strip()
        documento_contabil = self.entry_doc.text().strip()

        if not codigo_lote or not documento_contabil:
            QMessageBox.critical(self, "Erro", "Preencha Código do Lote e Documento Contábil.")
            return

        try:
            t = TransformadorPlanilha(
                self.arquivo_excel,
                codigo_lote,
                documento_contabil,
                pasta_destino=self.pasta_destino
            )
            saida = t.gerar_arquivo()
            self.arquivo_gerado = saida

            self.btn_abrir_pasta.setEnabled(True)

            QMessageBox.information(self, "Sucesso", f"Arquivo gerado e salvo em:\n{saida}")
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Ocorreu um problema:\n{e}")

    def abrir_pasta(self):
        if self.arquivo_gerado and os.path.exists(self.arquivo_gerado):
            caminho_pasta = os.path.dirname(self.arquivo_gerado)

            try:
                if platform.system() == "Windows":
                    os.startfile(caminho_pasta)
                elif platform.system() == "Darwin":
                    subprocess.Popen(["open", caminho_pasta])
                else:
                    subprocess.Popen(["xdg-open", caminho_pasta])
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Não foi possível abrir a pasta:\n{e}")
        else:
            QMessageBox.warning(self, "Aviso", "Nenhum arquivo foi gerado ainda ou o arquivo não existe.")
            
    def alternar_para_massa(self):
        """Alterna para a interface de modo em massa"""
        if self.parent:
            self.parent.alternar_para_massa()
        else:
            # Se não hparent, criar uma nova instância
            from app import App as MassaApp
            self.massa_app = MassaApp(self)
            self.hide()
            self.massa_app.show()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")  # Usar estilo Fusion para melhor aparência no tema escuro
    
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