import sys
import sqlite3
import os
import shutil
from datetime import datetime
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem,
    QMessageBox, QFormLayout, QHeaderView, QDialog, QFileDialog,
    QComboBox, QTabWidget, QGroupBox, QScrollArea,
    QToolBar, QStatusBar, QMenu, QScrollBar, QDateEdit, QMenuBar, QCheckBox, QInputDialog, QTextEdit, QRadioButton, QSizePolicy,
    QButtonGroup, QSplitter
)
from PyQt6.QtCore import Qt, QDate
from PyQt6.QtGui import QPixmap, QAction, QDropEvent, QDragEnterEvent
import pandas as pd
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from dateutil.parser import parse
import zipfile
import calendar
import subprocess

# Conectar ou criar o banco de dados
conn = sqlite3.connect('rh_database.db')
cursor = conn.cursor()

# Criar tabela de funcionários se não existir
cursor.execute('''
CREATE TABLE IF NOT EXISTS funcionarios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    foto TEXT,
    empresa TEXT,
    nome TEXT,
    data_admissao TEXT,
    data_demissao TEXT,
    cargo TEXT,
    setor TEXT,
    funcao TEXT,
    subsetor TEXT,
    status TEXT,
    area TEXT,
    horario TEXT,
    salario TEXT,
    vale_transporte TEXT,
    data_base_ferias TEXT,
    ferias_pendentes TEXT,
    esticar_foto INTEGER DEFAULT 0,
    telefone_contato TEXT,
    telefone_emergencia TEXT,
    rua TEXT,
    numero TEXT,
    bairro TEXT,
    cidade TEXT,
    estado TEXT,
    cep TEXT,
    email TEXT,
    data_nascimento TEXT,
    dependentes TEXT,
    local_nascimento TEXT,
    pais TEXT,
    estado_civil TEXT,
    nome_mae TEXT,
    nome_pai TEXT,
    rg TEXT,
    data_emissao_rg TEXT,
    orgao_emissao_rg TEXT,
    cpf TEXT,
    titulo_eleitor TEXT,
    zona_eleitor TEXT,
    secao_eleitor TEXT,
    num_carteira_trabalho TEXT,
    serie_carteira_trabalho TEXT,
    data_expedicao_ctps TEXT,
    uf_ctps TEXT,
    cor TEXT,
    sexo TEXT,
    grau_instrucao TEXT,
    num_cargo TEXT,
    banco_numero TEXT,
    agencia TEXT,
    conta_corrente TEXT,
    reservista TEXT,
    pis_nis TEXT,
    rg_arquivo TEXT,
    cpf_arquivo TEXT,
    titulo_eleitor_arquivo TEXT,
    reservista_arquivo TEXT,
    pis_nis_arquivo TEXT,
    possui_deficiencia INTEGER DEFAULT 0,
    pix TEXT,
    observacoes TEXT,
    num_cnh TEXT,
    cnh_arquivo TEXT,
    outro_documento_nome TEXT,
    outro_documento_arquivo TEXT
)
''')

# Verificar e adicionar colunas novas se não existirem
cursor.execute("PRAGMA table_info(funcionarios)")
cols = [c[1] for c in cursor.fetchall()]
new_columns = [
    ('telefone_contato', 'TEXT'),
    ('telefone_emergencia', 'TEXT'),
    ('rua', 'TEXT'),
    ('numero', 'TEXT'),
    ('bairro', 'TEXT'),
    ('cidade', 'TEXT'),
    ('estado', 'TEXT'),
    ('cep', 'TEXT'),
    ('email', 'TEXT'),
    ('data_nascimento', 'TEXT'),
    ('dependentes', 'TEXT'),
    ('local_nascimento', 'TEXT'),
    ('pais', 'TEXT'),
    ('estado_civil', 'TEXT'),
    ('nome_mae', 'TEXT'),
    ('nome_pai', 'TEXT'),
    ('rg', 'TEXT'),
    ('data_emissao_rg', 'TEXT'),
    ('orgao_emissao_rg', 'TEXT'),
    ('cpf', 'TEXT'),
    ('titulo_eleitor', 'TEXT'),
    ('zona_eleitor', 'TEXT'),
    ('secao_eleitor', 'TEXT'),
    ('num_carteira_trabalho', 'TEXT'),
    ('serie_carteira_trabalho', 'TEXT'),
    ('data_expedicao_ctps', 'TEXT'),
    ('uf_ctps', 'TEXT'),
    ('cor', 'TEXT'),
    ('sexo', 'TEXT'),
    ('grau_instrucao', 'TEXT'),
    ('num_cargo', 'TEXT'),
    ('banco_numero', 'TEXT'),
    ('agencia', 'TEXT'),
    ('conta_corrente', 'TEXT'),
    ('reservista', 'TEXT'),
    ('pis_nis', 'TEXT'),
    ('rg_arquivo', 'TEXT'),
    ('cpf_arquivo', 'TEXT'),
    ('titulo_eleitor_arquivo', 'TEXT'),
    ('reservista_arquivo', 'TEXT'),
    ('pis_nis_arquivo', 'TEXT'),
    ('possui_deficiencia', 'INTEGER DEFAULT 0'),
    ('pix', 'TEXT'),
    ('observacoes', 'TEXT'),
    ('num_cnh', 'TEXT'),
    ('cnh_arquivo', 'TEXT'),
    ('outro_documento_nome', 'TEXT'),
    ('outro_documento_arquivo', 'TEXT')
]
for col_name, col_type in new_columns:
    if col_name not in cols:
        cursor.execute(f"ALTER TABLE funcionarios ADD COLUMN {col_name} {col_type}")

# Remover coluna endereco_completo se existir
if 'endereco_completo' in cols:
    # Para remover, precisamos recriar a tabela sem a coluna
    cursor.execute("ALTER TABLE funcionarios RENAME TO funcionarios_old")
    cursor.execute('''
    CREATE TABLE funcionarios (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        foto TEXT,
        empresa TEXT,
        nome TEXT,
        data_admissao TEXT,
        data_demissao TEXT,
        cargo TEXT,
        setor TEXT,
        funcao TEXT,
        subsetor TEXT,
        status TEXT,
        area TEXT,
        horario TEXT,
        salario TEXT,
        vale_transporte TEXT,
        data_base_ferias TEXT,
        ferias_pendentes TEXT,
        esticar_foto INTEGER DEFAULT 0,
        telefone_contato TEXT,
        telefone_emergencia TEXT,
        rua TEXT,
        numero TEXT,
        bairro TEXT,
        cidade TEXT,
        estado TEXT,
        cep TEXT,
        email TEXT,
        data_nascimento TEXT,
        dependentes TEXT,
        local_nascimento TEXT,
        pais TEXT,
        estado_civil TEXT,
        nome_mae TEXT,
        nome_pai TEXT,
        rg TEXT,
        data_emissao_rg TEXT,
        orgao_emissao_rg TEXT,
        cpf TEXT,
        titulo_eleitor TEXT,
        zona_eleitor TEXT,
        secao_eleitor TEXT,
        num_carteira_trabalho TEXT,
        serie_carteira_trabalho TEXT,
        data_expedicao_ctps TEXT,
        uf_ctps TEXT,
        cor TEXT,
        sexo TEXT,
        grau_instrucao TEXT,
        num_cargo TEXT,
        banco_numero TEXT,
        agencia TEXT,
        conta_corrente TEXT,
        reservista TEXT,
        pis_nis TEXT,
        rg_arquivo TEXT,
        cpf_arquivo TEXT,
        titulo_eleitor_arquivo TEXT,
        reservista_arquivo TEXT,
        pis_nis_arquivo TEXT,
        possui_deficiencia INTEGER DEFAULT 0,
        pix TEXT,
        observacoes TEXT,
        num_cnh TEXT,
        cnh_arquivo TEXT,
        outro_documento_nome TEXT,
        outro_documento_arquivo TEXT
    )
    ''')
    cursor.execute('''
    INSERT INTO funcionarios SELECT id, foto, empresa, nome, data_admissao, data_demissao, cargo, setor, funcao, subsetor, status, area, horario, salario, vale_transporte, data_base_ferias, ferias_pendentes, esticar_foto, telefone_contato, telefone_emergencia, NULL, NULL, NULL, NULL, NULL, NULL, email, data_nascimento, dependentes, local_nascimento, pais, estado_civil, nome_mae, nome_pai, rg, data_emissao_rg, orgao_emissao_rg, cpf, titulo_eleitor, zona_eleitor, secao_eleitor, num_carteira_trabalho, serie_carteira_trabalho, data_expedicao_ctps, uf_ctps, cor, sexo, grau_instrucao, num_cargo, banco_numero, agencia, conta_corrente, NULL, NULL, NULL, NULL, NULL, NULL, NULL, 0, NULL, NULL, NULL, NULL, NULL, NULL FROM funcionarios_old
    ''')
    cursor.execute("DROP TABLE funcionarios_old")
    conn.commit()

# Criar tabela de PJs se não existir
cursor.execute('''
CREATE TABLE IF NOT EXISTS pjs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    foto TEXT,
    codigo_metrics TEXT,
    nome_responsavel TEXT,
    nome_empresa TEXT,
    ano_abertura TEXT,
    cnpj TEXT,
    ie TEXT,
    simples_nacional TEXT,
    departamento TEXT,
    banco_numero TEXT,
    agencia TEXT,
    conta_corrente TEXT,
    rua TEXT,
    numero TEXT,
    bairro TEXT,
    cidade TEXT,
    estado TEXT,
    cep TEXT,
    telefone_contato TEXT,
    telefone_emergencia TEXT,
    email TEXT,
    data_nascimento TEXT,
    dependentes TEXT,
    local_nascimento TEXT,
    pais TEXT,
    estado_civil TEXT,
    nome_mae TEXT,
    nome_pai TEXT,
    rg TEXT,
    data_emissao_rg TEXT,
    orgao_emissao_rg TEXT,
    cpf TEXT,
    titulo_eleitor TEXT,
    zona_eleitor TEXT,
    secao_eleitor TEXT,
    cor TEXT,
    sexo TEXT,
    grau_instrucao TEXT,
    reservista TEXT,
    pis_nis TEXT,
    rg_arquivo TEXT,
    cpf_arquivo TEXT,
    cnpj_arquivo TEXT,
    ie_arquivo TEXT,
    titulo_eleitor_arquivo TEXT,
    reservista_arquivo TEXT,
    pis_nis_arquivo TEXT,
    possui_deficiencia INTEGER DEFAULT 0,
    pix TEXT,
    observacoes TEXT,
    num_cnh TEXT,
    cnh_arquivo TEXT,
    outro_documento_nome TEXT,
    outro_documento_arquivo TEXT
)
''')

# Verificar e adicionar colunas novas se não existirem para pjs
cursor.execute("PRAGMA table_info(pjs)")
cols = [c[1] for c in cursor.fetchall()]
new_columns = [
    ('telefone_contato', 'TEXT'),
    ('telefone_emergencia', 'TEXT'),
    ('rua', 'TEXT'),
    ('numero', 'TEXT'),
    ('bairro', 'TEXT'),
    ('cidade', 'TEXT'),
    ('estado', 'TEXT'),
    ('cep', 'TEXT'),
    ('email', 'TEXT'),
    ('data_nascimento', 'TEXT'),
    ('dependentes', 'TEXT'),
    ('local_nascimento', 'TEXT'),
    ('pais', 'TEXT'),
    ('estado_civil', 'TEXT'),
    ('nome_mae', 'TEXT'),
    ('nome_pai', 'TEXT'),
    ('rg', 'TEXT'),
    ('data_emissao_rg', 'TEXT'),
    ('orgao_emissao_rg', 'TEXT'),
    ('cpf', 'TEXT'),
    ('titulo_eleitor', 'TEXT'),
    ('zona_eleitor', 'TEXT'),
    ('secao_eleitor', 'TEXT'),
    ('num_carteira_trabalho', 'TEXT'),
    ('serie_carteira_trabalho', 'TEXT'),
    ('data_expedicao_ctps', 'TEXT'),
    ('uf_ctps', 'TEXT'),
    ('cor', 'TEXT'),
    ('sexo', 'TEXT'),
    ('grau_instrucao', 'TEXT'),
    ('reservista', 'TEXT'),
    ('pis_nis', 'TEXT'),
    ('rg_arquivo', 'TEXT'),
    ('cpf_arquivo', 'TEXT'),
    ('cnpj_arquivo', 'TEXT'),
    ('ie_arquivo', 'TEXT'),
    ('titulo_eleitor_arquivo', 'TEXT'),
    ('reservista_arquivo', 'TEXT'),
    ('pis_nis_arquivo', 'TEXT'),
    ('possui_deficiencia', 'INTEGER DEFAULT 0'),
    ('pix', 'TEXT'),
    ('observacoes', 'TEXT'),
    ('num_cnh', 'TEXT'),
    ('cnh_arquivo', 'TEXT'),
    ('outro_documento_nome', 'TEXT'),
    ('outro_documento_arquivo', 'TEXT')
]
for col_name, col_type in new_columns:
    if col_name not in cols:
        cursor.execute(f"ALTER TABLE pjs ADD COLUMN {col_name} {col_type}")

conn.commit()

# Criar tabela de usuários para login
cursor.execute('''
CREATE TABLE IF NOT EXISTS usuarios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT,
    role TEXT,
    foto TEXT
)
''')
conn.commit()

# Adicionar usuário padrão apenas se não houver nenhum usuário
cursor.execute("SELECT COUNT(*) FROM usuarios")
if cursor.fetchone()[0] == 0:
    cursor.execute("INSERT INTO usuarios (username, password, role) VALUES ('admin', 'admin', 'admin')")
    conn.commit()

# Criar pasta para fotos se não existir
os.makedirs('fotos_funcionarios', exist_ok=True)
os.makedirs('fotos_usuarios', exist_ok=True)
os.makedirs('fotos_pjs', exist_ok=True)
os.makedirs('documentos', exist_ok=True)


def clean_currency(s):
    if pd.isna(s) or not s:
        return ''
    s = str(s).strip().replace('R$', '').strip()
    if ',' in s:
        s = s.replace('.', '')
    s = s.replace(',', '.')
    try:
        return str(float(s))
    except ValueError:
        return ''


def format_currency(value):
    try:
        num = float(value)
        formatted = f"{num:,.2f}"
        formatted = formatted.replace(',', 'X').replace('.', ',').replace('X', '.')
        return f"R${formatted}"
    except:
        return ''


def format_number(value):
    try:
        num = float(value)
        formatted = f"{num:,.2f}"
        formatted = formatted.replace(',', 'X').replace('.', ',').replace('X', '.')
        return formatted
    except:
        return ''


def format_date(value):
    if pd.isna(value):
        return None
    if isinstance(value, str):
        try:
            date = parse(value, dayfirst=True)
            return date.strftime('%Y-%m-%d')
        except:
            return None
    elif isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    elif isinstance(value, pd.Timestamp):
        return value.strftime('%Y-%m-%d')
    else:
        return None


class DropLabel(QLabel):
    def __init__(self, parent_dialog, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.parent_dialog = parent_dialog
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent):
        if event.mimeData().hasUrls():
            url = event.mimeData().urls()[0]
            file_path = url.toLocalFile()
            if file_path.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif')):
                self.parent_dialog.photo_path = file_path
                pixmap = QPixmap(file_path)
                if not pixmap.isNull():
                    pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                           Qt.TransformationMode.SmoothTransformation)
                    self.setPixmap(pixmap)
                    self.setText("")
                event.accept()
            else:
                event.ignore()
        else:
            event.ignore()

    def mousePressEvent(self, event):
        self.parent_dialog.select_photo(event)
        super().mousePressEvent(event)


class LoginDialog(QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Login - Sistema de RH")
        self.setFixedSize(400, 300)
        self.setStyleSheet("""
            QDialog {
                background-color: #2c3e50;
            }
            QLineEdit {
                padding: 27px;
                font-size: 14px;
                border: 2px solid #34495e;
                border-radius: 8px;
                background-color: #ecf0f1;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 15px;
                font-size: 12px;
                font-weight: bold;
                border-radius: 8px;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
        """)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(20)
        layout.setContentsMargins(40, 40, 40, 40)

        title = QLabel("SISTEMA DE RH")
        title.setStyleSheet("""
            QLabel {
                color: white;
                font-size: 24px;
                font-weight: bold;
                text-align: center;
                padding: 20px;
            }
        """)
        layout.addWidget(title)

        self.username = QLineEdit()
        self.username.setPlaceholderText("👤 Usuário")
        layout.addWidget(self.username)

        self.password = QLineEdit()
        self.password.setPlaceholderText("🔒 Senha")
        self.password.setEchoMode(QLineEdit.EchoMode.Password)
        layout.addWidget(self.password)

        btn_login = QPushButton("ENTRAR")
        btn_login.clicked.connect(self.authenticate)
        layout.addWidget(btn_login)

        layout.addStretch()

    def authenticate(self):
        username = self.username.text()
        password = self.password.text()

        cursor.execute("SELECT role FROM usuarios WHERE username=? AND password=?", (username, password))
        result = cursor.fetchone()

        if result:
            self.role = result[0]
            self.username_text = username
            if username == 'admin':
                QMessageBox.information(self, "Segurança", "Crie um novo usuário administrador.")
                new_dialog = UsuarioDialog(self)
                if new_dialog.exec():
                    cursor.execute("DELETE FROM usuarios WHERE username='admin'")
                    conn.commit()
                    QMessageBox.information(self, "Sucesso", "Usuário admin excluído. Faça login com o novo usuário.")
                    self.reject()
                    return
                else:
                    QMessageBox.warning(self, "Aviso", "Criação cancelada. Login não permitido.")
                    self.reject()
                    return
            self.accept()
        else:
            QMessageBox.warning(self, "Erro", "Credenciais inválidas!")


class PhotoDialog(QDialog):
    def __init__(self, photo_path, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Foto")
        self.setFixedSize(500, 500)
        self.setStyleSheet("""
            QDialog {
                background-color: #2c3e50;
            }
            QLabel {
                background-color: white;
                border-radius: 10px;
            }
        """)

        layout = QVBoxLayout(self)
        self.photo_label = QLabel()
        self.photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.photo_label.setStyleSheet("padding: 20px;")

        if photo_path and os.path.exists(photo_path):
            pixmap = QPixmap(photo_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(450, 450, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
            else:
                self.photo_label.setText("❌ Erro ao carregar imagem")
                self.photo_label.setStyleSheet("color: white; font-size: 16px;")
        else:
            self.photo_label.setText("📷 Foto não disponível")
            self.photo_label.setStyleSheet("color: white; font-size: 16px;")

        layout.addWidget(self.photo_label)


class FuncionarioDialog(QDialog):
    def __init__(self, parent=None, data=None):
        super().__init__(parent)
        self.data = data if data else [None] * 66  # Updated for new fields
        self.photo_path = None
        self.setWindowTitle("Editar Funcionário" if data else "Adicionar Funcionário")
        self.resize(800, 1200)
        self.setStyleSheet("""
            QDialog {
                background-color: #ecf0f1;
                font-family: Arial;
            }
            QLabel {
                font-weight: bold;
                color: #2c3e50;
                font-size: 12px;
            }
            QLineEdit, QComboBox, QDateEdit {
                padding: 8px;
                font-size: 12px;
                border: 2px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                margin-bottom: 5px;
            }
            QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QTextEdit:focus, QCheckBox:focus, QPushButton:focus {
                border-color: #3498db;
                outline: none;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 12px;
                font-size: 12px;
                font-weight: bold;
                border-radius: 6px;
                margin: 5px;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton#remove {
                background-color: #e74c3c;
            }
            QPushButton#remove:hover {
                background-color: #c0392b;
            }
        """)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        # Área de scroll
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        content = QWidget()
        main_layout = QVBoxLayout(content)

        # Grupo da Foto
        photo_group = QGroupBox("FOTO DO FUNCIONÁRIO")
        photo_group.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                color: #2c3e50;
                border: 2px solid #bdc3c7;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
            }
        """)
        photo_layout = QVBoxLayout(photo_group)

        photo_inner_layout = QHBoxLayout()

        # Label da foto
        self.photo_label = DropLabel(self)
        self.photo_label.setFixedSize(200, 200)
        self.photo_label.setStyleSheet("""
            QLabel {
                border: 3px dashed #95a5a6;
                border-radius: 10px;
                background-color: #f8f9fa;
            }
        """)
        self.photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")
        self.photo_label.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.photo_label.customContextMenuRequested.connect(self.show_photo_context)

        photo_inner_layout.addWidget(self.photo_label)

        # Botões da foto
        btn_layout = QVBoxLayout()
        btn_select = QPushButton("📁 Selecionar Foto")
        btn_select.clicked.connect(lambda: self.select_photo(None))
        btn_layout.addWidget(btn_select)

        btn_remove = QPushButton("🗑️ Remover Foto")
        btn_remove.setObjectName("remove")
        btn_remove.clicked.connect(self.remove_photo)
        btn_layout.addWidget(btn_remove)

        photo_inner_layout.addLayout(btn_layout)
        photo_layout.addLayout(photo_inner_layout)
        main_layout.addWidget(photo_group)

        # Carregar foto existente se estiver editando
        if self.data and self.data[1]:
            self.load_existing_photo(self.data[1])

        # Tab widget para dividir informações
        self.tab_widget = QTabWidget()
        self.tab_widget.setStyleSheet("""
            QTabWidget::pane {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
            }
            QTabBar::tab {
                background-color: #3498db;
                color: white;
                padding: 10px 20px;
                border-top-left-radius: 6px;
                border-top-right-radius: 6px;
            }
            QTabBar::tab:selected {
                background-color: #2980b9;
            }
        """)

        # Tab Informações Pessoais
        personal_tab = QWidget()
        personal_layout = QFormLayout(personal_tab)
        personal_layout.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        personal_layout.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        personal_layout.setFormAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)

        campos_pessoais = [
            ("Nome*", "text"), ("Data Nascimento", "text"), ("Dependentes (Nome,CPF separados por ;)", "text"),
            ("Local Nascimento", "text"), ("País", "text"),
            ("Estado Civil", "combo_estado_civil"), ("Nome Mãe", "text"),
            ("Nome Pai", "text"), ("RG", "text"),
            ("Data Emissão RG", "text"), ("Órgão Emissão RG", "text"),
            ("CPF", "text"), ("Título Eleitor", "text"),
            ("Zona Eleitor", "text"), ("Seção Eleitor", "text"),
            ("Cor", "text"), ("Sexo", "combo_sexo"),
            ("Grau Instrução", "text"), ("Reservista", "text"),
            ("PIS/NIS", "text"), ("Possui Deficiência", "check")
        ]

        self.widgets = {}

        for label, tipo in campos_pessoais:
            if tipo == "text":
                widget = QLineEdit()
                placeholder = f"Digite {label.lower()}..."
                if "Data" in label:
                    placeholder = "dd/mm/aaaa"
                widget.setPlaceholderText(placeholder)
            elif tipo == "combo_estado_civil":
                widget = QComboBox()
                widget.addItems(["", "Solteiro", "Casado", "Divorciado", "Viúvo"])
            elif tipo == "combo_sexo":
                widget = QComboBox()
                widget.addItems(["", "Masculino", "Feminino", "Outro"])
            elif tipo == "check":
                widget = QCheckBox()

            if self.data:
                field_map = {
                    'Nome': 3,
                    'Data Nascimento': 27,
                    'Dependentes (Nome,CPF separados por ;)': 28,
                    'Local Nascimento': 29,
                    'País': 30,
                    'Estado Civil': 31,
                    'Nome Mãe': 32,
                    'Nome Pai': 33,
                    'RG': 34,
                    'Data Emissão RG': 35,
                    'Órgão Emissão RG': 36,
                    'CPF': 37,
                    'Título Eleitor': 38,
                    'Zona Eleitor': 39,
                    'Seção Eleitor': 40,
                    'Cor': 45,
                    'Sexo': 46,
                    'Grau Instrução': 47,
                    'Reservista': 52,
                    'PIS/NIS': 53,
                    'Possui Deficiência': 59
                }
                field_name = label.replace('*', '').replace(' (Nome,CPF separados por ;)', '')
                idx = field_map.get(field_name)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    if tipo == "text":
                        value = str(self.data[idx])
                        if "Data" in label:
                            if value:
                                try:
                                    date = parse(value)
                                    value = date.strftime("%d/%m/%Y")
                                except:
                                    pass
                        widget.setText(value)
                    elif "combo" in tipo:
                        widget.setCurrentText(self.data[idx])
                    elif tipo == "check":
                        widget.setChecked(bool(self.data[idx]))

            self.widgets[field_name] = widget
            personal_layout.addRow(f"{label}:", widget)

        # Observações
        observacoes_label = QLabel("Observações:")
        self.widgets['Observações'] = QTextEdit()
        if self.data and self.data[61] is not None:
            self.widgets['Observações'].setText(self.data[61])
        personal_layout.addRow(observacoes_label, self.widgets['Observações'])

        self.tab_widget.addTab(personal_tab, "Informações Pessoais")

        # Tab Informações Profissionais
        prof_tab = QWidget()
        prof_layout = QFormLayout(prof_tab)

        campos_prof = [
            ("Empresa", "text"), ("Data Admissão", "text"),
            ("Data Demissão", "text"), ("Cargo", "text"),
            ("Número do CBO", "text"), ("Setor", "text"),
            ("Função", "combo_funcao"), ("Subsetor", "text"), ("Status", "text"), ("Área", "text"), ("Horário", "combo_horario"),
            ("Salário", "text"), ("Vale Transporte", "text"),
            ("Data Base Férias", "text"), ("Férias Pendentes", "text"),
            ("Esticar Foto na Tabela", "check")
        ]

        for label, tipo in campos_prof:
            if tipo == "text":
                widget = QLineEdit()
                placeholder = f"Digite {label.lower()}..."
                if "Data" in label:
                    placeholder = "dd/mm/aaaa"
                widget.setPlaceholderText(placeholder)
            elif tipo == "combo_funcao":
                widget = QComboBox()
                widget.addItems(["", "Auxiliar", "Assistente", "Coordenador", "Gerente", "Diretor"])
            elif tipo == "combo_horario":
                widget = QComboBox()
                widget.addItems(["", "Comercial", "Tarde", "Noturno"])
            elif tipo == "check":
                widget = QCheckBox()

            if self.data:
                field_map_prof = {
                    'Empresa': 2,
                    'Data Admissão': 4,
                    'Data Demissão': 5,
                    'Cargo': 6,
                    'Número do CBO': 48,
                    'Setor': 7,
                    'Função': 8,
                    'Subsetor': 9,
                    'Status': 10,
                    'Área': 11,
                    'Horário': 12,
                    'Salário': 13,
                    'Vale Transporte': 14,
                    'Data Base Férias': 15,
                    'Férias Pendentes': 16,
                    'Esticar Foto na Tabela': 17
                }
                idx = field_map_prof.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    if tipo == "text":
                        value = str(self.data[idx])
                        if "Data" in label:
                            if value:
                                try:
                                    date = parse(value)
                                    value = date.strftime("%d/%m/%Y")
                                except:
                                    pass
                        widget.setText(value)
                    elif "combo" in tipo:
                        widget.setCurrentText(self.data[idx])
                    elif tipo == "check":
                        widget.setChecked(bool(self.data[idx]))

            self.widgets[label] = widget
            prof_layout.addRow(f"{label}:", widget)

        # Adicionar status radio buttons
        status_group = QGroupBox("Status")
        status_layout = QHBoxLayout(status_group)
        self.radio_ativo = QRadioButton("Ativo")
        self.radio_demitido = QRadioButton("Demitido")
        status_layout.addWidget(self.radio_ativo)
        status_layout.addWidget(self.radio_demitido)
        prof_layout.addRow(status_group)

        self.tab_widget.addTab(prof_tab, "Informações Profissionais")

        # Tab Endereço e Contato
        contact_tab = QWidget()
        contact_layout = QFormLayout(contact_tab)

        campos_contact = [
            ("Telefone Contato", "text"), ("Telefone Emergência", "text"),
            ("Rua", "text"), ("Número", "text"),
            ("Bairro", "text"), ("Cidade", "text"), ("Estado", "text"), ("CEP", "text"),
            ("E-mail", "text")
        ]

        for label, tipo in campos_contact:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            widget.setPlaceholderText(placeholder)
            if label == "Número":
                widget.setMaximumWidth(100)

            if self.data:
                field_map_contact = {
                    'Telefone Contato': 18,
                    'Telefone Emergência': 19,
                    'Rua': 20,
                    'Número': 21,
                    'Bairro': 22,
                    'Cidade': 23,
                    'Estado': 24,
                    'CEP': 25,
                    'E-mail': 26
                }
                idx = field_map_contact.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    widget.setText(str(self.data[idx]))

            self.widgets[label] = widget
            contact_layout.addRow(f"{label}:", widget)

        self.tab_widget.addTab(contact_tab, "Endereço e Contato")

        # Tab Documentos
        doc_tab = QWidget()
        doc_layout = QFormLayout(doc_tab)

        campos_doc = [
            ("Num Carteira Trabalho", "text"), ("Série Carteira Trabalho", "text"),
            ("Data Expedição CTPS", "text"), ("UF CTPS", "text"),
            ("Num CNH", "text"), ("Outro Documento Nome", "text")
        ]

        for label, tipo in campos_doc:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            if "Data" in label:
                placeholder = "dd/mm/aaaa"
            widget.setPlaceholderText(placeholder)

            if self.data:
                field_map_doc = {
                    'Num Carteira Trabalho': 41,
                    'Série Carteira Trabalho': 42,
                    'Data Expedição CTPS': 43,
                    'UF CTPS': 44,
                    'Num CNH': 62,
                    'Outro Documento Nome': 64
                }
                idx = field_map_doc.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    value = str(self.data[idx])
                    if "Data" in label:
                        if value:
                            try:
                                date = parse(value)
                                value = date.strftime("%d/%m/%Y")
                            except:
                                pass
                        widget.setText(value)

            self.widgets[label.replace(' ', '_')] = widget
            doc_layout.addRow(f"{label}:", widget)

        # Adicionar uploads para documentos
        documentos_upload = [
            ("RG Arquivo", "rg_arquivo"),
            ("CPF Arquivo", "cpf_arquivo"),
            ("Título Eleitor Arquivo", "titulo_eleitor_arquivo"),
            ("Reservista Arquivo", "reservista_arquivo"),
            ("PIS/NIS Arquivo", "pis_nis_arquivo"),
            ("CNH Arquivo", "cnh_arquivo"),
            ("Outro Documento Arquivo", "outro_documento_arquivo")
        ]

        for label, field in documentos_upload:
            upload_layout = QHBoxLayout()
            widget = QLineEdit()
            widget.setReadOnly(True)
            btn_upload = QPushButton("📁 Upload")
            btn_upload.clicked.connect(lambda _, f=field: self.upload_document(f))
            btn_remove_doc = QPushButton("🗑️ Remover")
            btn_remove_doc.setObjectName("remove")
            btn_remove_doc.clicked.connect(lambda _, f=field: self.remove_document(f))
            upload_layout.addWidget(widget)
            upload_layout.addWidget(btn_upload)
            upload_layout.addWidget(btn_remove_doc)
            doc_layout.addRow(f"{label}:", upload_layout)
            self.widgets[field] = widget

        if self.data:
            field_map_upload = {
                'rg_arquivo': 54,
                'cpf_arquivo': 55,
                'titulo_eleitor_arquivo': 56,
                'reservista_arquivo': 57,
                'pis_nis_arquivo': 58,
                'cnh_arquivo': 63,
                'outro_documento_arquivo': 65
            }
            for f, idx in field_map_upload.items():
                if idx < len(self.data) and self.data[idx] is not None:
                    self.widgets[f].setText(self.data[idx])

        self.tab_widget.addTab(doc_tab, "Documentos")

        # Tab Banco
        bank_tab = QWidget()
        bank_layout = QFormLayout(bank_tab)

        campos_bank = [
            ("Banco Número", "text"), ("Agência", "text"),
            ("Conta Corrente", "text"), ("PIX", "text")
        ]

        for label, tipo in campos_bank:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            widget.setPlaceholderText(placeholder)

            if self.data:
                field_map_bank = {
                    'Banco Número': 49,
                    'Agência': 50,
                    'Conta Corrente': 51,
                    'PIX': 60
                }
                idx = field_map_bank.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    widget.setText(str(self.data[idx]))

            self.widgets[label.replace(' ', '_')] = widget
            bank_layout.addRow(f"{label}:", widget)

        self.tab_widget.addTab(bank_tab, "Dados Bancários")

        main_layout.addWidget(self.tab_widget)

        # Botões de ação
        btn_action_layout = QHBoxLayout()
        btn_salvar = QPushButton("💾 SALVAR")
        btn_salvar.clicked.connect(self.save)
        btn_action_layout.addWidget(btn_salvar)

        btn_cancelar = QPushButton("❌ CANCELAR")
        btn_cancelar.clicked.connect(self.reject)
        btn_action_layout.addWidget(btn_cancelar)

        main_layout.addLayout(btn_action_layout)

        scroll.setWidget(content)
        layout.addWidget(scroll)

        # Configurar status
        if self.data and self.data[5]:  # data_demissao
            self.radio_demitido.setChecked(True)
        else:
            self.radio_ativo.setChecked(True)
        self.widgets['Data Demissão'].setEnabled(self.radio_demitido.isChecked())
        self.radio_ativo.toggled.connect(self.toggle_demissao)

    def show_photo_context(self, position):
        if self.photo_path:
            menu = QMenu(self)
            enlarge_action = menu.addAction("Ampliar Foto")
            action = menu.exec(self.photo_label.mapToGlobal(position))
            if action == enlarge_action:
                dialog = PhotoDialog(self.photo_path, self)
                dialog.exec()

    def toggle_demissao(self, checked):
        self.widgets['Data Demissão'].setEnabled(not checked)
        if checked:
            self.widgets['Data Demissão'].setText("")

    def select_photo(self, event):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Selecionar Foto", "",
            "Imagens (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if file_path:
            self.photo_path = file_path
            pixmap = QPixmap(file_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def remove_photo(self):
        self.photo_path = None
        self.photo_label.clear()
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")

    def load_existing_photo(self, photo_path):
        if photo_path and os.path.exists(photo_path):
            self.photo_path = photo_path
            pixmap = QPixmap(photo_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def upload_document(self, field):
        file_path, _ = QFileDialog.getOpenFileName(self, "Selecionar Documento", "", "Imagens e PDF (*.png *.jpg *.jpeg *.bmp *.gif *.pdf)")
        if file_path:
            filename = f"doc_{field}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(file_path)}"
            final_path = os.path.join('documentos', filename)
            try:
                with open(file_path, 'rb') as f_in:
                    with open(final_path, 'wb') as f_out:
                        f_out.write(f_in.read())
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Erro ao copiar arquivo: {str(e)}")
                return
            self.widgets[field].setText(final_path)

    def remove_document(self, field):
        current_path = self.widgets[field].text()
        if current_path and os.path.exists(current_path):
            reply = QMessageBox.question(self, "Confirmação", "Tem certeza que deseja remover este documento?", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                try:
                    os.remove(current_path)
                except Exception as e:
                    QMessageBox.warning(self, "Aviso", f"Não foi possível remover o arquivo: {str(e)}")
        self.widgets[field].setText('')

    def save(self):
        if not self.widgets["Nome"].text().strip():
            QMessageBox.warning(self, "Erro", "O campo Nome é obrigatório!")
            return

        try:
            final_photo_path = None
            if self.photo_path:
                if self.data and self.photo_path == self.data[1]:
                    final_photo_path = self.photo_path
                else:
                    filename = f"foto_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(self.photo_path)}"
                    final_photo_path = os.path.join('fotos_funcionarios', filename)
                    shutil.copy2(self.photo_path, final_photo_path)

            # Coletar dados
            dados = [final_photo_path]
            campos = [
                "Empresa", "Nome", "Data Admissão", "Data Demissão", "Cargo", "Número do CBO", "Setor",
                "Função", "Subsetor", "Status", "Área", "Horário", "Salário", "Vale Transporte",
                "Data Base Férias", "Férias Pendentes", "Esticar Foto na Tabela",
                "Telefone Contato", "Telefone Emergência", "Rua", "Número",
                "Bairro", "Cidade", "Estado", "CEP", "E-mail",
                "Data Nascimento", "Dependentes (Nome,CPF separados por ;)", "Local Nascimento", "País",
                "Estado Civil", "Nome Mãe", "Nome Pai", "RG",
                "Data Emissão RG", "Órgão Emissão RG", "CPF", "Título Eleitor",
                "Zona Eleitor", "Seção Eleitor", "Num Carteira Trabalho", "Série Carteira Trabalho",
                "Data Expedição CTPS", "UF CTPS", "Cor", "Sexo",
                "Grau Instrução", "Reservista", "PIS/NIS", "rg_arquivo", "cpf_arquivo",
                "titulo_eleitor_arquivo", "reservista_arquivo", "pis_nis_arquivo",
                "Banco Número", "Agência", "Conta Corrente", "PIX",
                "Possui Deficiência", "Observações",
                "Num CNH", "cnh_arquivo", "Outro Documento Nome", "outro_documento_arquivo"
            ]

            status_value = "Ativo" if self.radio_ativo.isChecked() else "Demitido"

            for campo in campos:
                if campo == "Data Demissão":
                    continue
                if campo in ["rg_arquivo", "cpf_arquivo", "titulo_eleitor_arquivo", "reservista_arquivo", "pis_nis_arquivo", "cnh_arquivo", "outro_documento_arquivo"]:
                    widget = self.widgets[campo]
                else:
                    widget = self.widgets.get(campo, None) or self.widgets.get(campo.replace(' (Nome,CPF separados por ;)', ''), None) or self.widgets.get(campo.replace(' ', '_'), None) or self.widgets.get(campo.replace(' Número do CBO', 'Número do CBO'), None)
                if widget is None:
                    value = None
                elif isinstance(widget, QLineEdit):
                    value = widget.text().strip()
                    if campo in ["Salário", "Vale Transporte", "Férias Pendentes"]:
                        value = clean_currency(value)
                    elif "Data" in campo:
                        if value:
                            try:
                                parsed = parse(value, dayfirst=True)
                                value = parsed.strftime('%Y-%m-%d')
                            except:
                                value = None
                elif isinstance(widget, QComboBox):
                    value = widget.currentText().strip()
                elif isinstance(widget, QCheckBox):
                    value = 1 if widget.isChecked() else 0
                elif isinstance(widget, QTextEdit):
                    value = widget.toPlainText().strip()
                else:
                    value = None

                if campo == "Status":
                    value = status_value

                dados.append(value)

            # Insert Data Demissão based on radio
            if self.radio_ativo.isChecked():
                dados.insert(4, None)
            else:
                value = self.widgets['Data Demissão'].text().strip()
                if value:
                    try:
                        parsed = parse(value, dayfirst=True)
                        value = parsed.strftime('%Y-%m-%d')
                    except:
                        value = None
                dados.insert(4, value)

            if self.data[0] is not None:
                # Atualizar funcionário existente
                cursor.execute('''
                    UPDATE funcionarios SET foto=?, empresa=?, nome=?, data_admissao=?, data_demissao=?, 
                    cargo=?, num_cargo=?, setor=?, funcao=?, subsetor=?, status=?, area=?, horario=?, salario=?, vale_transporte=?, 
                    data_base_ferias=?, ferias_pendentes=?, esticar_foto=?,
                    telefone_contato=?, telefone_emergencia=?, rua=?, numero=?, bairro=?, cidade=?, estado=?, cep=?, email=?,
                    data_nascimento=?, dependentes=?, local_nascimento=?, pais=?,
                    estado_civil=?, nome_mae=?, nome_pai=?, rg=?,
                    data_emissao_rg=?, orgao_emissao_rg=?, cpf=?, titulo_eleitor=?,
                    zona_eleitor=?, secao_eleitor=?, num_carteira_trabalho=?, serie_carteira_trabalho=?,
                    data_expedicao_ctps=?, uf_ctps=?, cor=?, sexo=?,
                    grau_instrucao=?, reservista=?, pis_nis=?, rg_arquivo=?, cpf_arquivo=?, titulo_eleitor_arquivo=?, reservista_arquivo=?, pis_nis_arquivo=?,
                    banco_numero=?, agencia=?, conta_corrente=?, pix=?,
                    possui_deficiencia=?, observacoes=?,
                    num_cnh=?, cnh_arquivo=?, outro_documento_nome=?, outro_documento_arquivo=? WHERE id=?
                ''', (*dados, self.data[0]))
            else:
                # Inserir novo funcionário
                cursor.execute('''
                    INSERT INTO funcionarios (foto, empresa, nome, data_admissao, data_demissao, 
                    cargo, num_cargo, setor, funcao, subsetor, status, area, horario, salario, vale_transporte, 
                    data_base_ferias, ferias_pendentes, esticar_foto,
                    telefone_contato, telefone_emergencia, rua, numero, bairro, cidade, estado, cep, email,
                    data_nascimento, dependentes, local_nascimento, pais,
                    estado_civil, nome_mae, nome_pai, rg,
                    data_emissao_rg, orgao_emissao_rg, cpf, titulo_eleitor,
                    zona_eleitor, secao_eleitor, num_carteira_trabalho, serie_carteira_trabalho,
                    data_expedicao_ctps, uf_ctps, cor, sexo,
                    grau_instrucao, reservista, pis_nis, rg_arquivo, cpf_arquivo, titulo_eleitor_arquivo, reservista_arquivo, pis_nis_arquivo,
                    banco_numero, agencia, conta_corrente, pix,
                    possui_deficiencia, observacoes,
                    num_cnh, cnh_arquivo, outro_documento_nome, outro_documento_arquivo) 
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                    ?, ?, ?, ?, ?, ?)
                    ''', dados)

            conn.commit()
            self.accept()

        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Erro ao salvar: {str(e)}")


class PJDialog(QDialog):
    def __init__(self, parent=None, data=None):
        super().__init__(parent)
        self.data = data if data else [None] * 55  # Updated for new fields
        self.photo_path = None
        self.setWindowTitle("Editar PJ" if data else "Adicionar PJ")
        self.resize(800, 1200)
        self.setStyleSheet("""
            QDialog {
                background-color: #ecf0f1;
                font-family: Arial;
            }
            QLabel {
                font-weight: bold;
                color: #2c3e50;
                font-size: 12px;
            }
            QLineEdit, QComboBox, QDateEdit {
                padding: 8px;
                font-size: 12px;
                border: 2px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                margin-bottom: 5px;
            }
            QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QTextEdit:focus, QCheckBox:focus, QPushButton:focus {
                border-color: #3498db;
                outline: none;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 12px;
                font-size: 12px;
                font-weight: bold;
                border-radius: 6px;
                margin: 5px;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton#remove {
                background-color: #e74c3c;
            }
            QPushButton#remove:hover {
                background-color: #c0392b;
            }
        """)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        # Scroll area
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        content = QWidget()
        main_layout = QVBoxLayout(content)

        # Photo group
        photo_group = QGroupBox("FOTO DO RESPONSÁVEL")
        photo_group.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                color: #2c3e50;
                border: 2px solid #bdc3c7;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
            }
        """)
        photo_layout = QVBoxLayout(photo_group)

        photo_inner_layout = QHBoxLayout()

        self.photo_label = DropLabel(self)
        self.photo_label.setFixedSize(200, 200)
        self.photo_label.setStyleSheet("""
            QLabel {
                border: 3px dashed #95a5a6;
                border-radius: 10px;
                background-color: #f8f9fa;
            }
        """)
        self.photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")
        self.photo_label.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.photo_label.customContextMenuRequested.connect(self.show_photo_context)

        photo_inner_layout.addWidget(self.photo_label)

        btn_layout = QVBoxLayout()
        btn_select = QPushButton("📁 Selecionar Foto")
        btn_select.clicked.connect(lambda: self.select_photo(None))
        btn_layout.addWidget(btn_select)

        btn_remove = QPushButton("🗑️ Remover Foto")
        btn_remove.setObjectName("remove")
        btn_remove.clicked.connect(self.remove_photo)
        btn_layout.addWidget(btn_remove)

        photo_inner_layout.addLayout(btn_layout)
        photo_layout.addLayout(photo_inner_layout)
        main_layout.addWidget(photo_group)

        # Carregar foto existente se estiver editando
        if self.data and self.data[1]:
            self.load_existing_photo(self.data[1])

        # Tab widget for PJ
        self.tab_widget = QTabWidget()
        self.tab_widget.setStyleSheet("""
            QTabWidget::pane {
                border: 1px solid #bdc3c7;
                border-radius: 6px;
            }
            QTabBar::tab {
                background-color: #3498db;
                color: white;
                padding: 10px 20px;
                border-top-left-radius: 6px;
                border-top-right-radius: 6px;
            }
            QTabBar::tab:selected {
                background-color: #2980b9;
            }
        """)

        # Tab Informações Pessoais (for responsável)
        personal_tab = QWidget()
        personal_layout = QFormLayout(personal_tab)

        campos_pessoais_pj = [
            ("Código no Metrics", "text"),
            ("Nome Responsável*", "text"), ("Data Nascimento", "text"), ("Dependentes (Nome,CPF separados por ;)", "text"),
            ("Local Nascimento", "text"), ("País", "text"),
            ("Estado Civil", "combo_estado_civil"), ("Nome Mãe", "text"),
            ("Nome Pai", "text"), ("RG", "text"),
            ("Data Emissão RG", "text"), ("Órgão Emissão RG", "text"),
            ("CPF", "text"), ("Título Eleitor", "text"),
            ("Zona Eleitor", "text"), ("Seção Eleitor", "text"),
            ("Cor", "text"), ("Sexo", "combo_sexo"),
            ("Grau Instrução", "text"), ("Reservista", "text"),
            ("PIS/NIS", "text"), ("Possui Deficiência", "check")
        ]

        self.widgets = {}

        for label, tipo in campos_pessoais_pj:
            if tipo == "text":
                widget = QLineEdit()
                placeholder = f"Digite {label.lower()}..."
                if "Data" in label:
                    placeholder = "dd/mm/aaaa"
                widget.setPlaceholderText(placeholder)
            elif tipo == "combo_estado_civil":
                widget = QComboBox()
                widget.addItems(["", "Solteiro", "Casado", "Divorciado", "Viúvo"])
            elif tipo == "combo_sexo":
                widget = QComboBox()
                widget.addItems(["", "Masculino", "Feminino", "Outro"])
            elif tipo == "check":
                widget = QCheckBox()

            if self.data:
                field_map_pj = {
                    'Código no Metrics': 2,
                    'Nome Responsável': 3,
                    'Data Nascimento': 22,
                    'Dependentes (Nome,CPF separados por ;)': 23,
                    'Local Nascimento': 24,
                    'País': 25,
                    'Estado Civil': 26,
                    'Nome Mãe': 27,
                    'Nome Pai': 28,
                    'RG': 29,
                    'Data Emissão RG': 30,
                    'Órgão Emissão RG': 31,
                    'CPF': 32,
                    'Título Eleitor': 33,
                    'Zona Eleitor': 34,
                    'Seção Eleitor': 35,
                    'Cor': 36,
                    'Sexo': 37,
                    'Grau Instrução': 38,
                    'Reservista': 39,
                    'PIS/NIS': 40,
                    'Possui Deficiência': 48
                }
                field_name = label.replace('*', '').replace(' (Nome,CPF separados por ;)', '')
                idx = field_map_pj.get(field_name)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    if tipo == "text":
                        value = str(self.data[idx])
                        if "Data" in label:
                            if value:
                                try:
                                    date = parse(value)
                                    value = date.strftime("%d/%m/%Y")
                                except:
                                    pass
                        widget.setText(value)
                    elif "combo" in tipo:
                        widget.setCurrentText(self.data[idx])
                    elif tipo == "check":
                        widget.setChecked(bool(self.data[idx]))

            self.widgets[field_name] = widget
            personal_layout.addRow(f"{label}:", widget)

        # Observações
        observacoes_label = QLabel("Observações:")
        self.widgets['Observações'] = QTextEdit()
        if self.data and self.data[50] is not None:
            self.widgets['Observações'].setText(self.data[50])
        personal_layout.addRow(observacoes_label, self.widgets['Observações'])

        self.tab_widget.addTab(personal_tab, "Informações Pessoais")

        # Tab Informações Profissionais (for PJ)
        prof_tab = QWidget()
        prof_layout = QFormLayout(prof_tab)

        campos_prof_pj = [
            ("Nome Empresa", "text"), ("Ano Abertura", "text"),
            ("CNPJ", "text"), ("I.E (Inscrição Estadual)", "text"),
            ("Simples Nacional", "text"), ("Departamento", "text")
        ]

        for label, tipo in campos_prof_pj:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            widget.setPlaceholderText(placeholder)

            if self.data:
                field_map_prof_pj = {
                    'Nome Empresa': 4,
                    'Ano Abertura': 5,
                    'CNPJ': 6,
                    'I.E (Inscrição Estadual)': 7,
                    'Simples Nacional': 8,
                    'Departamento': 9
                }
                idx = field_map_prof_pj.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    widget.setText(str(self.data[idx]))

            self.widgets[label.replace(' (Inscrição Estadual)', '')] = widget
            prof_layout.addRow(f"{label}:", widget)

        self.tab_widget.addTab(prof_tab, "Informações Profissionais")

        # Tab Endereço e Contato
        contact_tab = QWidget()
        contact_layout = QFormLayout(contact_tab)

        campos_contact_pj = [
            ("Telefone Contato", "text"), ("Telefone Emergência", "text"),
            ("Rua", "text"), ("Número", "text"),
            ("Bairro", "text"), ("Cidade", "text"), ("Estado", "text"), ("CEP", "text"),
            ("E-mail", "text")
        ]

        for label, tipo in campos_contact_pj:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            widget.setPlaceholderText(placeholder)
            if label == "Número":
                widget.setMaximumWidth(100)

            if self.data:
                field_map_contact_pj = {
                    'Telefone Contato': 19,
                    'Telefone Emergência': 20,
                    'Rua': 13,
                    'Número': 14,
                    'Bairro': 15,
                    'Cidade': 16,
                    'Estado': 17,
                    'CEP': 18,
                    'E-mail': 21
                }
                idx = field_map_contact_pj.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    widget.setText(str(self.data[idx]))

            self.widgets[label] = widget
            contact_layout.addRow(f"{label}:", widget)

        self.tab_widget.addTab(contact_tab, "Endereço e Contato")

        # Tab Dados Bancários
        bank_tab = QWidget()
        bank_layout = QFormLayout(bank_tab)

        campos_bank_pj = [
            ("Banco Número", "text"), ("Agência", "text"),
            ("Conta Corrente", "text"), ("PIX", "text")
        ]

        for label, tipo in campos_bank_pj:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            widget.setPlaceholderText(placeholder)

            if self.data:
                field_map_bank_pj = {
                    'Banco Número': 10,
                    'Agência': 11,
                    'Conta Corrente': 12,
                    'PIX': 49
                }
                idx = field_map_bank_pj.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    widget.setText(str(self.data[idx]))

            self.widgets[label.replace(' ', '_')] = widget
            bank_layout.addRow(f"{label}:", widget)

        self.tab_widget.addTab(bank_tab, "Dados Bancários")

        # Tab Documentos for PJ
        doc_tab = QWidget()
        doc_layout = QFormLayout(doc_tab)

        campos_doc_pj = [
            ("Num CNH", "text"), ("Outro Documento Nome", "text")
        ]

        for label, tipo in campos_doc_pj:
            widget = QLineEdit()
            placeholder = f"Digite {label.lower()}..."
            if "Data" in label:
                placeholder = "dd/mm/aaaa"
            widget.setPlaceholderText(placeholder)

            if self.data:
                field_map_doc_pj = {
                    'Num CNH': 51,
                    'Outro Documento Nome': 53
                }
                idx = field_map_doc_pj.get(label)
                if idx is not None and idx < len(self.data) and self.data[idx] is not None:
                    value = str(self.data[idx])
                    if "Data" in label:
                        if value:
                            try:
                                date = parse(value)
                                value = date.strftime("%d/%m/%Y")
                            except:
                                pass
                        widget.setText(value)

            self.widgets[label.replace(' ', '_')] = widget
            doc_layout.addRow(f"{label}:", widget)

        documentos_upload_pj = [
            ("RG Arquivo", "rg_arquivo"),
            ("CPF Arquivo", "cpf_arquivo"),
            ("CNPJ Arquivo", "cnpj_arquivo"),
            ("I.E Arquivo", "ie_arquivo"),
            ("Título Eleitor Arquivo", "titulo_eleitor_arquivo"),
            ("Reservista Arquivo", "reservista_arquivo"),
            ("PIS/NIS Arquivo", "pis_nis_arquivo"),
            ("CNH Arquivo", "cnh_arquivo"),
            ("Outro Documento Arquivo", "outro_documento_arquivo")
        ]

        for label, field in documentos_upload_pj:
            upload_layout = QHBoxLayout()
            widget = QLineEdit()
            widget.setReadOnly(True)
            btn_upload = QPushButton("📁 Upload")
            btn_upload.clicked.connect(lambda _, f=field: self.upload_document(f))
            btn_remove_doc = QPushButton("🗑️ Remover")
            btn_remove_doc.setObjectName("remove")
            btn_remove_doc.clicked.connect(lambda _, f=field: self.remove_document(f))
            upload_layout.addWidget(widget)
            upload_layout.addWidget(btn_upload)
            upload_layout.addWidget(btn_remove_doc)
            doc_layout.addRow(f"{label}:", upload_layout)
            self.widgets[field] = widget

        if self.data:
            field_map_upload_pj = {
                'rg_arquivo': 41,
                'cpf_arquivo': 42,
                'cnpj_arquivo': 43,
                'ie_arquivo': 44,
                'titulo_eleitor_arquivo': 45,
                'reservista_arquivo': 46,
                'pis_nis_arquivo': 47,
                'cnh_arquivo': 52,
                'outro_documento_arquivo': 54
            }
            for f, idx in field_map_upload_pj.items():
                if idx < len(self.data) and self.data[idx] is not None:
                    self.widgets[f].setText(self.data[idx])

        self.tab_widget.addTab(doc_tab, "Documentos")

        main_layout.addWidget(self.tab_widget)

        # Botões de ação
        btn_action_layout = QHBoxLayout()
        btn_salvar = QPushButton("💾 SALVAR")
        btn_salvar.clicked.connect(self.save)
        btn_action_layout.addWidget(btn_salvar)

        btn_cancelar = QPushButton("❌ CANCELAR")
        btn_cancelar.clicked.connect(self.reject)
        btn_action_layout.addWidget(btn_cancelar)

        main_layout.addLayout(btn_action_layout)

        scroll.setWidget(content)
        layout.addWidget(scroll)

    def show_photo_context(self, position):
        if self.photo_path:
            menu = QMenu(self)
            enlarge_action = menu.addAction("Ampliar Foto")
            action = menu.exec(self.photo_label.mapToGlobal(position))
            if action == enlarge_action:
                dialog = PhotoDialog(self.photo_path, self)
                dialog.exec()

    def select_photo(self, event):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Selecionar Foto", "",
            "Imagens (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if file_path:
            self.photo_path = file_path
            pixmap = QPixmap(file_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def remove_photo(self):
        self.photo_path = None
        self.photo_label.clear()
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")

    def load_existing_photo(self, photo_path):
        if photo_path and os.path.exists(photo_path):
            self.photo_path = photo_path
            pixmap = QPixmap(photo_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def upload_document(self, field):
        file_path, _ = QFileDialog.getOpenFileName(self, "Selecionar Documento", "", "Imagens e PDF (*.png *.jpg *.jpeg *.bmp *.gif *.pdf)")
        if file_path:
            filename = f"doc_{field}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(file_path)}"
            final_path = os.path.join('documentos', filename)
            try:
                with open(file_path, 'rb') as f_in:
                    with open(final_path, 'wb') as f_out:
                        f_out.write(f_in.read())
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Erro ao copiar arquivo: {str(e)}")
                return
            self.widgets[field].setText(final_path)

    def remove_document(self, field):
        current_path = self.widgets[field].text()
        if current_path and os.path.exists(current_path):
            reply = QMessageBox.question(self, "Confirmação", "Tem certeza que deseja remover este documento?", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                try:
                    os.remove(current_path)
                except Exception as e:
                    QMessageBox.warning(self, "Aviso", f"Não foi possível remover o arquivo: {str(e)}")
        self.widgets[field].setText('')

    def save(self):
        if not self.widgets["Nome Responsável"].text().strip():
            QMessageBox.warning(self, "Erro", "O campo Nome Responsável é obrigatório!")
            return

        try:
            final_photo_path = None
            if self.photo_path:
                if self.data and self.photo_path == self.data[1]:
                    final_photo_path = self.photo_path
                else:
                    filename = f"foto_pj_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(self.photo_path)}"
                    final_photo_path = os.path.join('fotos_pjs', filename)
                    shutil.copy2(self.photo_path, final_photo_path)

            # Coletar dados
            dados = [final_photo_path]
            campos_pj = [
                "Código no Metrics", "Nome Responsável", "Nome Empresa", "Ano Abertura", "CNPJ", "I.E (Inscrição Estadual)", "Simples Nacional", "Departamento",
                "Banco Número", "Agência", "Conta Corrente", "PIX",
                "Rua", "Número", "Bairro", "Cidade", "Estado", "CEP",
                "Telefone Contato", "Telefone Emergência", "E-mail",
                "Data Nascimento", "Dependentes (Nome,CPF separados por ;)", "Local Nascimento", "País",
                "Estado Civil", "Nome Mãe", "Nome Pai", "RG",
                "Data Emissão RG", "Órgão Emissão RG", "CPF", "Título Eleitor",
                "Zona Eleitor", "Seção Eleitor", "Cor", "Sexo",
                "Grau Instrução", "Reservista", "PIS/NIS", "rg_arquivo", "cpf_arquivo", "cnpj_arquivo", "ie_arquivo", "titulo_eleitor_arquivo", "reservista_arquivo", "pis_nis_arquivo",
                "Possui Deficiência", "Observações",
                "Num CNH", "cnh_arquivo", "Outro Documento Nome", "outro_documento_arquivo"
            ]

            for campo in campos_pj:
                if campo in ["rg_arquivo", "cpf_arquivo", "cnpj_arquivo", "ie_arquivo", "titulo_eleitor_arquivo", "reservista_arquivo", "pis_nis_arquivo", "cnh_arquivo", "outro_documento_arquivo"]:
                    widget = self.widgets[campo]
                else:
                    widget = self.widgets.get(campo, None) or self.widgets.get(campo.replace(' (Inscrição Estadual)', ''), None) or self.widgets.get(campo.replace(' ', '_'), None) or self.widgets.get(campo.replace(' (Nome,CPF separados por ;)', ''), None)
                if widget is None:
                    value = None
                elif isinstance(widget, QLineEdit):
                    value = widget.text().strip()
                    if "Data" in campo:
                        if value:
                            try:
                                parsed = parse(value, dayfirst=True)
                                value = parsed.strftime('%Y-%m-%d')
                            except:
                                value = None
                elif isinstance(widget, QComboBox):
                    value = widget.currentText().strip()
                elif isinstance(widget, QCheckBox):
                    value = 1 if widget.isChecked() else 0
                elif isinstance(widget, QTextEdit):
                    value = widget.toPlainText().strip()
                else:
                    value = None
                dados.append(value)

            if self.data[0] is not None:
                cursor.execute('''
                    UPDATE pjs SET foto=?, codigo_metrics=?, nome_responsavel=?, nome_empresa=?, ano_abertura=?, cnpj=?, ie=?, simples_nacional=?, departamento=?,
                    banco_numero=?, agencia=?, conta_corrente=?, pix=?,
                    rua=?, numero=?, bairro=?, cidade=?, estado=?, cep=?,
                    telefone_contato=?, telefone_emergencia=?, email=?,
                    data_nascimento=?, dependentes=?, local_nascimento=?, pais=?,
                    estado_civil=?, nome_mae=?, nome_pai=?, rg=?,
                    data_emissao_rg=?, orgao_emissao_rg=?, cpf=?, titulo_eleitor=?,
                    zona_eleitor=?, secao_eleitor=?, cor=?, sexo=?,
                    grau_instrucao=?, reservista=?, pis_nis=?, rg_arquivo=?, cpf_arquivo=?, cnpj_arquivo=?, ie_arquivo=?, titulo_eleitor_arquivo=?, reservista_arquivo=?, pis_nis_arquivo=?,
                    possui_deficiencia=?, observacoes=?,
                    num_cnh=?, cnh_arquivo=?, outro_documento_nome=?, outro_documento_arquivo=? WHERE id=?
                ''', (*dados, self.data[0]))
            else:
                cursor.execute('''
                    INSERT INTO pjs (foto, codigo_metrics, nome_responsavel, nome_empresa, ano_abertura, cnpj, ie, simples_nacional, departamento,
                    banco_numero, agencia, conta_corrente, pix,
                    rua, numero, bairro, cidade, estado, cep,
                    telefone_contato, telefone_emergencia, email,
                    data_nascimento, dependentes, local_nascimento, pais,
                    estado_civil, nome_mae, nome_pai, rg,
                    data_emissao_rg, orgao_emissao_rg, cpf, titulo_eleitor,
                    zona_eleitor, secao_eleitor, cor, sexo,
                    grau_instrucao, reservista, pis_nis, rg_arquivo, cpf_arquivo, cnpj_arquivo, ie_arquivo, titulo_eleitor_arquivo, reservista_arquivo, pis_nis_arquivo,
                    possui_deficiencia, observacoes,
                    num_cnh, cnh_arquivo, outro_documento_nome, outro_documento_arquivo) 
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                    ?, ?, ?, ?, ?, ?)
                    ''', dados)

            conn.commit()
            self.accept()

        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Erro ao salvar: {str(e)}")


class UsuarioDialog(QDialog):
    def __init__(self, parent=None, data=None):
        super().__init__(parent)
        self.data = data
        self.photo_path = None
        self.setWindowTitle("Editar Usuário" if data else "Adicionar Usuário")
        self.resize(600, 600)
        self.setStyleSheet("""
            QDialog {
                background-color: #ecf0f1;
                font-family: Arial;
            }
            QLabel {
                font-weight: bold;
                color: #2c3e50;
                font-size: 12px;
            }
            QLineEdit, QComboBox {
                padding: 12px;
                font-size: 14px;
                border: 2px solid #bdc3c7;
                border-radius: 6px;
                background-color: white;
                margin-bottom: 10px;
            }
            QLineEdit:focus, QComboBox:focus {
                border-color: #3498db;
                outline: none;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 15px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 6px;
                margin: 5px;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton#remove {
                background-color: #e74c3c;
            }
            QPushButton#remove:hover {
                background-color: #c0392b;
            }
        """)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        # Grupo da Foto
        photo_group = QGroupBox("FOTO DO USUÁRIO (OPCIONAL)")
        photo_group.setStyleSheet("""
            QGroupBox {
                font-weight: bold;
                font-size: 14px;
                color: #2c3e50;
                border: 2px solid #bdc3c7;
                border-radius: 8px;
                margin-top: 10px;
                padding-top: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 10px;
                padding: 0 5px 0 5px;
            }
        """)
        photo_layout = QVBoxLayout(photo_group)

        photo_inner_layout = QHBoxLayout()

        # Label da foto
        self.photo_label = DropLabel(self)
        self.photo_label.setFixedSize(200, 200)
        self.photo_label.setStyleSheet("""
            QLabel {
                border: 3px dashed #95a5a6;
                border-radius: 10px;
                background-color: #f8f9fa;
            }
        """)
        self.photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")
        self.photo_label.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.photo_label.customContextMenuRequested.connect(self.show_photo_context)

        photo_inner_layout.addWidget(self.photo_label)

        # Botões da foto
        btn_layout = QVBoxLayout()
        btn_select = QPushButton("📁 Selecionar Foto")
        btn_select.clicked.connect(lambda: self.select_photo(None))
        btn_layout.addWidget(btn_select)

        btn_remove = QPushButton("🗑️ Remover Foto")
        btn_remove.setObjectName("remove")
        btn_remove.clicked.connect(self.remove_photo)
        btn_layout.addWidget(btn_remove)

        photo_inner_layout.addLayout(btn_layout)
        photo_layout.addLayout(photo_inner_layout)
        layout.addWidget(photo_group)

        # Carregar foto existente se estiver editando
        if self.data and self.data[4]:
            self.load_existing_photo(self.data[4])

        # Grupo de Dados
        data_group = QGroupBox("DADOS DO USUÁRIO")
        data_group.setStyleSheet(photo_group.styleSheet())
        form_layout = QFormLayout(data_group)

        self.username = QLineEdit()
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.EchoMode.Password)
        self.role = QComboBox()
        self.role.addItems(["admin", "user"])

        if self.data:
            self.username.setText(self.data[1])
            self.password.setText(self.data[2])
            self.role.setCurrentText(self.data[3])

        form_layout.addRow("Username:", self.username)
        form_layout.addRow("Senha:", self.password)
        form_layout.addRow("Role:", self.role)

        layout.addWidget(data_group)

        # Botões de ação
        btn_action_layout = QHBoxLayout()
        btn_salvar = QPushButton("💾 SALVAR")
        btn_salvar.clicked.connect(self.save)
        btn_action_layout.addWidget(btn_salvar)

        btn_cancelar = QPushButton("❌ CANCELAR")
        btn_cancelar.clicked.connect(self.reject)
        btn_action_layout.addWidget(btn_cancelar)

        layout.addLayout(btn_action_layout)

    def show_photo_context(self, position):
        if self.photo_path:
            menu = QMenu(self)
            enlarge_action = menu.addAction("Ampliar Foto")
            action = menu.exec(self.photo_label.mapToGlobal(position))
            if action == enlarge_action:
                dialog = PhotoDialog(self.photo_path, self)
                dialog.exec()

    def select_photo(self, event):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Selecionar Foto", "",
            "Imagens (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if file_path:
            self.photo_path = file_path
            pixmap = QPixmap(file_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def remove_photo(self):
        self.photo_path = None
        self.photo_label.clear()
        self.photo_label.setText("🖼️\nClique ou arraste para\nadicionar foto\n(200x200px)")

    def load_existing_photo(self, photo_path):
        if photo_path and os.path.exists(photo_path):
            self.photo_path = photo_path
            pixmap = QPixmap(photo_path)
            if not pixmap.isNull():
                pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
                self.photo_label.setPixmap(pixmap)
                self.photo_label.setText("")

    def save(self):
        username = self.username.text().strip()
        password = self.password.text().strip()
        role = self.role.currentText()

        if not username or not password:
            QMessageBox.warning(self, "Erro", "Username e senha são obrigatórios!")
            return

        try:
            final_photo_path = None
            if self.photo_path:
                if self.data and self.photo_path == self.data[4]:
                    final_photo_path = self.photo_path
                else:
                    filename = f"foto_user_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(self.photo_path)}"
                    final_photo_path = os.path.join('fotos_usuarios', filename)
                    shutil.copy2(self.photo_path, final_photo_path)

            if self.data:
                cursor.execute('''
                    UPDATE usuarios SET username=?, password=?, role=?, foto=? WHERE id=?
                ''', (username, password, role, final_photo_path, self.data[0]))
            else:
                cursor.execute('''
                    INSERT INTO usuarios (username, password, role, foto) VALUES (?, ?, ?, ?)
                ''', (username, password, role, final_photo_path))

            conn.commit()
            self.accept()

        except sqlite3.IntegrityError:
            QMessageBox.warning(self, "Erro", "Username já existe!")
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Erro ao salvar: {str(e)}")


class UsuariosManager(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Gerenciador de Usuários")
        self.resize(800, 600)
        self.setStyleSheet("""
            QDialog {
                background-color: #ecf0f1;
            }
            QTableWidget {
                background-color: white;
                border: 2px solid #bdc3c7;
                border-radius: 8px;
            }
            QHeaderView::section {
                background-color: #2c3e50;
                color: white;
                padding: 12px;
            }
        """)
        self.setup_ui()
        self.load_data()

    def setup_ui(self):
        layout = QVBoxLayout(self)

        # Toolbar
        toolbar = QToolBar()
        btn_adicionar = QAction("➕ Adicionar Usuário", self)
        btn_adicionar.triggered.connect(self.adicionar_usuario)
        toolbar.addAction(btn_adicionar)

        btn_atualizar = QAction("🔄 Atualizar", self)
        btn_atualizar.triggered.connect(self.load_data)
        toolbar.addAction(btn_atualizar)

        layout.addWidget(toolbar)

        # Tabela
        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(["ID", "Username", "Role", "Foto", "Ações"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.show_context_menu)

        layout.addWidget(self.table)

    def load_data(self):
        cursor.execute("SELECT * FROM usuarios")
        usuarios = cursor.fetchall()

        self.table.setRowCount(len(usuarios))

        for row, user in enumerate(usuarios, 0):
            for col, valor in enumerate((user[0], user[1], user[3], user[4]), 0):
                if col == 3:  # Foto
                    photo_label = QLabel()
                    photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                    if valor and os.path.exists(valor):
                        pixmap = QPixmap(valor)
                        if not pixmap.isNull():
                            pixmap = pixmap.scaled(80, 75, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                            photo_label.setPixmap(pixmap)
                    else:
                        photo_label.setText("📷")
                    self.table.setCellWidget(row, col, photo_label)
                else:
                    self.table.setItem(row, col, QTableWidgetItem(str(valor) if valor else ""))

            self.table.setRowHeight(row, 75)

            # Botão de ações
            btn_edit = QPushButton("✏️ Editar")
            btn_edit.clicked.connect(lambda checked, r=row: self.editar_usuario(r))
            btn_delete = QPushButton("🗑️ Excluir")
            btn_delete.clicked.connect(lambda checked, r=row: self.excluir_usuario(r))

            actions_layout = QHBoxLayout()
            actions_layout.addWidget(btn_edit)
            actions_layout.addWidget(btn_delete)
            actions_widget = QWidget()
            actions_widget.setLayout(actions_layout)
            self.table.setCellWidget(row, 4, actions_widget)

    def show_context_menu(self, position):
        index = self.table.indexAt(position)
        row = index.row()
        menu = QMenu(self)
        view_photo_action = menu.addAction("🖼️ Ver Foto")
        edit_username_action = menu.addAction("✏️ Alterar Username")
        edit_password_action = menu.addAction("✏️ Alterar Senha")
        edit_role_action = menu.addAction("✏️ Alterar Role")
        edit_photo_action = menu.addAction("✏️ Alterar Foto")
        action = menu.exec(self.table.mapToGlobal(position))
        if action == view_photo_action:
            self.ver_foto(row)
        elif action == edit_username_action:
            self.alterar_campo(row, 'username')
        elif action == edit_password_action:
            self.alterar_campo(row, 'password')
        elif action == edit_role_action:
            self.alterar_campo(row, 'role')
        elif action == edit_photo_action:
            self.alterar_foto(row)

    def alterar_campo(self, row, campo):
        id_item = self.table.item(row, 0)
        if id_item:
            id_user = int(id_item.text())
            novo_valor, ok = QInputDialog.getText(self, f"Alterar {campo.capitalize()}", f"Novo {campo}:")
            if ok and novo_valor:
                if campo == 'role':
                    if novo_valor not in ['admin', 'user']:
                        QMessageBox.warning(self, "Erro", "Role deve ser 'admin' ou 'user'.")
                        return
                try:
                    cursor.execute(f"UPDATE usuarios SET {campo}=? WHERE id=?", (novo_valor, id_user))
                    conn.commit()
                    self.load_data()
                except sqlite3.IntegrityError:
                    QMessageBox.warning(self, "Erro", "Username já existe!")
                except Exception as e:
                    QMessageBox.critical(self, "Erro", str(e))

    def alterar_foto(self, row):
        id_item = self.table.item(row, 0)
        if id_item:
            id_user = int(id_item.text())
            file_path, _ = QFileDialog.getOpenFileName(self, "Selecionar Foto", "", "Imagens (*.png *.jpg *.jpeg *.bmp *.gif)")
            if file_path:
                filename = f"foto_user_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(file_path)}"
                final_photo_path = os.path.join('fotos_usuarios', filename)
                shutil.copy2(file_path, final_photo_path)
                cursor.execute("UPDATE usuarios SET foto=? WHERE id=?", (final_photo_path, id_user))
                conn.commit()
                self.load_data()

    def adicionar_usuario(self):
        dialog = UsuarioDialog(self)
        if dialog.exec():
            self.load_data()

    def editar_usuario(self, row):
        id_item = self.table.item(row, 0)
        if id_item:
            id_user = int(id_item.text())
            cursor.execute("SELECT * FROM usuarios WHERE id=?", (id_user,))
            data = cursor.fetchone()
            dialog = UsuarioDialog(self, data)
            if dialog.exec():
                self.load_data()

    def excluir_usuario(self, row):
        id_item = self.table.item(row, 0)
        username_item = self.table.item(row, 1)
        if id_item and username_item:
            if username_item.text() == "admin":
                QMessageBox.warning(self, "Aviso", "Não é possível excluir o usuário admin!")
                return
            reply = QMessageBox.question(
                self, "Confirmação",
                f"🗑️ Tem certeza que deseja excluir o usuário: {username_item.text()}?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                cursor.execute("DELETE FROM usuarios WHERE id=?", (int(id_item.text()),))
                conn.commit()
                self.load_data()

    def ver_foto(self, row):
        id_item = self.table.item(row, 0)
        if id_item:
            cursor.execute("SELECT foto FROM usuarios WHERE id=?", (int(id_item.text()),))
            result = cursor.fetchone()
            if result and result[0]:
                dialog = PhotoDialog(result[0], self)
                dialog.exec()
            else:
                QMessageBox.information(self, "Informação", "📷 Este usuário não possui foto.")


class RHSystem(QMainWindow):
    def __init__(self, username, role):
        super().__init__()
        self.username = username
        self.role = role
        self.current_theme = "default"
        self.setWindowTitle("Sistema de RH - Gerenciamento de Funcionários v1.0")
        self.setGeometry(100, 100, 1400, 800)
        self.apply_theme("default")
        self.setup_ui()
        self.load_data()
        self.load_data_pj()
        self.check_aniversariantes()

    def apply_theme(self, theme):
        if theme == "default":
            stylesheet = """
* { outline: 0; }
            QMainWindow {
                background-color: #ecf0f1;
                font-family: Arial;
            }
            QToolBar {
                background-color: #34495e;
                spacing: 5px;
                padding: 10px;
                border: none;
            }
            QToolButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 10px 15px;
                border-radius: 5px;
                font-weight: bold;
            }
            QToolButton:hover {
                background-color: #2980b9;
            }
            QTableWidget {
                background-color: white;
                border: 2px solid #bdc3c7;
                border-radius: 8px;
                gridline-color: transparent;
                font-size: 12px;
            }
            QTableWidget::item {
                padding: 8px;
                border-bottom: 1px solid #ecf0f1;
            }
            QTableWidget::item:selected {
                background-color: #3498db;
                color: white;
            }
            QHeaderView::section {
                background-color: #2c3e50;
                color: white;
                padding: 12px;
                border: none;
                font-weight: bold;
            }
            QLineEdit {
                padding: 12px;
                border: 2px solid #bdc3c7;
                border-radius: 6px;
                font-size: 14px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #3498db;
                outline: none;
            }
            QPushButton {
                background-color: #3498db;
                color: white;
                border: none;
                padding: 12px 20px;
                border-radius: 6px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton:focus {
                outline: none;
            }
            QMenu {
                background-color: white;
                border: 1px solid #bdc3c7;
                border-radius: 5px;
            }
            QMenu::item {
                padding: 8px 20px;
                border-bottom: 1px solid #ecf0f1;
            }
            QMenu::item:selected {
                background-color: #3498db;
                color: white;
            }
            QDialog {
                background-color: #ecf0f1;
            }
            QTextEdit {
                background-color: white;
                border: 2px solid #bdc3c7;
                border-radius: 6px;
            }
            QTextEdit:focus {
                border-color: #3498db;
                outline: none;
            }
            QCheckBox:focus {
                outline: none;
            }
            QComboBox:focus {
                border-color: #3498db;
                outline: none;
            }
            """
        elif theme == "rosa":
            stylesheet = """
* { outline: 0; }
            QMainWindow {
                background-color: #fce4ec;
                font-family: Arial;
            }
            QToolBar {
                background-color: #c2185b;
                spacing: 5px;
                padding: 10px;
                border: none;
            }
            QToolButton {
                background-color: #e91e63;
                color: white;
                border: none;
                padding: 10px 15px;
                border-radius: 5px;
                font-weight: bold;
            }
            QToolButton:hover {
                background-color: #d81b60;
            }
            QTableWidget {
                background-color: white;
                border: 2px solid #f8bbd0;
                border-radius: 8px;
                gridline-color: transparent;
                font-size: 12px;
            }
            QTableWidget::item {
                padding: 8px;
                border-bottom: 1px solid #fce4ec;
            }
            QTableWidget::item:selected {
                background-color: #e91e63;
                color: white;
            }
            QHeaderView::section {
                background-color: #c2185b;
                color: white;
                padding: 12px;
                border: none;
                font-weight: bold;
            }
            QLineEdit {
                padding: 12px;
                border: 2px solid #f8bbd0;
                border-radius: 6px;
                font-size: 14px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #e91e63;
                outline: none;
            }
            QPushButton {
                background-color: #e91e63;
                color: white;
                border: none;
                padding: 12px 20px;
                border-radius: 6px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #d81b60;
            }
            QPushButton:focus {
                outline: none;
            }
            QMenu {
                background-color: white;
                border: 1px solid #f8bbd0;
                border-radius: 5px;
            }
            QMenu::item {
                padding: 8px 20px;
                border-bottom: 1px solid #fce4ec;
            }
            QMenu::item:selected {
                background-color: #e91e63;
                color: white;
            }
            QDialog {
                background-color: #fce4ec;
            }
            QTextEdit {
                background-color: white;
                border: 2px solid #f8bbd0;
                border-radius: 6px;
            }
            QTextEdit:focus {
                border-color: #e91e63;
                outline: none;
            }
            QCheckBox:focus {
                outline: none;
            }
            QComboBox:focus {
                border-color: #e91e63;
                outline: none;
            }
            """
        elif theme == "azul":
            stylesheet = """
* { outline: 0; }
            QMainWindow {
                background-color: #e3f2fd;
                font-family: Arial;
            }
            QToolBar {
                background-color: #1976d2;
                spacing: 5px;
                padding: 10px;
                border: none;
            }
            QToolButton {
                background-color: #2196f3;
                color: white;
                border: none;
                padding: 10px 15px;
                border-radius: 5px;
                font-weight: bold;
            }
            QToolButton:hover {
                background-color: #1e88e5;
            }
            QTableWidget {
                background-color: white;
                border: 2px solid #bbdefb;
                border-radius: 8px;
                gridline-color: transparent;
                font-size: 12px;
            }
            QTableWidget::item {
                padding: 8px;
                border-bottom: 1px solid #e3f2fd;
            }
            QTableWidget::item:selected {
                background-color: #2196f3;
                color: white;
            }
            QHeaderView::section {
                background-color: #1976d2;
                color: white;
                padding: 12px;
                border: none;
                font-weight: bold;
            }
            QLineEdit {
                padding: 12px;
                border: 2px solid #bbdefb;
                border-radius: 6px;
                font-size: 14px;
                background-color: white;
            }
            QLineEdit:focus {
                border-color: #2196f3;
                outline: none;
            }
            QPushButton {
                background-color: #2196f3;
                color: white;
                border: none;
                padding: 12px 20px;
                border-radius: 6px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #1e88e5;
            }
            QPushButton:focus {
                outline: none;
            }
            QMenu {
                background-color: white;
                border: 1px solid #bbdefb;
                border-radius: 5px;
            }
            QMenu::item {
                padding: 8px 20px;
                border-bottom: 1px solid #e3f2fd;
            }
            QMenu::item:selected {
                background-color: #2196f3;
                color: white;
            }
            QDialog {
                background-color: #e3f2fd;
            }
            QTextEdit {
                background-color: white;
                border: 2px solid #bbdefb;
                border-radius: 6px;
            }
            QTextEdit:focus {
                border-color: #2196f3;
                outline: none;
            }
            QCheckBox:focus {
                outline: none;
            }
            QComboBox:focus {
                border-color: #2196f3;
                outline: none;
            }
            """
        self.setStyleSheet(stylesheet)
        self.current_theme = theme

    def setup_ui(self):
        # Widget central
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(15)
        main_layout.setContentsMargins(20, 20, 20, 20)

        # Barra de ferramentas superior
        toolbar = QToolBar()
        self.addToolBar(toolbar)

        self.btn_adicionar_func = QAction("➕ Adicionar Funcionário", self)
        self.btn_adicionar_func.triggered.connect(self.adicionar_funcionario)
        toolbar.addAction(self.btn_adicionar_func)

        self.btn_adicionar_pj = QAction("➕ Adicionar PJ", self)
        self.btn_adicionar_pj.triggered.connect(self.adicionar_pj)
        toolbar.addAction(self.btn_adicionar_pj)

        toolbar.addSeparator()

        btn_atualizar = QAction("🔄 Atualizar", self)
        btn_atualizar.triggered.connect(self.load_data)
        toolbar.addAction(btn_atualizar)

        toolbar.addSeparator()

        btn_relatorio_func = QAction("📊 Relatório Funcionários Excel", self)
        btn_relatorio_func.triggered.connect(self.gerar_relatorio_excel)
        toolbar.addAction(btn_relatorio_func)

        btn_relatorio_pj = QAction("📊 Relatório PJs Excel", self)
        btn_relatorio_pj.triggered.connect(self.gerar_relatorio_pj_excel)
        toolbar.addAction(btn_relatorio_pj)

        toolbar.addSeparator()

        btn_usuarios = QAction("👥 Gerenciar Usuários", self)
        btn_usuarios.triggered.connect(self.gerenciar_usuarios)
        toolbar.addAction(btn_usuarios)

        toolbar.addSeparator()

        # Menu de temas
        theme_menu = QMenu("🎨 Temas", self)
        theme_default = QAction("Padrão", self)
        theme_default.triggered.connect(lambda: self.apply_theme("default"))
        theme_rosa = QAction("Rosa", self)
        theme_rosa.triggered.connect(lambda: self.apply_theme("rosa"))
        theme_azul = QAction("Azul", self)
        theme_azul.triggered.connect(lambda: self.apply_theme("azul"))
        theme_menu.addAction(theme_default)
        theme_menu.addAction(theme_rosa)
        theme_menu.addAction(theme_azul)
        btn_themes = QAction("🎨 Temas", self)
        btn_themes.setMenu(theme_menu)
        toolbar.addAction(btn_themes)

        # Adicionar spacer para empurrar para a direita
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        toolbar.addWidget(spacer)

        # Adicionar label com informações
        info_label = QLabel(f"👤 {self.username} | v1.0 | © Todos os direitos reservados / All rights reserved")
        info_label.setStyleSheet("color: white; font-weight: bold;")
        toolbar.addWidget(info_label)

        # Tab widget
        self.tab_widget = QTabWidget()

        # Tab Funcionários
        func_tab = QWidget()
        func_layout = QVBoxLayout(func_tab)

        # Área de pesquisa e filtros
        search_layout = QHBoxLayout()

        self.search_input_func = QLineEdit()
        self.search_input_func.setPlaceholderText("🔍 Pesquisar por nome, cargo, setor...")
        self.search_input_func.textChanged.connect(self.filter_table_func)
        search_layout.addWidget(self.search_input_func)

        self.filter_combo_func = QComboBox()
        self.filter_combo_func.addItems(["Todos", "Com foto", "Sem foto", "Ativos", "Demitidos"])
        self.filter_combo_func.currentTextChanged.connect(self.filter_table_func)
        search_layout.addWidget(self.filter_combo_func)

        btn_expand_func = QPushButton("Expandir Colunas")
        btn_expand_func.clicked.connect(self.expand_columns_func)
        search_layout.addWidget(btn_expand_func)

        func_layout.addLayout(search_layout)

        # Tabela de funcionários
        self.table_func = QTableWidget()
        self.table_func.setColumnCount(17)
        self.table_func.setHorizontalHeaderLabels([
            "ID", "Foto", "Empresa", "Nome", "Data Admissão", "Data Demissão",
            "Cargo", "Setor", "Função", "Subsetor", "Status", "Área", "Horário", "Salário",
            "Vale Transporte", "Data Base Férias", "Férias Pendentes"
        ])

        header = self.table_func.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        header.resizeSection(1, 80)
        header.resizeSection(3, 200)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)

        self.table_func.setSortingEnabled(True)
        self.table_func.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.table_func.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.table_func.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table_func.doubleClicked.connect(self.ver_detalhes_func)
        self.table_func.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table_func.customContextMenuRequested.connect(self.show_context_menu_func)

        func_layout.addWidget(self.table_func)

        # Tab PJs
        pj_tab = QWidget()
        pj_layout = QVBoxLayout(pj_tab)

        search_layout_pj = QHBoxLayout()

        self.search_input_pj = QLineEdit()
        self.search_input_pj.setPlaceholderText("🔍 Pesquisar por nome responsável, empresa, CNPJ...")
        self.search_input_pj.textChanged.connect(self.filter_table_pj)
        search_layout_pj.addWidget(self.search_input_pj)

        self.filter_combo_pj = QComboBox()
        self.filter_combo_pj.addItems(["Todos", "Com foto", "Sem foto"])
        self.filter_combo_pj.currentTextChanged.connect(self.filter_table_pj)
        search_layout_pj.addWidget(self.filter_combo_pj)

        btn_expand_pj = QPushButton("Expandir Colunas")
        btn_expand_pj.clicked.connect(self.expand_columns_pj)
        search_layout_pj.addWidget(btn_expand_pj)

        pj_layout.addLayout(search_layout_pj)

        self.table_pj = QTableWidget()
        self.table_pj.setColumnCount(11)
        self.table_pj.setHorizontalHeaderLabels(["ID", "Foto", "Código no Metrics", "Nome Responsável", "CPF", "Nome Empresa", "Ano Abertura", "CNPJ", "I.E", "Simples Nacional", "Dados Bancários"])
        header_pj = self.table_pj.horizontalHeader()
        header_pj.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header_pj.setSectionResizeMode(1, QHeaderView.ResizeMode.Fixed)
        header_pj.resizeSection(1, 80)
        header_pj.resizeSection(3, 200)

        self.table_pj.setSortingEnabled(True)
        self.table_pj.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.table_pj.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.table_pj.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table_pj.doubleClicked.connect(self.ver_detalhes_pj)
        self.table_pj.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table_pj.customContextMenuRequested.connect(self.show_context_menu_pj)

        pj_layout.addWidget(self.table_pj)

        # Tab Importar (apenas para funcionários)
        import_tab = QWidget()
        import_layout = QVBoxLayout(import_tab)
        import_layout.addStretch()

        btn_import = QPushButton("📂 Selecionar Planilha para Importar Funcionários")
        btn_import.clicked.connect(self.import_planilha)
        import_layout.addWidget(btn_import, alignment=Qt.AlignmentFlag.AlignCenter)
        import_layout.addStretch()

        # Tab Ajuda
        help_tab = QWidget()
        help_layout = QVBoxLayout(help_tab)
        help_text = QTextEdit()
        help_text.setReadOnly(True)
        help_text.setHtml("""
<h1>Central de Ajuda - Sistema de RH</h1>
<p>Bem-vindo à central de ajuda do Sistema de RH desenvolvido pela LGF Systems. Todos os direitos reservados.</p>

<h2>Como usar o sistema:</h2>

<h3>Tab Funcionários/PJs:</h3>
<ul>
<li><b>Adicionar:</b> Clique em ➕ Adicionar Funcionário/PJ na toolbar (somente admins).</li>
<li><b>Editar/Excluir/Ver Foto/Detalhes:</b> Clique direito na linha da tabela ou duplo clique para detalhes.</li>
<li><b>Pesquisa:</b> Use o campo de busca para filtrar.</li>
<li><b>Filtros:</b> Selecione no combo box.</li>
<li><b>Expandir Colunas:</b> Clique no botão para expandir todas as colunas.</li>
</ul>

<h3>Tab Importar Planilha:</h3>
<ul>
<li> Apenas para funcionários. Selecione Excel com colunas apropriadas.</li>
</ul>

<h3>Gerenciar Usuários:</h3>
<ul>
<li>Clique em 👥 Gerenciar Usuários na toolbar (somente admins).</li>
</ul>

<h3>Relatório Excel:</h3>
<ul>
<li>Clique em 📊 para exportar dados com fotos.</li>
</ul>

<p>Para suporte, contate luhh312@gmail.com</p>
<p>Desenvolvido por LGF Systems. Todos os direitos reservados © 2023.</p>
""")
        help_layout.addWidget(help_text)

        self.tab_widget.addTab(func_tab, "Funcionários")
        self.tab_widget.addTab(pj_tab, "PJs")
        self.tab_widget.addTab(import_tab, "Importar Planilha")
        self.tab_widget.addTab(help_tab, "Ajuda")

        main_layout.addWidget(self.tab_widget)

        # Barra de status
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.showMessage(f"👤 Usuário: {self.username} | 🎯 Tipo: {self.role} | ✅ Sistema pronto | Desenvolvido por LGF Systems - Todos os direitos reservados")

        if self.role != 'admin':
            self.btn_adicionar_func.setEnabled(False)
            self.btn_adicionar_pj.setEnabled(False)

    def load_data(self):
        cursor.execute("SELECT * FROM funcionarios")
        funcionarios = cursor.fetchall()

        self.table_func.setRowCount(len(funcionarios))

        for row, func in enumerate(funcionarios, 0):
            for col, valor in enumerate(func[:17], 0):  # Apenas os primeiros 17 campos para a tabela
                if col == 1:  # Foto
                    photo_label = QLabel()
                    photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                    esticar = bool(func[17])
                    if valor and os.path.exists(valor):
                        pixmap = QPixmap(valor)
                        if not pixmap.isNull():
                            aspect_mode = Qt.AspectRatioMode.IgnoreAspectRatio if esticar else Qt.AspectRatioMode.KeepAspectRatio
                            pixmap = pixmap.scaled(80, 75, aspect_mode, Qt.TransformationMode.SmoothTransformation)
                            photo_label.setPixmap(pixmap)
                    else:
                        photo_label.setText("📷")
                    self.table_func.setCellWidget(row, col, photo_label)
                elif col in [4, 5, 15]:  # Data Admissão, Demissão, Base Férias
                    if valor:
                        try:
                            date = parse(valor)
                            item = QTableWidgetItem(date.strftime("%d/%m/%Y"))
                        except:
                            item = QTableWidgetItem(str(valor))
                    else:
                        item = QTableWidgetItem("ATIVO" if col == 5 else "")
                    self.table_func.setItem(row, col, item)
                elif col in [13, 14]:  # Salário, Vale Transporte
                    item = QTableWidgetItem(format_currency(valor) if valor else "")
                    self.table_func.setItem(row, col, item)
                elif col == 16:  # Férias Pendentes
                    item = QTableWidgetItem(format_number(valor) if valor else "")
                    self.table_func.setItem(row, col, item)
                else:
                    item = QTableWidgetItem(str(valor) if valor else "")
                    self.table_func.setItem(row, col, item)

            self.table_func.setRowHeight(row, 75)

        self.status_bar.showMessage(f"✅ Carregados {len(funcionarios)} funcionários | Desenvolvido por LGF Systems - Todos os direitos reservados")

    def load_data_pj(self):
        cursor.execute("SELECT * FROM pjs")
        pjs = cursor.fetchall()

        self.table_pj.setRowCount(len(pjs))

        for row, pj in enumerate(pjs, 0):
            dados_bancarios = f"{pj[10]} - {pj[11]} - {pj[12]}" if pj[10] else ""
            values = [pj[0], pj[1], pj[2], pj[3], pj[32], pj[4], pj[5], pj[6], pj[7], pj[8], dados_bancarios]
            for col, valor in enumerate(values, 0):
                if col == 1:  # Foto
                    photo_label = QLabel()
                    photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                    if valor and os.path.exists(valor):
                        pixmap = QPixmap(valor)
                        if not pixmap.isNull():
                            pixmap = pixmap.scaled(80, 75, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                            photo_label.setPixmap(pixmap)
                    else:
                        photo_label.setText("📷")
                    self.table_pj.setCellWidget(row, col, photo_label)
                else:
                    item = QTableWidgetItem(str(valor) if valor else "")
                    self.table_pj.setItem(row, col, item)

            self.table_pj.setRowHeight(row, 75)

    def check_aniversariantes(self):
        hoje = datetime.now()
        mes_atual = hoje.month
        cursor.execute("SELECT nome, data_nascimento FROM funcionarios WHERE data_nascimento IS NOT NULL")
        funcs = cursor.fetchall()
        aniversariantes = []
        for nome, data_nasc in funcs:
            if data_nasc:
                try:
                    data = parse(data_nasc)
                    if data.month == mes_atual:
                        aniversariantes.append(f"{nome} ({data.strftime('%d/%m')})")
                except:
                    pass
        if aniversariantes:
            msg = "🎉 Aniversariantes do mês:\n" + "\n".join(aniversariantes)
            QMessageBox.information(self, "Aniversariantes", msg)

    def filter_table_func(self):
        search_text = self.search_input_func.text().lower()
        filter_type = self.filter_combo_func.currentText()

        for row in range(self.table_func.rowCount()):
            show_row = True

            row_text = ""
            for col in range(self.table_func.columnCount()):
                item = self.table_func.item(row, col)
                if item:
                    row_text += item.text().lower() + " "
            if search_text and search_text not in row_text:
                show_row = False

            if show_row and filter_type != "Todos":
                if filter_type == "Com foto":
                    foto_widget = self.table_func.cellWidget(row, 1)
                    show_row = foto_widget.pixmap() is not None
                elif filter_type =="Sem foto":
                    foto_widget = self.table_func.cellWidget(row, 1)
                    show_row = foto_widget.pixmap() is None
                elif filter_type == "Ativos":
                    demissao_item = self.table_func.item(row, 5)
                    show_row = demissao_item.text() == "ATIVO"
                elif filter_type == "Demitidos":
                    demissao_item = self.table_func.item(row, 5)
                    show_row = demissao_item.text() != "ATIVO"

            self.table_func.setRowHidden(row, not show_row)

    def filter_table_pj(self):
        search_text = self.search_input_pj.text().lower()
        filter_type = self.filter_combo_pj.currentText()

        for row in range(self.table_pj.rowCount()):
            show_row = True

            row_text = ""
            for col in range(self.table_pj.columnCount()):
                item = self.table_pj.item(row, col)
                if item:
                    row_text += item.text().lower() + " "
            if search_text and search_text not in row_text:
                show_row = False

            if show_row and filter_type != "Todos":
                if filter_type == "Com foto":
                    foto_widget = self.table_pj.cellWidget(row, 1)
                    show_row = foto_widget.pixmap() is not None
                elif filter_type == "Sem foto":
                    foto_widget = self.table_pj.cellWidget(row, 1)
                    show_row = foto_widget.pixmap() is None

            self.table_pj.setRowHidden(row, not show_row)

    def show_context_menu_func(self, position):
        index = self.table_func.indexAt(position)
        row = index.row()
        if row < 0:
            return

        menu = QMenu(self)

        if self.role == 'admin':
            edit_action = menu.addAction("✏️ Editar")
            delete_action = menu.addAction("🗑️ Excluir")
            menu.addSeparator()

        view_photo_action = menu.addAction("🖼️ Ver Foto")
        menu.addSeparator()
        view_details_simplificado = menu.addAction("👁️ Ver Detalhes Simplificado")
        view_details_detalhado = menu.addAction("👁️ Ver Detalhes Detalhado")

        action = menu.exec(self.table_func.mapToGlobal(position))

        if self.role == 'admin':
            if action == edit_action:
                self.editar_funcionario()
            elif action == delete_action:
                self.excluir_funcionario()

        if action == view_photo_action:
            self.ver_foto_func()
        elif action == view_details_simplificado:
            self.ver_detalhes_func(simplificado=True)
        elif action == view_details_detalhado:
            self.ver_detalhes_func(simplificado=False)

    def show_context_menu_pj(self, position):
        index = self.table_pj.indexAt(position)
        row = index.row()
        if row < 0:
            return

        menu = QMenu(self)

        if self.role == 'admin':
            edit_action = menu.addAction("✏️ Editar")
            delete_action = menu.addAction("🗑️ Excluir")
            menu.addSeparator()

        view_photo_action = menu.addAction("🖼️ Ver Foto")
        menu.addSeparator()
        view_details_simplificado = menu.addAction("👁️ Ver Detalhes Simplificado")
        view_details_detalhado = menu.addAction("👁️ Ver Detalhes Detalhado")

        action = menu.exec(self.table_pj.mapToGlobal(position))

        if self.role == 'admin':
            if action == edit_action:
                self.editar_pj()
            elif action == delete_action:
                self.excluir_pj()

        if action == view_photo_action:
            self.ver_foto_pj()
        elif action == view_details_simplificado:
            self.ver_detalhes_pj(simplificado=True)
        elif action == view_details_detalhado:
            self.ver_detalhes_pj(simplificado=False)

    def adicionar_funcionario(self):
        if self.role != 'admin':
            return
        dialog = FuncionarioDialog(self)
        if dialog.exec():
            self.load_data()
            QMessageBox.information(self, "Sucesso", "✅ Funcionário adicionado com sucesso!")

    def adicionar_pj(self):
        if self.role != 'admin':
            return
        dialog = PJDialog(self)
        if dialog.exec():
            self.load_data_pj()
            QMessageBox.information(self, "Sucesso", "✅ PJ adicionado com sucesso!")

    def editar_funcionario(self):
        if self.role != 'admin':
            return
        row = self.table_func.currentRow()
        if row >= 0:
            id_item = self.table_func.item(row, 0)
            if id_item:
                id_func = int(id_item.text())
                cursor.execute("SELECT * FROM funcionarios WHERE id=?", (id_func,))
                data = cursor.fetchone()
                dialog = FuncionarioDialog(self, data)
                if dialog.exec():
                    self.load_data()
                    QMessageBox.information(self, "Sucesso", "✅ Funcionário atualizado com sucesso!")
        else:
            QMessageBox.warning(self, "Aviso", "⚠️ Selecione um funcionário para editar.")

    def editar_pj(self):
        if self.role != 'admin':
            return
        row = self.table_pj.currentRow()
        if row >= 0:
            id_item = self.table_pj.item(row, 0)
            if id_item:
                id_pj = int(id_item.text())
                cursor.execute("SELECT * FROM pjs WHERE id=?", (id_pj,))
                data = cursor.fetchone()
                dialog = PJDialog(self, data)
                if dialog.exec():
                    self.load_data_pj()
                    QMessageBox.information(self, "Sucesso", "✅ PJ atualizado com sucesso!")
        else:
            QMessageBox.warning(self, "Aviso", "⚠️ Selecione um PJ para editar.")

    def excluir_funcionario(self):
        if self.role != 'admin':
            return
        row = self.table_func.currentRow()
        if row >= 0:
            id_item = self.table_func.item(row, 0)
            nome_item = self.table_func.item(row, 3)
            if id_item and nome_item:
                reply = QMessageBox.question(
                    self, "Confirmação",
                    f"🗑️ Tem certeza que deseja excluir o funcionário:\n\n{nome_item.text()}?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
                )
                if reply == QMessageBox.StandardButton.Yes:
                    cursor.execute("DELETE FROM funcionarios WHERE id=?", (int(id_item.text()),))
                    conn.commit()
                    self.load_data()
                    QMessageBox.information(self, "Sucesso", "✅ Funcionário excluído com sucesso!")
        else:
            QMessageBox.warning(self, "Aviso", "⚠️ Selecione um funcionário para excluir.")

    def excluir_pj(self):
        if self.role != 'admin':
            return
        row = self.table_pj.currentRow()
        if row >= 0:
            id_item = self.table_pj.item(row, 0)
            nome_item = self.table_pj.item(row, 3)
            if id_item and nome_item:
                reply = QMessageBox.question(
                    self, "Confirmação",
                    f"🗑️ Tem certeza que deseja excluir o PJ:\n\n{nome_item.text()}?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
                )
                if reply == QMessageBox.StandardButton.Yes:
                    cursor.execute("DELETE FROM pjs WHERE id=?", (int(id_item.text()),))
                    conn.commit()
                    self.load_data_pj()
                    QMessageBox.information(self, "Sucesso", "✅ PJ excluído com sucesso!")
        else:
            QMessageBox.warning(self, "Aviso", "⚠️ Selecione um PJ para excluir.")

    def expand_columns_func(self):
        for col in range(self.table_func.columnCount()):
            self.table_func.resizeColumnToContents(col)

    def expand_columns_pj(self):
        for col in range(self.table_pj.columnCount()):
            self.table_pj.resizeColumnToContents(col)

    def ver_detalhes_func(self, index=None, simplificado=False):
        row = self.table_func.currentRow() if index is None else index.row()
        if row >= 0:
            id_item = self.table_func.item(row, 0)
            if id_item:
                id_func = int(id_item.text())
                cursor.execute("SELECT * FROM funcionarios WHERE id=?", (id_func,))
                func = cursor.fetchone()
                if func:
                    dialog = QDialog(self)
                    dialog.setWindowTitle("Detalhes do Funcionário - Simplificado" if simplificado else "Detalhes do Funcionário - Detalhado")
                    dialog.resize(800, 1200)
                    dialog.setStyleSheet(self.styleSheet())
                    layout = QVBoxLayout(dialog)

                    # Área de scroll
                    scroll = QScrollArea()
                    scroll.setWidgetResizable(True)
                    content = QWidget()
                    main_layout = QVBoxLayout(content)

                    # Grupo da Foto
                    photo_group = QGroupBox("FOTO DO FUNCIONÁRIO")
                    photo_layout = QVBoxLayout(photo_group)

                    photo_label = QLabel()
                    photo_label.setFixedSize(200, 200)
                    photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                    if func[1] and os.path.exists(func[1]):
                        pixmap = QPixmap(func[1])
                        if not pixmap.isNull():
                            pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                            photo_label.setPixmap(pixmap)
                    else:
                        photo_label.setText("🖼️ Foto não disponível")
                    photo_layout.addWidget(photo_label)
                    main_layout.addWidget(photo_group)

                    if simplificado:
                        # Single text for simplified
                        text = QTextEdit()
                        text.setReadOnly(True)
                        html = "<b>Informações Básicas:</b><br><br>"
                        html += f"👤 Nome: {func[3] if func[3] else ''}<br>"
                        html += f"🏢 Empresa: {func[2] if func[2] else ''}<br>"
                        html += f"💼 Cargo: {func[6] if func[6] else ''}<br>"
                        html += f"🗂️ Setor: {func[7] if func[7] else ''}<br>"
                        html += f"🔧 Função: {func[8] if func[8] else ''}<br>"
                        html += f"📊 Status: {func[10] if func[10] else ''}<br>"
                        html += f"📞 Telefone Contato: {func[18] if func[18] else ''}<br>"
                        html += f"✉️ E-mail: {func[26] if func[26] else ''}<br>"
                        text.setHtml(html)
                        main_layout.addWidget(text)
                    else:
                        # Tab widget for detailed
                        tab_widget = QTabWidget()
                        tab_widget.setStyleSheet(self.tab_widget.styleSheet())

                        # Tab Informações Pessoais
                        personal_tab = QWidget()
                        personal_layout = QVBoxLayout(personal_tab)
                        personal_text = QTextEdit()
                        personal_text.setReadOnly(True)
                        html = "<b>Informações Pessoais:</b><br>"
                        html += f"👤 Nome: {func[3] if func[3] else ''}<br>"
                        html += f"📅 Data Nascimento: {parse(func[27]).strftime('%d/%m/%Y') if func[27] else ''}<br>"
                        html += f"👨‍👩‍👧 Dependentes: {func[28] if func[28] else ''}<br>"
                        html += f"🌍 Local Nascimento: {func[29] if func[29] else ''}<br>"
                        html += f"🇧🇷 País: {func[30] if func[30] else ''}<br>"
                        html += f"💍 Estado Civil: {func[31] if func[31] else ''}<br>"
                        html += f"👩 Nome Mãe: {func[32] if func[32] else ''}<br>"
                        html += f"👨 Nome Pai: {func[33] if func[33] else ''}<br>"
                        html += f"🆔 RG: {func[34] if func[34] else ''}<br>"
                        html += f"📅 Data Emissão RG: {parse(func[35]).strftime('%d/%m/%Y') if func[35] else ''}<br>"
                        html += f"🏛️ Órgão Emissão RG: {func[36] if func[36] else ''}<br>"
                        html += f"🆔 CPF: {func[37] if func[37] else ''}<br>"
                        html += f"🗳️ Título Eleitor: {func[38] if func[38] else ''}<br>"
                        html += f"🗳️ Zona Eleitor: {func[39] if func[39] else ''}<br>"
                        html += f"🗳️ Seção Eleitor: {func[40] if func[40] else ''}<br>"
                        html += f"🎨 Cor: {func[45] if func[45] else ''}<br>"
                        html += f"⚧ Sexo: {func[46] if func[46] else ''}<br>"
                        html += f"🎓 Grau Instrução: {func[47] if func[47] else ''}<br>"
                        html += f"🪖 Reservista: {func[52] if func[52] else ''}<br>"
                        html += f"🆔 PIS/NIS: {func[53] if func[53] else ''}<br>"
                        html += f"♿ Possui Deficiência: {'Sim' if func[59] else 'Não'}<br>"
                        html += f"📝 Observações: {func[61] if func[61] else ''}<br>"
                        personal_text.setHtml(html)
                        personal_layout.addWidget(personal_text)
                        tab_widget.addTab(personal_tab, "Informações Pessoais")

                        # Tab Informações Profissionais
                        prof_tab = QWidget()
                        prof_layout = QVBoxLayout(prof_tab)
                        prof_text = QTextEdit()
                        prof_text.setReadOnly(True)
                        html = "<b>Informações Profissionais:</b><br>"
                        html += f"🏢 Empresa: {func[2] if func[2] else ''}<br>"
                        html += f"📅 Data Admissão: {parse(func[4]).strftime('%d/%m/%Y') if func[4] else ''}<br>"
                        html += f"📅 Data Demissão: {parse(func[5]).strftime('%d/%m/%Y') if func[5] else ''}<br>"
                        html += f"💼 Cargo: {func[6] if func[6] else ''}<br>"
                        html += f"🔢 Número do CBO: {func[48] if func[48] else ''}<br>"
                        html += f"🗂️ Setor: {func[7] if func[7] else ''}<br>"
                        html += f"🔧 Função: {func[8] if func[8] else ''}<br>"
                        html += f"📂 Subsetor: {func[9] if func[9] else ''}<br>"
                        html += f"📊 Status: {func[10] if func[10] else ''}<br>"
                        html += f"🌐 Área: {func[11] if func[11] else ''}<br>"
                        html += f"⏰ Horário: {func[12] if func[12] else ''}<br>"
                        html += f"💰 Salário: {format_currency(func[13]) if func[13] else ''}<br>"
                        html += f"🚍 Vale Transporte: {format_currency(func[14]) if func[14] else ''}<br>"
                        html += f"🏖️ Data Base Férias: {parse(func[15]).strftime('%d/%m/%Y') if func[15] else ''}<br>"
                        html += f"🏖️ Férias Pendentes: {func[16] if func[16] else ''}<br>"
                        prof_text.setHtml(html)
                        prof_layout.addWidget(prof_text)
                        tab_widget.addTab(prof_tab, "Informações Profissionais")

                        # Tab Endereço e Contato
                        contact_tab = QWidget()
                        contact_layout = QVBoxLayout(contact_tab)
                        contact_text = QTextEdit()
                        contact_text.setReadOnly(True)
                        html = "<b>Endereço e Contato:</b><br>"
                        html += f"📞 Telefone Contato: {func[18] if func[18] else ''}<br>"
                        html += f"🚨 Telefone Emergência: {func[19] if func[19] else ''}<br>"
                        html += f"🏠 Rua: {func[20] if func[20] else ''}<br>"
                        html += f"🔢 Número: {func[21] if func[21] else ''}<br>"
                        html += f"🏘️ Bairro: {func[22] if func[22] else ''}<br>"
                        html += f"🏙️ Cidade: {func[23] if func[23] else ''}<br>"
                        html += f"🇧🇷 Estado: {func[24] if func[24] else ''}<br>"
                        html += f"📫 CEP: {func[25] if func[25] else ''}<br>"
                        html += f"✉️ E-mail: {func[26] if func[26] else ''}<br>"
                        contact_text.setHtml(html)
                        contact_layout.addWidget(contact_text)
                        tab_widget.addTab(contact_tab, "Endereço e Contato")

                        # Tab Documentos
                        doc_tab = QWidget()
                        doc_layout = QVBoxLayout(doc_tab)
                        doc_text = QTextEdit()
                        doc_text.setReadOnly(True)
                        html = "<b>Documentos:</b><br>"
                        html += f"📔 Num Carteira Trabalho: {func[41] if func[41] else ''}<br>"
                        html += f"🔢 Série Carteira Trabalho: {func[42] if func[42] else ''}<br>"
                        html += f"📅 Data Expedição CTPS: {parse(func[43]).strftime('%d/%m/%Y') if func[43] else ''}<br>"
                        html += f"🇧🇷 UF CTPS: {func[44] if func[44] else ''}<br>"
                        html += f"🚗 Num CNH: {func[62] if func[62] else ''}<br>"
                        if func[64]:
                            html += f"📄 {func[64]}: <br>"
                        doc_text.setHtml(html)
                        doc_layout.addWidget(doc_text)

                        # Buttons for documents
                        documentos = {
                            "RG Arquivo": func[54],
                            "CPF Arquivo": func[55],
                            "Título Eleitor Arquivo": func[56],
                            "Reservista Arquivo": func[57],
                            "PIS/NIS Arquivo": func[58],
                            "CNH Arquivo": func[63],
                            "Outro Documento Arquivo": func[65]
                        }
                        for label, path in documentos.items():
                            if path:
                                btn = QPushButton(f"Abrir {label.replace(' Arquivo', '')}")
                                btn.clicked.connect(lambda _, p=path: self.open_document(p))
                                doc_layout.addWidget(btn)
                        tab_widget.addTab(doc_tab, "Documentos")

                        # Tab Dados Bancários
                        bank_tab = QWidget()
                        bank_layout = QVBoxLayout(bank_tab)
                        bank_text = QTextEdit()
                        bank_text.setReadOnly(True)
                        html = "<b>Dados Bancários:</b><br>"
                        html += f"🏦 Banco Número: {func[49] if func[49] else ''}<br>"
                        html += f"🏦 Agência: {func[50] if func[50] else ''}<br>"
                        html += f"🏦 Conta Corrente: {func[51] if func[51] else ''}<br>"
                        html += f"🔑 PIX: {func[60] if func[60] else ''}<br>"
                        bank_text.setHtml(html)
                        bank_layout.addWidget(bank_text)
                        tab_widget.addTab(bank_tab, "Dados Bancários")

                        main_layout.addWidget(tab_widget)

                    scroll.setWidget(content)
                    layout.addWidget(scroll)

                    dialog.exec()

    def ver_detalhes_pj(self, index=None, simplificado=False):
        row = self.table_pj.currentRow() if index is None else index.row()
        if row >= 0:
            id_item = self.table_pj.item(row, 0)
            if id_item:
                id_pj = int(id_item.text())
                cursor.execute("SELECT * FROM pjs WHERE id=?", (id_pj,))
                pj = cursor.fetchone()
                if pj:
                    dialog = QDialog(self)
                    dialog.setWindowTitle("Detalhes do PJ - Simplificado" if simplificado else "Detalhes do PJ - Detalhado")
                    dialog.resize(800, 1200)
                    dialog.setStyleSheet(self.styleSheet())
                    layout = QVBoxLayout(dialog)

                    # Área de scroll
                    scroll = QScrollArea()
                    scroll.setWidgetResizable(True)
                    content = QWidget()
                    main_layout = QVBoxLayout(content)

                    # Grupo da Foto
                    photo_group = QGroupBox("FOTO DO RESPONSÁVEL")
                    photo_layout = QVBoxLayout(photo_group)

                    photo_label = QLabel()
                    photo_label.setFixedSize(200, 200)
                    photo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                    if pj[1] and os.path.exists(pj[1]):
                        pixmap = QPixmap(pj[1])
                        if not pixmap.isNull():
                            pixmap = pixmap.scaled(200, 200, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                            photo_label.setPixmap(pixmap)
                    else:
                        photo_label.setText("🖼️ Foto não disponível")
                    photo_layout.addWidget(photo_label)
                    main_layout.addWidget(photo_group)

                    if simplificado:
                        # Single text for simplified
                        text = QTextEdit()
                        text.setReadOnly(True)
                        html = "<b>Informações Básicas:</b><br>"
                        html += f"👤 Nome Responsável: {pj[3] if pj[3] else ''}<br>"
                        html += f"🏢 Nome Empresa: {pj[4] if pj[4] else ''}<br>"
                        html += f"🆔 CNPJ: {pj[6] if pj[6] else ''}<br>"
                        html += f"🗂️ Departamento: {pj[9] if pj[9] else ''}<br>"
                        html += f"📞 Telefone Contato: {pj[19] if pj[19] else ''}<br>"
                        html += f"✉️ E-mail: {pj[21] if pj[21] else ''}<br>"
                        text.setHtml(html)
                        main_layout.addWidget(text)
                    else:
                        # Tab widget for detailed
                        tab_widget = QTabWidget()
                        tab_widget.setStyleSheet(self.tab_widget.styleSheet())

                        # Tab Informações Pessoais
                        personal_tab = QWidget()
                        personal_layout = QVBoxLayout(personal_tab)
                        personal_text = QTextEdit()
                        personal_text.setReadOnly(True)
                        html = "<b>Informações Pessoais:</b><br>"
                        html += f"🔢 Código no Metrics: {pj[2] if pj[2] else ''}<br>"
                        html += f"👤 Nome Responsável: {pj[3] if pj[3] else ''}<br>"
                        html += f"📅 Data Nascimento: {parse(pj[22]).strftime('%d/%m/%Y') if pj[22] else ''}<br>"
                        html += f"👨‍👩‍👧 Dependentes: {pj[23] if pj[23] else ''}<br>"
                        html += f"🌍 Local Nascimento: {pj[24] if pj[24] else ''}<br>"
                        html += f"🇧🇷 País: {pj[25] if pj[25] else ''}<br>"
                        html += f"💍 Estado Civil: {pj[26] if pj[26] else ''}<br>"
                        html += f"👩 Nome Mãe: {pj[27] if pj[27] else ''}<br>"
                        html += f"👨 Nome Pai: {pj[28] if pj[28] else ''}<br>"
                        html += f"🆔 RG: {pj[29] if pj[29] else ''}<br>"
                        html += f"📅 Data Emissão RG: {parse(pj[30]).strftime('%d/%m/%Y') if pj[30] else ''}<br>"
                        html += f"🏛️ Órgão Emissão RG: {pj[31] if pj[31] else ''}<br>"
                        html += f"🆔 CPF: {pj[32] if pj[32] else ''}<br>"
                        html += f"🗳️ Título Eleitor: {pj[33] if pj[33] else ''}<br>"
                        html += f"🗳️ Zona Eleitor: {pj[34] if pj[34] else ''}<br>"
                        html += f"🗳️ Seção Eleitor: {pj[35] if pj[35] else ''}<br>"
                        html += f"🎨 Cor: {pj[36] if pj[36] else ''}<br>"
                        html += f"⚧ Sexo: {pj[37] if pj[37] else ''}<br>"
                        html += f"🎓 Grau Instrução: {pj[38] if pj[38] else ''}<br>"
                        html += f"🪖 Reservista: {pj[39] if pj[39] else ''}<br>"
                        html += f"🆔 PIS/NIS: {pj[40] if pj[40] else ''}<br>"
                        html += f"♿ Possui Deficiência: {'Sim' if pj[48] else 'Não'}<br>"
                        html += f"📝 Observações: {pj[50] if pj[50] else ''}<br>"
                        personal_text.setHtml(html)
                        personal_layout.addWidget(personal_text)
                        tab_widget.addTab(personal_tab, "Informações Pessoais")

                        # Tab Informações Profissionais
                        prof_tab = QWidget()
                        prof_layout = QVBoxLayout(prof_tab)
                        prof_text = QTextEdit()
                        prof_text.setReadOnly(True)
                        html = "<b>Informações Profissionais:</b><br>"
                        html += f"🏢 Nome Empresa: {pj[4] if pj[4] else ''}<br>"
                        html += f"📅 Ano Abertura: {pj[5] if pj[5] else ''}<br>"
                        html += f"🆔 CNPJ: {pj[6] if pj[6] else ''}<br>"
                        html += f"🆔 I.E: {pj[7] if pj[7] else ''}<br>"
                        html += f"🇧🇷 Simples Nacional: {pj[8] if pj[8] else ''}<br>"
                        html += f"🗂️ Departamento: {pj[9] if pj[9] else ''}<br>"
                        prof_text.setHtml(html)
                        prof_layout.addWidget(prof_text)
                        tab_widget.addTab(prof_tab, "Informações Profissionais")

                        # Tab Endereço e Contato
                        contact_tab = QWidget()
                        contact_layout = QVBoxLayout(contact_tab)
                        contact_text = QTextEdit()
                        contact_text.setReadOnly(True)
                        html = "<b>Endereço e Contato:</b><br>"
                        html += f"📞 Telefone Contato: {pj[19] if pj[19] else ''}<br>"
                        html += f"🚨 Telefone Emergência: {pj[20] if pj[20] else ''}<br>"
                        html += f"🏠 Rua: {pj[13] if pj[13] else ''}<br>"
                        html += f"🔢 Número: {pj[14] if pj[14] else ''}<br>"
                        html += f"🏘️ Bairro: {pj[15] if pj[15] else ''}<br>"
                        html += f"🏙️ Cidade: {pj[16] if pj[16] else ''}<br>"
                        html += f"🇧🇷 Estado: {pj[17] if pj[17] else ''}<br>"
                        html += f"📫 CEP: {pj[18] if pj[18] else ''}<br>"
                        html += f"✉️ E-mail: {pj[21] if pj[21] else ''}<br>"
                        contact_text.setHtml(html)
                        contact_layout.addWidget(contact_text)
                        tab_widget.addTab(contact_tab, "Endereço e Contato")

                        # Tab Dados Bancários
                        bank_tab = QWidget()
                        bank_layout = QVBoxLayout(bank_tab)
                        bank_text = QTextEdit()
                        bank_text.setReadOnly(True)
                        html = "<b>Dados Bancários:</b><br>"
                        html += f"🏦 Banco Número: {pj[10] if pj[10] else ''}<br>"
                        html += f"🏦 Agência: {pj[11] if pj[11] else ''}<br>"
                        html += f"🏦 Conta Corrente: {pj[12] if pj[12] else ''}<br>"
                        html += f"🔑 PIX: {pj[49] if pj[49] else ''}<br>"
                        bank_text.setHtml(html)
                        bank_layout.addWidget(bank_text)
                        tab_widget.addTab(bank_tab, "Dados Bancários")

                        # Tab Documentos
                        doc_tab = QWidget()
                        doc_layout = QVBoxLayout(doc_tab)
                        doc_text = QTextEdit()
                        doc_text.setReadOnly(True)
                        html = "<b>Documentos:</b><br>"
                        html += f"🚗 Num CNH: {pj[51] if pj[51] else ''}<br>"
                        if pj[53]:
                            html += f"📄 {pj[53]}: <br>"
                        doc_text.setHtml(html)
                        doc_layout.addWidget(doc_text)

                        # Buttons for documents
                        documentos = {
                            "RG Arquivo": pj[41],
                            "CPF Arquivo": pj[42],
                            "CNPJ Arquivo": pj[43],
                            "I.E Arquivo": pj[44],
                            "Título Eleitor Arquivo": pj[45],
                            "Reservista Arquivo": pj[46],
                            "PIS/NIS Arquivo": pj[47],
                            "CNH Arquivo": pj[52],
                            "Outro Documento Arquivo": pj[54]
                        }
                        for label, path in documentos.items():
                            if path:
                                btn = QPushButton(f"Abrir {label.replace(' Arquivo', '')}")
                                btn.clicked.connect(lambda _, p=path: self.open_document(p))
                                doc_layout.addWidget(btn)
                        tab_widget.addTab(doc_tab, "Documentos")

                        main_layout.addWidget(tab_widget)

                    scroll.setWidget(content)
                    layout.addWidget(scroll)

                    dialog.exec()

    def open_document(self, path):
        if path and os.path.exists(path):
            if path.lower().endswith('.pdf'):
                os.startfile(path)
            else:
                dialog = PhotoDialog(path, self)
                dialog.exec()

    def ver_foto_func(self):
        row = self.table_func.currentRow()
        if row >= 0:
            id_item = self.table_func.item(row, 0)
            if id_item:
                cursor.execute("SELECT foto FROM funcionarios WHERE id=?", (int(id_item.text()),))
                result = cursor.fetchone()
                if result and result[0]:
                    dialog = PhotoDialog(result[0], self)
                    dialog.exec()
                else:
                    QMessageBox.information(self, "Informação", "📷 Este funcionário não possui foto.")

    def ver_foto_pj(self):
        row = self.table_pj.currentRow()
        if row >= 0:
            id_item = self.table_pj.item(row, 0)
            if id_item:
                cursor.execute("SELECT foto FROM pjs WHERE id=?", (int(id_item.text()),))
                result = cursor.fetchone()
                if result and result[0]:
                    dialog = PhotoDialog(result[0], self)
                    dialog.exec()
                else:
                    QMessageBox.information(self, "Informação", "📷 Este PJ não possui foto.")

    def gerenciar_usuarios(self):
        if self.role != 'admin':
            QMessageBox.warning(self, "Acesso Negado", "Apenas administradores podem gerenciar usuários.")
            return
        dialog = UsuariosManager(self)
        dialog.exec()

    def gerar_relatorio_excel(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Salvar Relatório Funcionários", "", "Excel (*.xlsx)")
        if file_path:
            wb = openpyxl.Workbook()
            ws = wb.active
            headers = [self.table_func.horizontalHeaderItem(i).text() for i in range(self.table_func.columnCount())]
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)

            cursor.execute("SELECT * FROM funcionarios")
            rows = cursor.fetchall()
            for r, row in enumerate(rows, 2):
                for c, value in enumerate(row[:17], 1):
                    if c == 2 and value and os.path.exists(value):
                        img = OpenpyxlImage(value)
                        ws.add_image(img, f'B{r}')
                    else:
                        ws.cell(row=r, column=c, value=value)

            wb.save(file_path)
            QMessageBox.information(self, "Sucesso", "Relatório gerado com sucesso!")

    def gerar_relatorio_pj_excel(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Salvar Relatório PJs", "", "Excel (*.xlsx)")
        if file_path:
            wb = openpyxl.Workbook()
            ws = wb.active
            headers = [self.table_pj.horizontalHeaderItem(i).text() for i in range(self.table_pj.columnCount())]
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)

            cursor.execute("SELECT * FROM pjs")
            rows = cursor.fetchall()
            for r, row in enumerate(rows, 2):
                dados_bancarios = f"{row[10]} - {row[11]} - {row[12]}" if row[10] else ""
                values = [row[0], row[1], row[2], row[3], row[32], row[4], row[5], row[6], row[7], row[8], dados_bancarios]
                for c, value in enumerate(values, 1):
                    if c == 2 and value and os.path.exists(value):
                        img = OpenpyxlImage(value)
                        ws.add_image(img, f'B{r}')
                    else:
                        ws.cell(row=r, column=c, value=value)

            wb.save(file_path)
            QMessageBox.information(self, "Sucesso", "Relatório gerado com sucesso!")

    def import_planilha(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "Selecionar Planilha", "", "Excel (*.xlsx *.xls)")
        if file_path:
            try:
                df = pd.read_excel(file_path)
                required_cols = ['Foto', 'Nome', 'Salário', 'Empresa', 'Data Admissão', 'Data Demissão', 'Função', 'Cargo', 'Setor', 'Subsetor', 'Área', 'Horário', 'Vale Transporte', 'Status', 'Data Base Férias', 'Férias Pendentes']
                if not all(col in df.columns for col in required_cols):
                    raise ValueError("A planilha não contém todas as colunas necessárias: " + ", ".join(required_cols))
                for _, row in df.iterrows():
                    foto = row['Foto'] if pd.notna(row['Foto']) else None
                    if foto and os.path.exists(foto):
                        filename = f"foto_import_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(foto)}"
                        final_photo_path = os.path.join('fotos_funcionarios', filename)
                        shutil.copy2(foto, final_photo_path)
                        foto = final_photo_path
                    empresa = row['Empresa'] if pd.notna(row['Empresa']) else None
                    nome = row['Nome'] if pd.notna(row['Nome']) else None
                    data_admissao = format_date(row['Data Admissão'])
                    data_demissao = format_date(row['Data Demissão'])
                    cargo = row['Cargo'] if pd.notna(row['Cargo']) else None
                    setor = row['Setor'] if pd.notna(row['Setor']) else None
                    funcao = row['Função'] if pd.notna(row['Função']) else None
                    subsetor = row['Subsetor'] if pd.notna(row['Subsetor']) else None
                    status = row['Status'] if pd.notna(row['Status']) else None
                    area = row['Área'] if pd.notna(row['Área']) else None
                    horario = row['Horário'] if pd.notna(row['Horário']) else None
                    salario = clean_currency(row['Salário'])
                    vale_transporte = clean_currency(row['Vale Transporte'])
                    data_base_ferias = format_date(row['Data Base Férias'])
                    ferias_pendentes = str(row['Férias Pendentes']) if pd.notna(row['Férias Pendentes']) else ''
                    dados = [foto, empresa, nome, data_admissao, data_demissao, cargo, setor, funcao, subsetor, status, area, horario, salario, vale_transporte, data_base_ferias, ferias_pendentes]
                    cursor.execute('''
                        INSERT INTO funcionarios (foto, empresa, nome, data_admissao, data_demissao, cargo, setor, funcao, subsetor, status, area, horario, salario, vale_transporte, data_base_ferias, ferias_pendentes)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', dados)
                conn.commit()
                self.load_data()
                QMessageBox.information(self, "Sucesso", "Dados importados com sucesso!")
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Erro ao importar: {str(e)}")

def main():
    app = QApplication(sys.argv)
    login = LoginDialog()
    if login.exec() == QDialog.DialogCode.Accepted:
        window = RHSystem(login.username_text, login.role)
        window.show()
        sys.exit(app.exec())


if __name__ == "__main__":
    main()
