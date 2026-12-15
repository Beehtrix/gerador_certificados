"""Widgets da barra lateral de recursos globais / lista de cursos e palestras e diálogos de criação."""

from typing import Any, Callable, Dict, List, Optional

from PySide6.QtCore import QRect, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from gui.widgets.controls import repolish_widget
from gui.widgets.drop_zone import DropZoneWidget


class _DialogNovoEventoBase(QDialog):
    """Diálogo modal reutilizável para informar o nome ao criar um novo curso ou palestra."""

    def __init__(
        self,
        titulo_janela: str,
        prompt_texto: str,
        placeholder: str,
        dica_vazio: str,
        texto_botao: str,
        parent=None,
    ):
        super().__init__(parent)
        self._dica_vazio = dica_vazio
        self.setWindowTitle(titulo_janela)
        self.setMinimumWidth(420)
        self._construir_ui(prompt_texto, placeholder, texto_botao)

    def _construir_ui(self, prompt_texto: str, placeholder: str, texto_botao: str) -> None:
        v = QVBoxLayout(self)
        v.setSpacing(10)

        lbl_prompt = QLabel(prompt_texto)
        lbl_prompt.setWordWrap(True)
        v.addWidget(lbl_prompt)

        self.txt_nome = QLineEdit()
        self.txt_nome.setPlaceholderText(placeholder)
        v.addWidget(self.txt_nome)

        self.lbl_dica = QLabel(self._dica_vazio)
        self.lbl_dica.setProperty("class", "MutedText")
        v.addWidget(self.lbl_dica)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.btn_criar = box.button(QDialogButtonBox.StandardButton.Ok)
        self.btn_criar.setText(texto_botao)
        self.btn_criar.setObjectName("PrimaryButton")
        self.btn_criar.setEnabled(False)
        box.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        v.addWidget(box)

        self.txt_nome.textChanged.connect(self._ao_digitar_nome)
        self.txt_nome.setFocus()

    def _ao_digitar_nome(self, raw: str) -> None:
        limpo_ini = raw.replace("\r", " ").replace("\n", " ").lstrip()
        if limpo_ini != raw:
            self.txt_nome.setText(limpo_ini)
            return
        valido = bool(limpo_ini.strip())
        self.btn_criar.setEnabled(valido)
        self.lbl_dica.setText("" if valido else self._dica_vazio)

    def _obter_nome_normalizado(self) -> str:
        return " ".join(self.txt_nome.text().split())


class DialogNovoCurso(_DialogNovoEventoBase):
    """Diálogo modal para informar o nome oficial ao criar um novo curso."""

    def __init__(self, parent=None):
        super().__init__(
            titulo_janela="Novo Curso — ANM",
            prompt_texto="Digite o nome oficial do curso (como aparecerá no certificado):",
            placeholder="Ex: Gestão Estratégica e Integridade na ANM",
            dica_vazio="Preencha o nome do curso para habilitar a criação.",
            texto_botao="Criar Curso",
            parent=parent,
        )

    def obter_nome_curso(self) -> str:
        """Retorna o nome do curso normalizado sem espaços duplicados."""
        return self._obter_nome_normalizado()


class DialogNovaPalestra(_DialogNovoEventoBase):
    """Diálogo modal para informar o nome ao criar uma nova palestra."""

    def __init__(self, parent=None):
        super().__init__(
            titulo_janela="Nova Palestra — ANM",
            prompt_texto="Digite o nome da palestra (como aparecerá no relatório de desempenho):",
            placeholder="Ex: Palestra — Boas Práticas em Segurança de Barragens",
            dica_vazio="Preencha o nome da palestra para habilitar a criação.",
            texto_botao="Criar Palestra",
            parent=parent,
        )

    def obter_nome_palestra(self) -> str:
        """Retorna o nome da palestra normalizado sem espaços duplicados."""
        return self._obter_nome_normalizado()


class SidebarCursosWidget(QFrame):
    """Barra lateral fixa contendo recursos globais compartilhados e listas filtráveis de cursos e palestras."""

    servidores_selecionados = Signal(list)
    modelo_selecionado = Signal(list)
    modo_alterado = Signal(str)
    novo_curso_solicitado = Signal()
    excluir_curso_solicitado = Signal()
    busca_alterada = Signal(str)
    curso_selecionado = Signal(object, object)
    nova_palestra_solicitada = Signal()
    excluir_palestra_solicitada = Signal()
    busca_palestra_alterada = Signal(str)
    palestra_selecionada = Signal(object, object)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("SidebarPanel")
        self.setFixedWidth(300)
        self._modo_atual: str = "curso"
        self._ultimo_status_globais: Optional[Dict[str, Any]] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        lbl_globais = QLabel("RECURSOS GLOBAIS (ANM)")
        lbl_globais.setObjectName("SidebarSectionTitle")
        layout.addWidget(lbl_globais)

        self.drop_servidores = DropZoneWidget(
            titulo="Lista de Servidores (.xlsx)",
            extensoes=(".xlsx", ".xls"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_servidores.arquivos_selecionados.connect(self.servidores_selecionados.emit)
        layout.addWidget(self.drop_servidores)

        self.drop_modelo = DropZoneWidget(
            titulo="Modelo de Certificado (.pptx)",
            extensoes=(".pptx", ".pptm"),
            dica="Arraste ou clique para cadastrar",
            multiplos=False,
            compacto=True,
        )
        self.drop_modelo.arquivos_selecionados.connect(self.modelo_selecionado.emit)
        layout.addWidget(self.drop_modelo)

        separador = QFrame()
        separador.setFrameShape(QFrame.Shape.HLine)
        separador.setStyleSheet("color: #D6DEE8;")
        layout.addWidget(separador)

        # Seletor segmentado: Cursos vs Palestras
        seg_bar = QFrame()
        seg_bar.setObjectName("SidebarSegmentBar")
        seg_layout = QHBoxLayout(seg_bar)
        seg_layout.setContentsMargins(3, 3, 3, 3)
        seg_layout.setSpacing(4)

        self.btn_aba_cursos = QPushButton("Cursos (0)")
        self.btn_aba_cursos.setObjectName("SidebarSegmentBtn")
        self.btn_aba_cursos.setProperty("ativo", "true")
        self.btn_aba_cursos.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_aba_cursos.clicked.connect(lambda: self.definir_modo("curso", emitir=True))

        self.btn_aba_palestras = QPushButton("Palestras (0)")
        self.btn_aba_palestras.setObjectName("SidebarSegmentBtn")
        self.btn_aba_palestras.setProperty("ativo", "false")
        self.btn_aba_palestras.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_aba_palestras.clicked.connect(lambda: self.definir_modo("palestra", emitir=True))

        seg_layout.addWidget(self.btn_aba_cursos, 1)
        seg_layout.addWidget(self.btn_aba_palestras, 1)
        layout.addWidget(seg_bar)

        self.stack_listas = QStackedWidget()

        # Página 0: Cursos
        pag_cursos = QWidget()
        v_cursos = QVBoxLayout(pag_cursos)
        v_cursos.setContentsMargins(0, 0, 0, 0)
        v_cursos.setSpacing(8)

        topo_cursos = QHBoxLayout()
        lbl_cursos = QLabel("MEUS CURSOS")
        lbl_cursos.setObjectName("SidebarSectionTitle")
        self.btn_novo_curso = QPushButton("+ Novo Curso")
        self.btn_novo_curso.setObjectName("PrimaryButton")
        self.btn_novo_curso.clicked.connect(self.novo_curso_solicitado.emit)
        topo_cursos.addWidget(lbl_cursos, 1)
        topo_cursos.addWidget(self.btn_novo_curso)
        v_cursos.addLayout(topo_cursos)

        self.txt_busca_curso = QLineEdit()
        self.txt_busca_curso.setPlaceholderText("Filtrar cursos pelo nome...")
        self.txt_busca_curso.textChanged.connect(self.busca_alterada.emit)
        v_cursos.addWidget(self.txt_busca_curso)

        self.lista_cursos = QListWidget()
        self.lista_cursos.setObjectName("CourseList")
        self.lista_cursos.setWordWrap(True)
        self.lista_cursos.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.lista_cursos.setSpacing(2)
        self.lista_cursos.currentItemChanged.connect(self.curso_selecionado.emit)
        v_cursos.addWidget(self.lista_cursos, 1)

        self.btn_excluir_curso = QPushButton("Excluir curso selecionado")
        self.btn_excluir_curso.setObjectName("DangerButton")
        self.btn_excluir_curso.setEnabled(False)
        self.btn_excluir_curso.clicked.connect(self.excluir_curso_solicitado.emit)
        v_cursos.addWidget(self.btn_excluir_curso)

        # Página 1: Palestras
        pag_palestras = QWidget()
        v_pal = QVBoxLayout(pag_palestras)
        v_pal.setContentsMargins(0, 0, 0, 0)
        v_pal.setSpacing(8)

        topo_pal = QHBoxLayout()
        lbl_pal = QLabel("MINHAS PALESTRAS")
        lbl_pal.setObjectName("SidebarSectionTitle")
        self.btn_nova_palestra = QPushButton("+ Nova Palestra")
        self.btn_nova_palestra.setObjectName("PrimaryButton")
        self.btn_nova_palestra.clicked.connect(self.nova_palestra_solicitada.emit)
        topo_pal.addWidget(lbl_pal, 1)
        topo_pal.addWidget(self.btn_nova_palestra)
        v_pal.addLayout(topo_pal)

        self.txt_busca_palestra = QLineEdit()
        self.txt_busca_palestra.setPlaceholderText("Filtrar palestras pelo nome...")
        self.txt_busca_palestra.textChanged.connect(self.busca_palestra_alterada.emit)
        v_pal.addWidget(self.txt_busca_palestra)

        self.lista_palestras = QListWidget()
        self.lista_palestras.setObjectName("CourseList")
        self.lista_palestras.setWordWrap(True)
        self.lista_palestras.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.lista_palestras.setSpacing(2)
        self.lista_palestras.currentItemChanged.connect(self.palestra_selecionada.emit)
        v_pal.addWidget(self.lista_palestras, 1)

        self.btn_excluir_palestra = QPushButton("Excluir palestra selecionada")
        self.btn_excluir_palestra.setObjectName("DangerButton")
        self.btn_excluir_palestra.setEnabled(False)
        self.btn_excluir_palestra.clicked.connect(self.excluir_palestra_solicitada.emit)
        v_pal.addWidget(self.btn_excluir_palestra)

        self.stack_listas.addWidget(pag_cursos)
        self.stack_listas.addWidget(pag_palestras)
        layout.addWidget(self.stack_listas, 1)

    def modo_atual(self) -> str:
        return self._modo_atual

    def definir_modo(self, modo: str, emitir: bool = True) -> None:
        """Alterna a sidebar entre a seção de Cursos e a seção de Palestras."""
        alvo = "palestra" if modo == "palestra" else "curso"
        mudou = alvo != self._modo_atual
        self._modo_atual = alvo

        self.btn_aba_cursos.setProperty("ativo", "true" if alvo == "curso" else "false")
        self.btn_aba_palestras.setProperty("ativo", "true" if alvo == "palestra" else "false")
        repolish_widget(self.btn_aba_cursos)
        repolish_widget(self.btn_aba_palestras)

        self.stack_listas.setCurrentIndex(1 if alvo == "palestra" else 0)
        self.drop_modelo.setVisible(alvo == "curso")

        if self._ultimo_status_globais is not None:
            self.atualizar_recursos_globais(self._ultimo_status_globais)
        elif alvo == "palestra" and self.drop_servidores.property("state") != "loaded":
            self.drop_servidores.definir_opcional("Opcional para palestras (enriquece UORG)")
        elif alvo == "curso" and self.drop_servidores.property("state") != "loaded":
            self.drop_servidores.definir_pendente("Pendente: arraste servidores (.xlsx)")

        if emitir and mudou:
            self.modo_alterado.emit(alvo)

    def atualizar_contagens_abas(self, qtd_cursos: int, qtd_palestras: int) -> None:
        self.btn_aba_cursos.setText(f"Cursos ({qtd_cursos})")
        self.btn_aba_palestras.setText(f"Palestras ({qtd_palestras})")

    def atualizar_recursos_globais(self, status: Dict[str, Any]) -> None:
        """Atualiza os cartões de status de servidores e modelo global."""
        self._ultimo_status_globais = dict(status)
        if status["servidores_disponivel"]:
            self.drop_servidores.definir_carregado(f"Ativo: {status['servidores_nome']}")
        elif self._modo_atual == "palestra":
            self.drop_servidores.definir_opcional("Opcional para palestras (enriquece UORG)")
        else:
            self.drop_servidores.definir_pendente("Pendente: arraste servidores (.xlsx)")

        if status["modelo_disponivel"]:
            self.drop_modelo.definir_carregado(f"Ativo: {status['modelo_nome']}")
        else:
            self.drop_modelo.definir_pendente("Pendente: arraste modelo (.pptx/.pptm)")

    @staticmethod
    def formatar_texto_item_curso(c: Dict[str, Any]) -> str:
        """Formata rótulo multi-linha do curso para exibição na lista lateral."""
        if c.get("qtd_certificados", 0) > 0:
            badge = f"{c['qtd_certificados']} PDF(s)"
        elif c.get("tem_relatorio"):
            badge = "Relatório OK"
        elif c.get("qtd_presencas", 0) > 0:
            badge = f"{c['qtd_presencas']} lista(s)"
        else:
            badge = "Novo"

        periodo = f" • {c['data_inicio']}" if c.get("data_inicio") else ""
        return f"{c['nome_do_curso']}\n[{badge}]{periodo}"

    @staticmethod
    def formatar_texto_item_palestra(p: Dict[str, Any]) -> str:
        """Formata rótulo multi-linha da palestra para exibição na lista lateral."""
        if p.get("tem_relatorio"):
            badge = "Relatório OK"
        elif p.get("qtd_presencas", 0) > 0:
            badge = "Lista carregada"
        else:
            badge = "Nova"

        periodo = f" • {p['data_inicio']}" if p.get("data_inicio") else ""
        return f"{p['nome_do_curso']}\n[{badge}]{periodo}"

    @staticmethod
    def _popular_lista_widget(
        list_widget: QListWidget,
        itens: List[Dict[str, Any]],
        format_fn: Callable[[Dict[str, Any]], str],
        texto: str = "",
        id_alvo: Optional[str] = None,
    ) -> Optional[QListWidgetItem]:
        termo = (texto or "").strip().lower()
        list_widget.blockSignals(True)
        list_widget.clear()

        item_para_selecionar: Optional[QListWidgetItem] = None
        fm = list_widget.fontMetrics()
        larg_util = max(180, (list_widget.viewport().width() or 256) - 24)
        for item_dict in itens:
            if termo and termo not in item_dict["nome_do_curso"].lower():
                continue
            texto_item = format_fn(item_dict)
            item = QListWidgetItem(texto_item)
            rect_txt = fm.boundingRect(QRect(0, 0, larg_util, 0), Qt.TextFlag.TextWordWrap, texto_item)
            item.setSizeHint(QSize(larg_util, max(50, rect_txt.height() + 18)))
            item.setData(Qt.ItemDataRole.UserRole, item_dict["id_curso"])
            list_widget.addItem(item)
            if id_alvo and item_dict["id_curso"] == id_alvo:
                item_para_selecionar = item

        list_widget.blockSignals(False)
        return item_para_selecionar

    def popular_lista(
        self,
        cursos: List[Dict[str, Any]],
        texto: str = "",
        id_alvo: Optional[str] = None,
    ) -> Optional[QListWidgetItem]:
        """Repovoa a QListWidget de cursos aplicando filtro textual e retorna o item correspondente a `id_alvo`."""
        return self._popular_lista_widget(
            self.lista_cursos,
            cursos,
            self.formatar_texto_item_curso,
            texto=texto,
            id_alvo=id_alvo,
        )

    def popular_lista_palestras(
        self,
        palestras: List[Dict[str, Any]],
        texto: str = "",
        id_alvo: Optional[str] = None,
    ) -> Optional[QListWidgetItem]:
        """Repovoa a QListWidget de palestras aplicando filtro textual e retorna o item correspondente a `id_alvo`."""
        return self._popular_lista_widget(
            self.lista_palestras,
            palestras,
            self.formatar_texto_item_palestra,
            texto=texto,
            id_alvo=id_alvo,
        )
