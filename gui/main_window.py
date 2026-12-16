"""
Janela principal do Gerador de Certificados ANM (DIVCAM / SGP).
Contém o cabeçalho institucional, a sidebar fixa (Recursos Globais + Lista de Cursos)
e a área central com o fluxo em 5 abas.
"""

from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import garantir_estrutura_raiz, obter_caminho_app_config
from core.config import (
    TIPO_EVENTO_CURSO,
    TIPO_EVENTO_PALESTRA,
    CursoConfig,
    carregar_app_config,
    salvar_app_config,
)
from core.cursos_repo import (
    criar_curso,
    criar_palestra,
    definir_modelo_global,
    definir_servidores_global,
    excluir_curso,
    excluir_palestra,
    listar_cursos,
    listar_palestras,
    obter_curso,
    obter_status_recursos_globais,
    salvar_curso,
    verificar_desatualizacao_certificados,
    verificar_desatualizacao_relatorio,
)
from core.diagnostico import (
    RelatorioDiagnosticoAmbiente,
    verificar_ambiente_completo,
    verificar_recursos_sistema,
)
from gui.controllers.diagnostico_controller import DiagnosticoController
from gui.tabs.tab_arquivos import TabArquivosWidget
from gui.tabs.tab_certificados import TabCertificadosWidget
from gui.tabs.tab_config import TabConfigWidget
from gui.tabs.tab_emails import TabEmailsWidget
from gui.tabs.tab_relatorio import TabRelatorioWidget
from gui.widgets.controls import repolish_widget
from gui.widgets.log_panel import LogPanelWidget
from gui.widgets.sidebar_cursos import DialogNovaPalestra, DialogNovoCurso, SidebarCursosWidget
from gui.workers import BaseTaskWorker


class MainWindow(QMainWindow):
    """Janela principal do aplicativo desktop ANM DIVCAM/SGP."""

    def __init__(
        self,
        raiz_dados: Optional[Union[str, Path]] = None,
        auto_verificar_com: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self.raiz_dados = garantir_estrutura_raiz(raiz_dados)
        self.curso_atual_id: Optional[str] = None
        self.curso_atual_pasta: Optional[Path] = None
        self.curso_atual_cfg: Optional[CursoConfig] = None
        self._cursos_cache: List[Dict[str, Any]] = []
        self._palestras_cache: List[Dict[str, Any]] = []
        self._modo_sidebar: str = TIPO_EVENTO_CURSO
        self._ultimo_curso_sel_id: Optional[str] = None
        self._ultima_palestra_sel_id: Optional[str] = None
        self._worker_ativo: Optional[BaseTaskWorker] = None
        self._aba_anterior_idx: int = 0
        self.relatorio_ambiente: Optional[RelatorioDiagnosticoAmbiente] = None

        self.setWindowTitle("Gerador de Certificados — ANM (DIVCAM / SGP)")
        self.resize(1220, 780)
        self.setMinimumSize(1040, 680)

        self._construir_ui()

        self._diag_controller = DiagnosticoController(
            parent_window=self,
            btn_status_ambiente=self.btn_status_ambiente,
            raiz_dados_getter=lambda: self.raiz_dados,
            pasta_curso_getter=lambda: self.curso_atual_pasta,
            on_relatorio_aplicado=self._notificar_abas_diagnostico,
            on_log=self.log_panel.registrar_log,
            verificar_completo_fn=lambda **kw: verificar_ambiente_completo(**kw),
            verificar_recursos_fn=lambda **kw: verificar_recursos_sistema(**kw),
            auto_verificar_com=auto_verificar_com,
            pausar_monitor_fn=lambda: self._worker_ativo is not None and self._worker_ativo.isRunning(),
        )

        self._atualizar_recursos_globais()
        self._carregar_lista_cursos(selecionar_ultimo=True)
        self._diag_controller.agendar_diagnostico_inicial(250)

    # ------------------------------------------------------------------
    # CONSTRUÇÃO DA INTERFACE
    # ------------------------------------------------------------------
    def _construir_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)

        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        root_layout.addWidget(self._criar_header())

        corpo = QHBoxLayout()
        corpo.setContentsMargins(0, 0, 0, 0)
        corpo.setSpacing(0)

        self.sidebar = self._criar_sidebar()
        corpo.addWidget(self.sidebar)
        corpo.addWidget(self._criar_area_conteudo(), 1)

        root_layout.addLayout(corpo, 1)

    def _criar_header(self) -> QFrame:
        header = QFrame()
        header.setObjectName("HeaderBar")
        header.setFixedHeight(62)

        layout = QHBoxLayout(header)
        layout.setContentsMargins(18, 8, 18, 8)

        titulos = QVBoxLayout()
        titulos.setSpacing(1)
        lbl_titulo = QLabel("Gerador de Certificados — ANM")
        lbl_titulo.setObjectName("HeaderTitle")
        lbl_sub = QLabel("DIVCAM • Divisão de Capacitação e Movimentação  |  SGP — Superintendência de Gestão de Pessoas")
        lbl_sub.setObjectName("HeaderSubtitle")
        titulos.addWidget(lbl_titulo)
        titulos.addWidget(lbl_sub)

        self.btn_status_ambiente = QPushButton("Ambiente: verificando...")
        self.btn_status_ambiente.setObjectName("EnvStatusButton")
        self.btn_status_ambiente.setProperty("nivel", "CARREGANDO")
        self.btn_status_ambiente.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_status_ambiente.setToolTip(
            "Clique para verificar Microsoft PowerPoint, Outlook Clássico, conta logada e permissões."
        )
        self.btn_status_ambiente.clicked.connect(self.abrir_diagnostico_ambiente)

        layout.addLayout(titulos, 1)
        layout.addWidget(self.btn_status_ambiente, 0, Qt.AlignmentFlag.AlignVCenter)
        return header

    def _criar_sidebar(self) -> SidebarCursosWidget:
        sidebar = SidebarCursosWidget()
        sidebar.servidores_selecionados.connect(self._ao_definir_servidores_global)
        sidebar.modelo_selecionado.connect(self._ao_definir_modelo_global)
        sidebar.modo_alterado.connect(self._ao_alternar_modo_sidebar)
        sidebar.novo_curso_solicitado.connect(self.acao_novo_curso)
        sidebar.excluir_curso_solicitado.connect(self.acao_excluir_curso)
        sidebar.busca_alterada.connect(self._filtrar_lista_cursos)
        sidebar.curso_selecionado.connect(self._ao_selecionar_item_curso)
        sidebar.nova_palestra_solicitada.connect(self.acao_nova_palestra)
        sidebar.excluir_palestra_solicitada.connect(self.acao_excluir_palestra)
        sidebar.busca_palestra_alterada.connect(self._filtrar_lista_palestras)
        sidebar.palestra_selecionada.connect(self._ao_selecionar_item_palestra)

        # Preserva atributos diretos na MainWindow para contratos de testes e smoke test
        self.drop_servidores = sidebar.drop_servidores
        self.drop_modelo = sidebar.drop_modelo
        self.btn_novo_curso = sidebar.btn_novo_curso
        self.txt_busca_curso = sidebar.txt_busca_curso
        self.lista_cursos = sidebar.lista_cursos
        self.btn_excluir_curso = sidebar.btn_excluir_curso
        self.btn_nova_palestra = sidebar.btn_nova_palestra
        self.txt_busca_palestra = sidebar.txt_busca_palestra
        self.lista_palestras = sidebar.lista_palestras
        self.btn_excluir_palestra = sidebar.btn_excluir_palestra
        return sidebar

    def _criar_area_conteudo(self) -> QWidget:
        container = QWidget()
        layout = QVBoxLayout(container)
        layout.setContentsMargins(16, 14, 16, 12)
        layout.setSpacing(10)

        self.log_panel = LogPanelWidget()
        self.log_panel.cancelar_solicitado.connect(self._solicitar_cancelamento_worker)

        self.stack_conteudo = QStackedWidget()
        self.pagina_vazia = self._criar_pagina_vazia()
        self.pagina_curso = self._criar_pagina_curso()

        self.stack_conteudo.addWidget(self.pagina_vazia)
        self.stack_conteudo.addWidget(self.pagina_curso)

        layout.addWidget(self.stack_conteudo, 1)
        layout.addWidget(self.log_panel)
        return container

    def _criar_pagina_vazia(self) -> QWidget:
        pag = QWidget()
        layout = QVBoxLayout(pag)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(10)

        card = QFrame()
        card.setProperty("class", "Card")
        card.setMaximumWidth(520)
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(24, 24, 24, 24)
        card_layout.setSpacing(10)

        self.lbl_vazia_titulo = QLabel("Bem-vindo ao Gerador de Certificados ANM")
        self.lbl_vazia_titulo.setProperty("class", "SectionHeader")
        self.lbl_vazia_titulo.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.lbl_vazia_desc = QLabel(
            "1. Na barra lateral à esquerda, verifique se a Lista de Servidores (.xlsx) e o Modelo (.pptx) estão cadastrados.\n"
            "2. Clique em \"+ Novo Curso\" para criar um treinamento ou selecione um curso existente na lista."
        )
        self.lbl_vazia_desc.setWordWrap(True)
        self.lbl_vazia_desc.setProperty("class", "MutedText")

        self.btn_vazia_acao = QPushButton("+ Criar Primeiro Curso")
        self.btn_vazia_acao.setObjectName("PrimaryButton")
        self.btn_vazia_acao.clicked.connect(self._ao_clicar_acao_pagina_vazia)

        card_layout.addWidget(self.lbl_vazia_titulo)
        card_layout.addWidget(self.lbl_vazia_desc)
        card_layout.addWidget(self.btn_vazia_acao)
        layout.addWidget(card)
        return pag

    def _ao_clicar_acao_pagina_vazia(self) -> None:
        if self._modo_sidebar == TIPO_EVENTO_PALESTRA:
            self.acao_nova_palestra()
        else:
            self.acao_novo_curso()

    def _atualizar_pagina_vazia(self, modo: str) -> None:
        if modo == TIPO_EVENTO_PALESTRA:
            self.lbl_vazia_titulo.setText("Nenhuma palestra selecionada")
            self.lbl_vazia_desc.setText(
                "1. Na barra lateral à esquerda, a Lista de Servidores (.xlsx) é opcional (usada para enriquecer a UORG).\n"
                "2. Clique em \"+ Nova Palestra\" para criar uma palestra ou selecione uma existente na lista."
            )
            self.btn_vazia_acao.setText("+ Criar Primeira Palestra")
        else:
            self.lbl_vazia_titulo.setText("Bem-vindo ao Gerador de Certificados ANM")
            self.lbl_vazia_desc.setText(
                "1. Na barra lateral à esquerda, verifique se a Lista de Servidores (.xlsx) e o Modelo (.pptx) estão cadastrados.\n"
                "2. Clique em \"+ Novo Curso\" para criar um treinamento ou selecione um curso existente na lista."
            )
            self.btn_vazia_acao.setText("+ Criar Primeiro Curso")

    def _criar_pagina_curso(self) -> QWidget:
        pag = QWidget()
        layout = QVBoxLayout(pag)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)

        cab_card = QFrame()
        cab_card.setProperty("class", "Card")
        cab_layout = QHBoxLayout(cab_card)
        cab_layout.setContentsMargins(14, 10, 14, 10)

        info_box = QVBoxLayout()
        info_box.setSpacing(2)
        self.lbl_curso_titulo = QLabel("Curso")
        self.lbl_curso_titulo.setStyleSheet("font-size: 12pt; font-weight: 700; color: #071D41;")
        self.lbl_curso_meta = QLabel("")
        self.lbl_curso_meta.setProperty("class", "MutedText")
        info_box.addWidget(self.lbl_curso_titulo)
        info_box.addWidget(self.lbl_curso_meta)

        self.lbl_curso_status_badge = QLabel("")
        self.lbl_curso_status_badge.setObjectName("CourseStatusBadge")
        self.lbl_curso_status_badge.setVisible(False)

        cab_layout.addLayout(info_box, 1)
        cab_layout.addWidget(self.lbl_curso_status_badge, 0, Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(cab_card)

        self.tabs = QTabWidget()
        self.tab_arquivos = TabArquivosWidget()
        self.tab_arquivos.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_arquivos.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_arquivos.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(1))

        self.tab_config = TabConfigWidget(raiz_dados=self.raiz_dados)
        self.tab_config.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_config.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_config.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(2))

        self.tab_relatorio = TabRelatorioWidget(self._executar_worker, self.raiz_dados)
        self.tab_relatorio.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_relatorio.relatorio_atualizado.connect(self._ao_relatorio_atualizado)
        self.tab_relatorio.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_relatorio.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(3))

        self.tab_certificados = TabCertificadosWidget(self._executar_worker, self.raiz_dados)
        self.tab_certificados.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_certificados.ir_para_relatorio_solicitado.connect(lambda: self.tabs.setCurrentIndex(2))
        self.tab_certificados.certificados_atualizados.connect(self._ao_certificados_atualizados)
        self.tab_certificados.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_certificados.avancar_solicitado.connect(lambda: self.tabs.setCurrentIndex(4))
        self.tab_certificados.solicitar_teste_ambiente.connect(self._executar_diagnostico_solicitado)
        self.tab_certificados.solicitar_diagnostico_ambiente.connect(self.abrir_diagnostico_ambiente)

        self.tab_emails = TabEmailsWidget(self._executar_worker)
        self.tab_emails.curso_atualizado.connect(self._ao_curso_modificado_na_aba)
        self.tab_emails.log_solicitado.connect(self.log_panel.registrar_log)
        self.tab_emails.solicitar_teste_ambiente.connect(self._executar_diagnostico_solicitado)
        self.tab_emails.solicitar_diagnostico_ambiente.connect(self.abrir_diagnostico_ambiente)

        self.tabs.addTab(self.tab_arquivos, "1. Arquivos e Horários")
        self.tabs.addTab(self.tab_config, "2. Dados e Critérios")
        self.tabs.addTab(self.tab_relatorio, "3. Relatório e Justificativas")
        self.tabs.addTab(self.tab_certificados, "4. Certificados")
        self.tabs.addTab(self.tab_emails, "5. Envio de E-mails")
        self.tabs.currentChanged.connect(self._ao_trocar_aba)

        layout.addWidget(self.tabs, 1)
        return pag

    # ------------------------------------------------------------------
    # RECURSOS GLOBAIS
    # ------------------------------------------------------------------
    def _atualizar_recursos_globais(self) -> None:
        status = obter_status_recursos_globais(raiz=self.raiz_dados)
        self.sidebar.atualizar_recursos_globais(status)

    def _aplicar_recurso_global(self, caminhos: List[str], aplicar_fn, label_log: str, titulo_erro: str) -> None:
        if not caminhos:
            return
        try:
            aplicar_fn(caminhos[0], raiz=self.raiz_dados)
            self._atualizar_recursos_globais()
            if self.curso_atual_pasta is not None:
                self.tab_relatorio.atualizar_visao_relatorio()
                if self.curso_atual_cfg is None or not self.curso_atual_cfg.eh_palestra:
                    self.tab_certificados.atualizar_dados()
                self._atualizar_cabecalho_curso()
            self.log_panel.registrar_log("sucesso", f"{label_log}: {Path(caminhos[0]).name}")
        except Exception as exc:
            QMessageBox.warning(self, titulo_erro, str(exc))

    def _ao_definir_servidores_global(self, caminhos: List[str]) -> None:
        self._aplicar_recurso_global(
            caminhos, definir_servidores_global, "Lista global de servidores atualizada", "Erro ao importar servidores"
        )

    def _ao_definir_modelo_global(self, caminhos: List[str]) -> None:
        self._aplicar_recurso_global(
            caminhos, definir_modelo_global, "Modelo global de certificado atualizado", "Erro ao importar modelo"
        )

    # ------------------------------------------------------------------
    # GESTÃO DE CURSOS, PALESTRAS E NAVEGAÇÃO ENTRE ABAS
    # ------------------------------------------------------------------
    def _atualizar_caches_eventos(self) -> None:
        self._cursos_cache = listar_cursos(raiz=self.raiz_dados)
        self._palestras_cache = listar_palestras(raiz=self.raiz_dados)
        self.sidebar.atualizar_contagens_abas(len(self._cursos_cache), len(self._palestras_cache))

    def _aplicar_modo_abas(self, eh_palestra: bool) -> None:
        """Alterna o QTabWidget central entre fluxo de 5 abas (Curso) e 3 abas (Palestra)."""
        self.tabs.blockSignals(True)
        try:
            if eh_palestra:
                if self.tabs.currentIndex() >= 3:
                    self.tabs.setCurrentIndex(0)
                while self.tabs.count() > 3:
                    self.tabs.removeTab(self.tabs.count() - 1)
                self.tabs.setTabText(0, "1. Arquivos")
                self.tabs.setTabText(1, "2. Configurações")
                self.tabs.setTabText(2, "3. Relatório de Desempenho")
            else:
                if self.tabs.count() < 5:
                    self.tabs.addTab(self.tab_certificados, "4. Certificados")
                    self.tabs.addTab(self.tab_emails, "5. Envio de E-mails")
                self.tabs.setTabText(0, "1. Arquivos e Horários")
                self.tabs.setTabText(1, "2. Dados e Critérios")
                self.tabs.setTabText(2, "3. Relatório e Justificativas")
                self.tabs.setTabText(3, "4. Certificados")
                self.tabs.setTabText(4, "5. Envio de E-mails")
        finally:
            self.tabs.blockSignals(False)

        modo_alvo = TIPO_EVENTO_PALESTRA if eh_palestra else TIPO_EVENTO_CURSO
        self._modo_sidebar = modo_alvo
        self.sidebar.definir_modo(modo_alvo, emitir=False)
        self._atualizar_pagina_vazia(modo_alvo)

    def _ao_alternar_modo_sidebar(self, modo: str) -> None:
        self._salvar_tab_config_se_pendente(exibir_alerta_erro=False)
        self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        self._modo_sidebar = TIPO_EVENTO_PALESTRA if modo == TIPO_EVENTO_PALESTRA else TIPO_EVENTO_CURSO
        self._atualizar_pagina_vazia(self._modo_sidebar)

        if self._modo_sidebar == TIPO_EVENTO_PALESTRA:
            self._filtrar_lista_palestras(
                self.txt_busca_palestra.text(),
                id_selecionar=self._ultima_palestra_sel_id,
                forcar_selecao_primeiro=True,
            )
        else:
            self._filtrar_lista_cursos(
                self.txt_busca_curso.text(),
                id_selecionar=self._ultimo_curso_sel_id,
                forcar_selecao_primeiro=True,
            )

    def _carregar_lista_cursos(
        self,
        selecionar_ultimo: bool = False,
        id_preferido: Optional[str] = None,
        modo_preferido: Optional[str] = None,
    ) -> None:
        self._atualizar_caches_eventos()
        alvo_id = id_preferido
        modo_alvo = modo_preferido
        if not alvo_id and selecionar_ultimo:
            app_cfg = carregar_app_config(obter_caminho_app_config(self.raiz_dados))
            alvo_id = app_cfg.ultimo_curso_id or None
            if not modo_alvo:
                if alvo_id and any(p.get("id_curso") == alvo_id for p in self._palestras_cache):
                    modo_alvo = TIPO_EVENTO_PALESTRA
                elif alvo_id and any(c.get("id_curso") == alvo_id for c in self._cursos_cache):
                    modo_alvo = TIPO_EVENTO_CURSO
                elif app_cfg.ultimo_tipo_evento == TIPO_EVENTO_PALESTRA and self._palestras_cache and not self._cursos_cache:
                    modo_alvo = TIPO_EVENTO_PALESTRA
                else:
                    modo_alvo = TIPO_EVENTO_CURSO

        if not modo_alvo:
            modo_alvo = self._modo_sidebar

        self._modo_sidebar = modo_alvo
        self.sidebar.definir_modo(modo_alvo, emitir=False)
        self._atualizar_pagina_vazia(modo_alvo)

        if modo_alvo == TIPO_EVENTO_PALESTRA:
            self._filtrar_lista_palestras(self.txt_busca_palestra.text(), id_selecionar=alvo_id, forcar_selecao_primeiro=True)
            self.sidebar.popular_lista(self._cursos_cache, texto=self.txt_busca_curso.text(), id_alvo=self._ultimo_curso_sel_id)
        else:
            self._filtrar_lista_cursos(self.txt_busca_curso.text(), id_selecionar=alvo_id, forcar_selecao_primeiro=True)
            self.sidebar.popular_lista_palestras(self._palestras_cache, texto=self.txt_busca_palestra.text(), id_alvo=self._ultima_palestra_sel_id)

    def _filtrar_lista_cursos(
        self,
        texto: str = "",
        id_selecionar: Optional[str] = None,
        forcar_selecao_primeiro: bool = False,
    ) -> None:
        id_curso_alvo = id_selecionar or (
            self.curso_atual_id
            if (self.curso_atual_cfg is None or not self.curso_atual_cfg.eh_palestra)
            else self._ultimo_curso_sel_id
        )
        item_para_selecionar = self.sidebar.popular_lista(
            self._cursos_cache,
            texto=texto,
            id_alvo=id_curso_alvo,
        )

        if self._modo_sidebar != TIPO_EVENTO_CURSO:
            return

        if item_para_selecionar is not None:
            self.lista_cursos.setCurrentItem(item_para_selecionar)
            self._carregar_curso_na_tela(item_para_selecionar.data(Qt.ItemDataRole.UserRole))
        elif self.lista_cursos.count() > 0 and (self.curso_atual_id is None or forcar_selecao_primeiro):
            primeiro = self.lista_cursos.item(0)
            self.lista_cursos.setCurrentItem(primeiro)
            self._carregar_curso_na_tela(primeiro.data(Qt.ItemDataRole.UserRole))
        elif self.lista_cursos.count() == 0:
            self._limpar_selecao_curso()

    def _filtrar_lista_palestras(
        self,
        texto: str = "",
        id_selecionar: Optional[str] = None,
        forcar_selecao_primeiro: bool = False,
    ) -> None:
        id_pal_alvo = id_selecionar or (
            self.curso_atual_id
            if (self.curso_atual_cfg is not None and self.curso_atual_cfg.eh_palestra)
            else self._ultima_palestra_sel_id
        )
        item_para_selecionar = self.sidebar.popular_lista_palestras(
            self._palestras_cache,
            texto=texto,
            id_alvo=id_pal_alvo,
        )

        if self._modo_sidebar != TIPO_EVENTO_PALESTRA:
            return

        if item_para_selecionar is not None:
            self.lista_palestras.setCurrentItem(item_para_selecionar)
            self._carregar_curso_na_tela(item_para_selecionar.data(Qt.ItemDataRole.UserRole))
        elif self.lista_palestras.count() > 0 and (self.curso_atual_id is None or forcar_selecao_primeiro):
            primeiro = self.lista_palestras.item(0)
            self.lista_palestras.setCurrentItem(primeiro)
            self._carregar_curso_na_tela(primeiro.data(Qt.ItemDataRole.UserRole))
        elif self.lista_palestras.count() == 0:
            self._limpar_selecao_curso()

    def _ao_selecionar_item_curso(self, atual: Optional[QListWidgetItem], _anterior: Optional[QListWidgetItem]) -> None:
        if atual is None:
            if self._modo_sidebar == TIPO_EVENTO_CURSO:
                self._limpar_selecao_curso()
            return
        self._carregar_curso_na_tela(atual.data(Qt.ItemDataRole.UserRole))

    def _ao_selecionar_item_palestra(self, atual: Optional[QListWidgetItem], _anterior: Optional[QListWidgetItem]) -> None:
        if atual is None:
            if self._modo_sidebar == TIPO_EVENTO_PALESTRA:
                self._limpar_selecao_curso()
            return
        self._carregar_curso_na_tela(atual.data(Qt.ItemDataRole.UserRole))

    def _limpar_selecao_curso(self) -> None:
        self.curso_atual_id = None
        self.curso_atual_pasta = None
        self.curso_atual_cfg = None
        self.btn_excluir_curso.setEnabled(False)
        self.btn_excluir_palestra.setEnabled(False)
        for aba in (self.tab_arquivos, self.tab_config, self.tab_relatorio, self.tab_certificados, self.tab_emails):
            aba._pasta_curso = None
            aba._cfg = None
        self._atualizar_pagina_vazia(self._modo_sidebar)
        self.stack_conteudo.setCurrentWidget(self.pagina_vazia)

    def _salvar_tab_config_se_pendente(self, exibir_alerta_erro: bool = False) -> bool:
        if self.curso_atual_pasta is None or not self.tab_config.tem_alteracoes_nao_salvas():
            return True
        return self.tab_config.salvar_configuracoes(exibir_alerta_erro=exibir_alerta_erro)

    def _salvar_tab_emails_se_pendente(self, exibir_alerta_erro: bool = False) -> bool:
        if self.curso_atual_pasta is None or not self.tab_emails.tem_alteracoes_nao_salvas():
            return True
        return self.tab_emails.salvar_mensagem_email(exibir_alerta_erro=exibir_alerta_erro)

    def _ao_trocar_aba(self, novo_idx: int) -> None:
        """Garante salvamento automático de alterações pendentes nas abas editáveis antes de trocar."""
        anterior = self._aba_anterior_idx
        if anterior == 1 and novo_idx != 1:
            exigir_valido = novo_idx >= 2
            if not self._salvar_tab_config_se_pendente(exibir_alerta_erro=exigir_valido):
                if exigir_valido:
                    self.tabs.blockSignals(True)
                    self.tabs.setCurrentIndex(1)
                    self.tabs.blockSignals(False)
                    self._aba_anterior_idx = 1
                    return
        elif anterior == 4 and novo_idx != 4:
            self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)

        self._aba_anterior_idx = novo_idx
        if self.curso_atual_pasta is not None:
            if novo_idx == 2:
                self.tab_relatorio.atualizar_visao_relatorio()
                self._atualizar_cabecalho_curso()
            elif novo_idx == 3:
                self.tab_certificados.atualizar_dados()
                self._atualizar_cabecalho_curso()
        if novo_idx in (3, 4):
            self.executar_diagnostico_ambiente(testar_com=False, assincrono=False)

    def _carregar_curso_na_tela(self, id_curso: str) -> None:
        if self.curso_atual_id and self.curso_atual_id != id_curso:
            self._salvar_tab_config_se_pendente(exibir_alerta_erro=False)
            self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        try:
            pasta, cfg = obter_curso(id_curso, raiz=self.raiz_dados)
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao abrir curso", str(exc))
            self._limpar_selecao_curso()
            return

        self.curso_atual_id = id_curso
        self.curso_atual_pasta = pasta
        self.curso_atual_cfg = cfg
        if cfg.eh_palestra:
            self._ultima_palestra_sel_id = id_curso
        else:
            self._ultimo_curso_sel_id = id_curso

        self.btn_excluir_curso.setEnabled(not cfg.eh_palestra)
        self.btn_excluir_palestra.setEnabled(cfg.eh_palestra)

        app_cfg_path = obter_caminho_app_config(self.raiz_dados)
        app_cfg = carregar_app_config(app_cfg_path)
        if app_cfg.ultimo_curso_id != id_curso or app_cfg.ultimo_tipo_evento != cfg.tipo_evento:
            app_cfg.ultimo_curso_id = id_curso
            app_cfg.ultimo_tipo_evento = cfg.tipo_evento
            salvar_app_config(app_cfg_path, app_cfg)

        self._aplicar_modo_abas(cfg.eh_palestra)
        for aba in (self.tab_arquivos, self.tab_config, self.tab_relatorio):
            aba.carregar_curso(pasta, cfg)
        if cfg.eh_palestra:
            for aba in (self.tab_certificados, self.tab_emails):
                aba._pasta_curso = None
                aba._cfg = None
        else:
            for aba in (self.tab_certificados, self.tab_emails):
                aba.carregar_curso(pasta, cfg)
        self._atualizar_cabecalho_curso()
        self._aba_anterior_idx = self.tabs.currentIndex()
        self.stack_conteudo.setCurrentWidget(self.pagina_curso)

    def _ao_curso_modificado_na_aba(self, cfg_atualizado: CursoConfig) -> None:
        """Sincroniza cabeçalho, abas irmãs e badges da sidebar após edição em uma aba."""
        if self.curso_atual_pasta is None:
            return
        sender = self.sender()
        preservado = False
        if sender is not self.tab_config and self.tab_config._pasta_curso == self.curso_atual_pasta:
            if self.tab_config.preservar_campos_nao_csv_em(cfg_atualizado):
                preservado = True
        if not cfg_atualizado.eh_palestra and sender is not self.tab_emails and self.tab_emails._pasta_curso == self.curso_atual_pasta:
            if self.tab_emails.preservar_campos_email_em(cfg_atualizado):
                preservado = True
        if preservado:
            salvar_curso(self.curso_atual_pasta, cfg_atualizado)

        self.curso_atual_cfg = cfg_atualizado
        abas_destino = (
            (self.tab_arquivos, self.tab_config, self.tab_relatorio)
            if cfg_atualizado.eh_palestra
            else (self.tab_arquivos, self.tab_config, self.tab_relatorio, self.tab_certificados, self.tab_emails)
        )
        for aba in abas_destino:
            if sender is not aba:
                aba.carregar_curso(self.curso_atual_pasta, cfg_atualizado)
        self._atualizar_sidebar_sem_recarregar_abas()
        self._atualizar_cabecalho_curso()

    def _ao_relatorio_atualizado(self) -> None:
        """Atualiza abas dependentes e badge na barra lateral após gerar relatório Excel."""
        if self.curso_atual_cfg is None or not self.curso_atual_cfg.eh_palestra:
            self.tab_certificados.atualizar_dados()
            self.tab_emails.atualizar_dados()
        self._atualizar_sidebar_sem_recarregar_abas()
        self._atualizar_cabecalho_curso()

    def _ao_certificados_atualizados(self) -> None:
        """Atualiza aba de e-mails e badge na barra lateral após gerar/juntar certificados."""
        self.tab_emails.atualizar_dados()
        self._atualizar_sidebar_sem_recarregar_abas()
        self._atualizar_cabecalho_curso()

    # ------------------------------------------------------------------
    # FACHADA DE DIAGNÓSTICO DO AMBIENTE
    # ------------------------------------------------------------------
    def _notificar_abas_diagnostico(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        self.relatorio_ambiente = relatorio
        if hasattr(self, "tab_certificados") and hasattr(self.tab_certificados, "atualizar_diagnostico"):
            self.tab_certificados.atualizar_diagnostico(relatorio)
        if hasattr(self, "tab_emails") and hasattr(self.tab_emails, "atualizar_diagnostico"):
            self.tab_emails.atualizar_diagnostico(relatorio)

    def _aplicar_relatorio_ambiente(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        """Sincroniza o indicador do Header e os banners das abas com o último diagnóstico."""
        self._diag_controller.aplicar_relatorio(relatorio)

    def _executar_diagnostico_solicitado(self, testar_com: bool = True) -> None:
        usar_com = bool(testar_com)
        if not usar_com:
            self.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
            return

        sender = self.sender()
        if sender is getattr(self, "tab_emails", None):
            self.executar_diagnostico_ambiente(
                testar_com=True,
                assincrono=True,
                iniciar_powerpoint=False,
                iniciar_outlook=True,
            )
        elif sender is getattr(self, "tab_certificados", None):
            self.executar_diagnostico_ambiente(
                testar_com=True,
                assincrono=True,
                iniciar_powerpoint=True,
                iniciar_outlook=False,
            )
        else:
            self.executar_diagnostico_ambiente(testar_com=True, assincrono=True)

    def executar_diagnostico_ambiente(
        self,
        testar_com: bool = False,
        assincrono: bool = False,
        *,
        iniciar_powerpoint: bool = True,
        iniciar_outlook: bool = True,
    ) -> Optional[RelatorioDiagnosticoAmbiente]:
        """Executa diagnóstico leve ou completo (COM) e atualiza a interface."""
        return self._diag_controller.executar(
            testar_com=testar_com,
            assincrono=assincrono,
            iniciar_powerpoint=iniciar_powerpoint,
            iniciar_outlook=iniciar_outlook,
        )

    def abrir_diagnostico_ambiente(self) -> None:
        """Abre a janela modal detalhada com instruções passo a passo e teste COM."""
        self._diag_controller.abrir_dialog()

    # ------------------------------------------------------------------
    # EXECUÇÃO ASSÍNCRONA DE TAREFAS (WORKERS QTHREAD)
    # ------------------------------------------------------------------
    def _solicitar_cancelamento_worker(self) -> None:
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            self._worker_ativo.solicitar_cancelamento()
            self.log_panel.btn_cancelar.setEnabled(False)
            self.log_panel.lbl_status.setText("Cancelamento solicitado — aguardando conclusão da etapa atual...")

    def _executar_worker(
        self,
        worker: BaseTaskWorker,
        titulo_inicio: str,
        titulo_fim: str,
        cancelavel: bool = True,
        ao_concluir=None,
        ao_interromper=None,
    ) -> None:
        """Executa um BaseTaskWorker mantendo a UI responsiva e conectada ao LogPanelWidget."""
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            QMessageBox.information(
                self,
                "Tarefa em andamento",
                "Aguarde a conclusão ou cancele a tarefa atual antes de iniciar outra operação.",
            )
            return

        self._worker_ativo = worker
        self.sidebar.setEnabled(False)
        self.tabs.setEnabled(False)
        self.log_panel.iniciar_tarefa(titulo_inicio, cancelavel=cancelavel)

        estado: Dict[str, Any] = {"resultado": None, "erro": None}
        worker.log_emitido.connect(self.log_panel.registrar_log)
        worker.progresso_atualizado.connect(self.log_panel.atualizar_progresso)
        worker.concluido.connect(lambda res: estado.__setitem__("resultado", res))
        worker.erro_ocorrido.connect(lambda msg: estado.__setitem__("erro", msg))

        def _finalizar_worker() -> None:
            if worker.isRunning():
                worker.wait(1000)
            self._worker_ativo = None
            self.sidebar.setEnabled(True)
            self.tabs.setEnabled(True)

            cancelado = worker.cancel_event.is_set()
            if estado["erro"] is None and ao_concluir is not None and not (cancelado and ao_interromper):
                try:
                    ao_concluir(estado["resultado"])
                except Exception as exc:
                    estado["erro"] = f"Erro ao atualizar interface: {exc}"

            if ao_interromper is not None and (estado["erro"] is not None or cancelado):
                try:
                    resumo = ao_interromper()
                except Exception as exc:
                    resumo = f"Não foi possível atualizar os arquivos. Reabra o curso. {exc}"
                if estado["erro"]:
                    self.log_panel.registrar_log("erro", estado["erro"])
                titulo = "Geração cancelada" if cancelado else "Geração incompleta"
                self.log_panel.registrar_log("aviso", resumo)
                self.log_panel.finalizar_tarefa(titulo, erro=not cancelado, cancelado=cancelado)
                detalhe = f"\n\n{estado['erro']}" if estado["erro"] else ""
                QMessageBox.warning(self, titulo, resumo + detalhe)
            elif estado["erro"] is not None:
                msg_erro = str(estado["erro"])
                self.log_panel.registrar_log("erro", msg_erro)
                self.log_panel.finalizar_tarefa("Falha na execução da tarefa.", erro=True)
                QMessageBox.critical(self, "Erro na execução", msg_erro)
            else:
                msg_fim = "Operação cancelada pelo usuário." if cancelado else titulo_fim
                self.log_panel.finalizar_tarefa(msg_fim, erro=False, cancelado=cancelado)

            worker.deleteLater()

        worker.finished.connect(_finalizar_worker)
        worker.start()

    def _atualizar_sidebar_sem_recarregar_abas(self) -> None:
        self._atualizar_caches_eventos()
        item_sel = self.sidebar.popular_lista(
            self._cursos_cache,
            texto=self.txt_busca_curso.text(),
            id_alvo=self._ultimo_curso_sel_id,
        )
        if item_sel is not None:
            self.lista_cursos.blockSignals(True)
            self.lista_cursos.setCurrentItem(item_sel)
            self.lista_cursos.blockSignals(False)

        item_pal = self.sidebar.popular_lista_palestras(
            self._palestras_cache,
            texto=self.txt_busca_palestra.text(),
            id_alvo=self._ultima_palestra_sel_id,
        )
        if item_pal is not None:
            self.lista_palestras.blockSignals(True)
            self.lista_palestras.setCurrentItem(item_pal)
            self.lista_palestras.blockSignals(False)

    def _atualizar_cabecalho_curso(self) -> None:
        if self.curso_atual_cfg is None:
            return
        cfg = self.curso_atual_cfg
        self.lbl_curso_titulo.setText(cfg.nome_do_curso)

        if cfg.eh_palestra:
            partes_meta = [f"Palestra • ID: {cfg.id_curso}"]
            if cfg.carga_horaria > 0:
                ch_txt = int(cfg.carga_horaria) if float(cfg.carga_horaria).is_integer() else cfg.carga_horaria
                partes_meta.append(f"Duração: {ch_txt}h")
            if cfg.data_inicio:
                partes_meta.append(f"Data: {cfg.data_inicio}")
            if cfg.palestrante:
                partes_meta.append(f"Palestrante: {cfg.palestrante}")
        else:
            partes_meta = [f"ID: {cfg.id_curso}"]
            if cfg.carga_horaria > 0:
                ch_txt = int(cfg.carga_horaria) if float(cfg.carga_horaria).is_integer() else cfg.carga_horaria
                partes_meta.append(f"CH: {ch_txt}h")
            if cfg.data_inicio:
                if cfg.data_fim and cfg.data_fim != cfg.data_inicio:
                    partes_meta.append(f"Período: {cfg.data_inicio} a {cfg.data_fim}")
                else:
                    partes_meta.append(f"Data: {cfg.data_inicio}")
            partes_meta.append(f"Encontros: {len(cfg.encontros)}")
        self.lbl_curso_meta.setText("  |  ".join(partes_meta))

        badge_txt, nivel = self._resolver_badge_cabecalho_curso(cfg)
        self.lbl_curso_status_badge.setText(badge_txt)
        self.lbl_curso_status_badge.setProperty("nivel", nivel)
        self.lbl_curso_status_badge.setVisible(True)
        repolish_widget(self.lbl_curso_status_badge)

    def _resolver_badge_cabecalho_curso(self, cfg: CursoConfig) -> tuple[str, str]:
        if cfg.eh_palestra:
            for p in getattr(self, "_palestras_cache", []):
                if p.get("id_curso") != cfg.id_curso:
                    continue
                if p.get("tem_relatorio"):
                    if self.curso_atual_pasta is not None:
                        st_rel = verificar_desatualizacao_relatorio(self.curso_atual_pasta, config=cfg, raiz=self.raiz_dados)
                        if st_rel["desatualizado"]:
                            return "Relatório desatualizado", "AVISO"
                    return "Relatório OK", "OK"
                if p.get("qtd_presencas", 0) > 0:
                    return "Lista carregada", "INFO"
                return "Nova", "AVISO"
            return ("Lista carregada", "INFO") if len(cfg.encontros) > 0 else ("Nova", "AVISO")

        for c in getattr(self, "_cursos_cache", []):
            if c.get("id_curso") != cfg.id_curso:
                continue
            if c.get("qtd_certificados", 0) > 0:
                if self.tab_certificados.geracao_incompleta:
                    return "Certificados incompletos", "AVISO"
                if self.curso_atual_pasta is not None:
                    st_cert = verificar_desatualizacao_certificados(self.curso_atual_pasta, config=cfg, raiz=self.raiz_dados)
                    if st_cert["desatualizado"]:
                        return "Certificados desatualizados", "AVISO"
                return "Certificados OK", "OK"
            if c.get("tem_relatorio"):
                if self.curso_atual_pasta is not None:
                    st_rel = verificar_desatualizacao_relatorio(self.curso_atual_pasta, config=cfg, raiz=self.raiz_dados)
                    if st_rel["desatualizado"]:
                        return "Relatório desatualizado", "AVISO"
                return "Relatório OK", "OK"
            if c.get("qtd_presencas", 0) > 0:
                return f"{c['qtd_presencas']} lista(s)", "INFO"
            return "Novo", "AVISO"

        if len(cfg.encontros) > 0:
            return f"{len(cfg.encontros)} lista(s)", "INFO"
        return "Novo", "AVISO"

    def acao_novo_curso(self, nome_predefinido: Optional[str] = None) -> Optional[str]:
        """Cria um novo curso (solicitando o nome por diálogo quando não fornecido)."""
        if isinstance(nome_predefinido, bool):
            nome_predefinido = None

        if nome_predefinido is None:
            dlg = DialogNovoCurso(self)
            if dlg.exec() != QDialog.DialogCode.Accepted:
                return None
            nome_curso = dlg.obter_nome_curso()
        else:
            nome_curso = " ".join(str(nome_predefinido).split())

        if not nome_curso:
            QMessageBox.warning(self, "Nome inválido", "O nome do curso não pode ficar vazio.")
            return None

        try:
            _, cfg = criar_curso(nome_curso, raiz=self.raiz_dados)
            self._carregar_lista_cursos(id_preferido=cfg.id_curso, modo_preferido=TIPO_EVENTO_CURSO)
            self.log_panel.registrar_log("sucesso", f"Curso criado: {cfg.nome_do_curso} ({cfg.id_curso})")
            return cfg.id_curso
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao criar curso", str(exc))
            return None

    def acao_nova_palestra(self, nome_predefinido: Optional[str] = None) -> Optional[str]:
        """Cria uma nova palestra (solicitando o nome por diálogo quando não fornecido)."""
        if isinstance(nome_predefinido, bool):
            nome_predefinido = None

        if nome_predefinido is None:
            dlg = DialogNovaPalestra(self)
            if dlg.exec() != QDialog.DialogCode.Accepted:
                return None
            nome_palestra = dlg.obter_nome_palestra()
        else:
            nome_palestra = " ".join(str(nome_predefinido).split())

        if not nome_palestra:
            QMessageBox.warning(self, "Nome inválido", "O nome da palestra não pode ficar vazio.")
            return None

        try:
            _, cfg = criar_palestra(nome_palestra, raiz=self.raiz_dados)
            self._carregar_lista_cursos(id_preferido=cfg.id_curso, modo_preferido=TIPO_EVENTO_PALESTRA)
            self.log_panel.registrar_log("sucesso", f"Palestra criada: {cfg.nome_do_curso} ({cfg.id_curso})")
            return cfg.id_curso
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao criar palestra", str(exc))
            return None

    def acao_excluir_curso(self, confirmar: bool = True) -> bool:
        """Exclui o curso atualmente selecionado após confirmação."""
        if self.curso_atual_pasta is None or self.curso_atual_cfg is None:
            return False

        nome = self.curso_atual_cfg.nome_do_curso
        eh_palestra = self.curso_atual_cfg.eh_palestra
        rotulo = "palestra" if eh_palestra else "curso"
        if confirmar:
            resp = QMessageBox.question(
                self,
                "Confirmar exclusão",
                f"Deseja realmente excluir {'a' if eh_palestra else 'o'} {rotulo} '{nome}' e todos os seus arquivos gerados?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                return False

        try:
            id_excluido = self.curso_atual_id
            excluir_palestra(self.curso_atual_pasta) if eh_palestra else excluir_curso(self.curso_atual_pasta)
            if id_excluido == self._ultimo_curso_sel_id:
                self._ultimo_curso_sel_id = None
            if id_excluido == self._ultima_palestra_sel_id:
                self._ultima_palestra_sel_id = None
            app_cfg_path = obter_caminho_app_config(self.raiz_dados)
            app_cfg = carregar_app_config(app_cfg_path)
            if app_cfg.ultimo_curso_id == id_excluido:
                app_cfg.ultimo_curso_id = ""
                salvar_app_config(app_cfg_path, app_cfg)
            self._limpar_selecao_curso()
            self._carregar_lista_cursos(
                selecionar_ultimo=False,
                modo_preferido=TIPO_EVENTO_PALESTRA if eh_palestra else TIPO_EVENTO_CURSO,
            )
            self.log_panel.registrar_log("info", f"{'Palestra excluída' if eh_palestra else 'Curso excluído'}: {nome}")
            return True
        except Exception as exc:
            QMessageBox.critical(self, f"Erro ao excluir {rotulo}", str(exc))
            return False

    def acao_excluir_palestra(self, confirmar: bool = True) -> bool:
        """Exclui a palestra atualmente selecionada após confirmação."""
        return self.acao_excluir_curso(confirmar=confirmar)

    def closeEvent(self, event) -> None:
        self._diag_controller.encerrar()
        if self._worker_ativo is not None and self._worker_ativo.isRunning():
            resp = QMessageBox.question(
                self,
                "Tarefa em andamento",
                "Há uma operação em andamento. Deseja cancelar e fechar o aplicativo?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._worker_ativo.solicitar_cancelamento()
            self._worker_ativo.wait(3000)
        self._salvar_tab_config_se_pendente(exibir_alerta_erro=False)
        self._salvar_tab_emails_se_pendente(exibir_alerta_erro=False)
        super().closeEvent(event)
