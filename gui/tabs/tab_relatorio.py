"""
Aba 3: Geração do Relatório de Presenças Excel e matriz interativa para
revisão de ausências e aplicação de justificativas pela interface.
"""

from pathlib import Path
from typing import Any, Dict, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import obter_pasta_saida_curso
from core.caminhos import esvaziar_pasta, reduzir_nome_curso_para_arquivo, sanitizar_nome_arquivo
from core.config import ConfigValidationError, CursoConfig, obter_configuracao
from core.cursos_repo import (
    calcular_tempo_sugerido_encontro,
    registrar_geracao_relatorio,
    remover_justificativa,
    salvar_justificativa,
    verificar_desatualizacao_relatorio,
)
from core.presenca import (
    carregar_matriz_presencas,
    carregar_relatorio_palestra,
    gerar_relatorio,
    gerar_relatorio_palestra,
    tempo_em_segundos,
)
from core.validator import ValidationError, validar_estrutura_curso, validar_estrutura_palestra
from gui.file_actions import abrir_no_sistema, localizar_primeiro_arquivo, salvar_copia_como
from gui.tabs.painel_desempenho_palestra import (
    DialogDesempenhoPalestraExpandido,
    PainelDesempenhoPalestra,
)
from gui.widgets.controls import BannerAvisoDesatualizadoWidget, repolish_widget
from gui.workers import BaseTaskWorker


from gui.tabs.painel_matriz_presencas import (
    _DialogJustificativa,
    _DialogMatrizExpandida,
    _PainelMatrizPresencas,
)


class TabRelatorioWidget(QWidget):
    """Aba 3: Geração da planilha Excel e matriz interativa de justificativas."""

    relatorio_atualizado = Signal()
    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, executar_worker_fn, raiz_dados: Path, parent=None):
        super().__init__(parent)
        self._executar_worker = executar_worker_fn
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._caminho_relatorio: Optional[Path] = None
        self._matriz: Dict[str, Any] = {"titulos_encontros": [], "participantes": []}
        self._dados_palestra: Dict[str, Any] = {
            "tem_convidados": False,
            "indicadores": {},
            "participantes": [],
            "por_uorg": [],
        }
        self._dlg_expandido: Optional[_DialogMatrizExpandida] = None
        self._dlg_palestra_expandido: Optional[DialogDesempenhoPalestraExpandido] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.banner_desatualizado = BannerAvisoDesatualizadoWidget(self)
        layout.addWidget(self.banner_desatualizado)

        # Card 1: Ações de geração e resumo
        card_top = QFrame()
        card_top.setProperty("class", "Card")
        grid_top = QGridLayout(card_top)
        grid_top.setContentsMargins(14, 9, 14, 9)
        grid_top.setHorizontalSpacing(14)
        grid_top.setVerticalSpacing(4)

        self.lbl_titulo_card = QLabel("Apuração de Presenças e Planilha Excel")
        self.lbl_titulo_card.setProperty("class", "SectionHeader")

        self.lbl_resumo = QLabel("Nenhum relatório gerado ainda para este curso.")
        self.lbl_resumo.setProperty("class", "MutedText")
        self.lbl_resumo.setWordWrap(True)

        self.btn_abrir_excel = QPushButton("Abrir no Excel")
        self.btn_abrir_excel.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_abrir_excel.clicked.connect(self._ao_abrir_excel)

        self.btn_salvar_copia = QPushButton("Salvar Cópia em...")
        self.btn_salvar_copia.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_salvar_copia.clicked.connect(self._ao_salvar_copia)

        self.btn_gerar = QPushButton("Validar e Gerar Relatório de Presenças")
        self.btn_gerar.setObjectName("PrimaryButton")
        self.btn_gerar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.btn_gerar.clicked.connect(self.acao_gerar_relatorio)

        grid_btns = QGridLayout()
        grid_btns.setContentsMargins(0, 0, 0, 0)
        grid_btns.setHorizontalSpacing(8)
        grid_btns.setVerticalSpacing(5)
        grid_btns.addWidget(self.btn_abrir_excel, 0, 0)
        grid_btns.addWidget(self.btn_salvar_copia, 0, 1)
        grid_btns.addWidget(self.btn_gerar, 1, 0, 1, 2)
        grid_btns.setColumnStretch(0, 1)
        grid_btns.setColumnStretch(1, 1)

        grid_top.addWidget(self.lbl_titulo_card, 0, 0, Qt.AlignmentFlag.AlignVCenter)
        grid_top.addWidget(self.lbl_resumo, 1, 0, Qt.AlignmentFlag.AlignVCenter)
        grid_top.addLayout(grid_btns, 0, 1, 2, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        grid_top.setColumnStretch(0, 1)
        layout.addWidget(card_top)

        # Card 2: Matriz Interativa (Curso) vs Desempenho (Palestra)
        self.stack_paineis = QStackedWidget()

        card_matriz = QFrame()
        card_matriz.setProperty("class", "Card")
        mat_v = QVBoxLayout(card_matriz)
        mat_v.setContentsMargins(14, 9, 14, 9)
        self.painel_matriz = _PainelMatrizPresencas(permitir_expandir=True)
        self.painel_matriz.celula_duplo_clique.connect(
            lambda r, c: self._ao_duplo_clique_no_painel(self.painel_matriz, r, c, parent_widget=self)
        )
        self.painel_matriz.justificar_solicitado.connect(self._ao_clicar_justificar)
        self.painel_matriz.expandir_solicitado.connect(self._ao_expandir_visualizacao)
        mat_v.addWidget(self.painel_matriz, 1)

        self.txt_busca = self.painel_matriz.txt_busca
        self.cmb_filtro = self.painel_matriz.cmb_filtro
        self.chk_exibir_email = self.painel_matriz.chk_exibir_email
        self.chk_modo_compacto = self.painel_matriz.chk_modo_compacto
        self.btn_expandir = self.painel_matriz.btn_expandir
        self.btn_justificar = self.painel_matriz.btn_justificar
        self.tabela_matriz = self.painel_matriz.tabela_matriz

        card_palestra = QFrame()
        card_palestra.setProperty("class", "Card")
        pal_v = QVBoxLayout(card_palestra)
        pal_v.setContentsMargins(10, 6, 10, 6)
        scroll_pal = QScrollArea()
        scroll_pal.setWidgetResizable(True)
        scroll_pal.setFrameShape(QFrame.Shape.NoFrame)
        scroll_pal.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll_pal_inner = QWidget()
        scroll_pal_inner.setStyleSheet("background-color: #FFFFFF;")
        scroll_pal_l = QVBoxLayout(scroll_pal_inner)
        scroll_pal_l.setContentsMargins(4, 3, 10, 3)
        self.painel_palestra = PainelDesempenhoPalestra(permitir_expandir=True)
        self.painel_palestra.expandir_solicitado.connect(self._ao_expandir_visualizacao)
        scroll_pal_l.addWidget(self.painel_palestra, 1)
        scroll_pal.setWidget(scroll_pal_inner)
        pal_v.addWidget(scroll_pal, 1)

        self.stack_paineis.addWidget(card_matriz)
        self.stack_paineis.addWidget(card_palestra)
        layout.addWidget(self.stack_paineis, 1)

        rodape = QHBoxLayout()
        rodape.addStretch(1)
        self.btn_avancar = QPushButton("Avançar para Certificados →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)
        rodape.addWidget(self.btn_avancar)
        layout.addLayout(rodape)

    def _eh_palestra(self) -> bool:
        return bool(self._cfg and self._cfg.eh_palestra)

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        eh_palestra = bool(cfg.eh_palestra)
        self.stack_paineis.setCurrentIndex(1 if eh_palestra else 0)
        self.btn_avancar.setVisible(not eh_palestra)
        self.lbl_titulo_card.setText(
            "Relatório de Desempenho da Palestra" if eh_palestra else "Apuração de Presenças e Planilha Excel"
        )
        self.atualizar_visao_relatorio()

    def atualizar_visao_relatorio(self) -> None:
        if self._pasta_curso is None:
            return
        pasta_rel = obter_pasta_saida_curso(self._pasta_curso) / "relatorio_presencas"
        self._caminho_relatorio = localizar_primeiro_arquivo(pasta_rel, (".xlsx",))

        tem_rel = self._caminho_relatorio is not None
        self.btn_abrir_excel.setEnabled(tem_rel)
        self.btn_salvar_copia.setEnabled(tem_rel)

        if self._eh_palestra():
            self._atualizar_visao_palestra(tem_rel)
            return

        if not tem_rel:
            self.banner_desatualizado.ocultar()
            self._aplicar_estilo_botao_gerar(desatualizado=False)
            self.lbl_resumo.setText("Nenhum relatório gerado ainda. Clique em 'Validar e Gerar Relatório de Presenças'.")
            self._matriz = {"titulos_encontros": [], "participantes": []}
            self._sincronizar_paineis_matriz(tem_relatorio=False)
            return

        try:
            self._matriz = carregar_matriz_presencas(self._caminho_relatorio)
        except Exception as exc:
            self.lbl_resumo.setText(f"Erro ao ler relatório '{self._caminho_relatorio.name}': {exc}")
            self._matriz = {"titulos_encontros": [], "participantes": []}

        parts = self._matriz.get("participantes", [])
        titulos = self._matriz.get("titulos_encontros", [])
        total = len(parts)
        aptos = sum(1 for p in parts if str(p.get("apto_ch", "")).upper() == "APTO")
        nao_aptos = total - aptos
        qtd_just = len(self._cfg.justificativas) if self._cfg else 0

        status_desat = verificar_desatualizacao_relatorio(
            self._pasta_curso,
            config=self._cfg,
            raiz=self._raiz_dados,
            qtd_colunas_encontros_relatorio=len(titulos),
        )
        desatualizado = bool(status_desat["desatualizado"])
        self._aplicar_estilo_botao_gerar(desatualizado=desatualizado)
        if desatualizado:
            self.banner_desatualizado.exibir_aviso(
                titulo="Relatório desatualizado — gere o relatório novamente",
                mensagem=status_desat["mensagem"],
            )
            listas_alteradas = self._cfg is not None and len(titulos) != len(self._cfg.encontros)
            aviso_desat = (
                "  |  ⚠ Listas alteradas: gere o relatório novamente"
                if listas_alteradas
                else "  |  ⚠ Etapas anteriores alteradas: gere o relatório novamente"
            )
        else:
            self.banner_desatualizado.ocultar()
            aviso_desat = ""

        self.lbl_resumo.setText(
            f"Arquivo: {self._caminho_relatorio.name}  |  "
            f"Convocados: {total}  |  Aptos: {aptos}  |  Não aptos: {nao_aptos}  |  "
            f"Justificativas aplicadas: {qtd_just}{aviso_desat}"
        )
        self._sincronizar_paineis_matriz(tem_relatorio=True)

    def _atualizar_visao_palestra(self, tem_rel: bool) -> None:
        tempo_min = int(self._cfg.tempo_minimo_presenca_minutos) if self._cfg else 30
        if not tem_rel:
            self.banner_desatualizado.ocultar()
            self._aplicar_estilo_botao_gerar(desatualizado=False)
            self.lbl_resumo.setText("Nenhum relatório gerado ainda. Clique em 'Validar e Gerar Relatório'.")
            self._dados_palestra = {
                "tem_convidados": False,
                "indicadores": {},
                "participantes": [],
                "por_uorg": [],
            }
            self._sincronizar_paineis_palestra(tem_relatorio=False, tempo_min=tempo_min)
            return

        try:
            self._dados_palestra = carregar_relatorio_palestra(self._caminho_relatorio)
        except Exception as exc:
            self.lbl_resumo.setText(f"Erro ao ler relatório '{self._caminho_relatorio.name}': {exc}")
            self._dados_palestra = {
                "tem_convidados": False,
                "indicadores": {},
                "participantes": [],
                "por_uorg": [],
            }

        status_desat = verificar_desatualizacao_relatorio(
            self._pasta_curso,
            config=self._cfg,
            raiz=self._raiz_dados,
        )
        desatualizado = bool(status_desat["desatualizado"])
        self._aplicar_estilo_botao_gerar(desatualizado=desatualizado)
        if desatualizado:
            self.banner_desatualizado.exibir_aviso(
                titulo="Relatório desatualizado — gere o relatório novamente",
                mensagem=status_desat["mensagem"],
            )
            aviso_desat = "  |  Relatório desatualizado"
        else:
            self.banner_desatualizado.ocultar()
            aviso_desat = ""

        ind = self._dados_palestra.get("indicadores", {})
        parts = self._dados_palestra.get("participantes", [])
        totais = int(
            ind.get(
                "Participantes totais",
                ind.get("Participantes válidos", sum(1 for p in parts if p.get("status") == "Presente")),
            )
        )
        insuf = sum(1 for p in parts if p.get("status") == "Tempo insuficiente")
        ausentes = sum(1 for p in parts if p.get("status") == "Ausente")
        if self._dados_palestra.get("tem_convidados"):
            convidados_qtd = int(
                ind.get(
                    "Convidados / inscritos",
                    sum(1 for p in parts if p.get("convidado", "Sim") != "Não"),
                )
            )
            nao_conv_qtd = int(
                ind.get(
                    "Participantes não convidados",
                    sum(1 for p in parts if p.get("status") == "Presente" and p.get("convidado") == "Não"),
                )
            )
            partes_resumo = [
                f"Convidados: {convidados_qtd}",
                f"Participantes totais: {totais}",
            ]
            if nao_conv_qtd > 0:
                partes_resumo.append(f"Participantes não convidados: {nao_conv_qtd}")
            partes_resumo.extend([
                f"Tempo insuficiente: {insuf}",
                f"Ausentes: {ausentes}",
            ])
            resumo_cont = "  |  ".join(partes_resumo)
        else:
            resumo_cont = (
                f"Participantes na reunião: {len(parts)}  |  Participantes totais: {totais}  |  "
                f"Tempo insuficiente: {insuf}"
            )
        self.lbl_resumo.setText(f"Arquivo: {self._caminho_relatorio.name}  |  {resumo_cont}{aviso_desat}")
        self._sincronizar_paineis_palestra(tem_relatorio=True, tempo_min=tempo_min)

    def _aplicar_estilo_botao_gerar(self, desatualizado: bool) -> None:
        eh_palestra = self._eh_palestra()
        if desatualizado:
            self.btn_gerar.setObjectName("WarningPrimaryButton")
            self.btn_gerar.setText("Gerar Relatório Novamente")
        else:
            self.btn_gerar.setObjectName("PrimaryButton")
            self.btn_gerar.setText("Validar e Gerar Relatório" if eh_palestra else "Validar e Gerar Relatório de Presenças")
        repolish_widget(self.btn_gerar)

    def _sincronizar_paineis_matriz(self, tem_relatorio: bool) -> None:
        self.painel_matriz.definir_matriz(self._matriz, tem_relatorio=tem_relatorio)
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.atualizar_conteudo(self._matriz, self.lbl_resumo.text(), tem_relatorio=tem_relatorio)

    def _sincronizar_paineis_palestra(self, tem_relatorio: bool, tempo_min: int = 30) -> None:
        self.painel_palestra.definir_dados(
            self._dados_palestra,
            tempo_min_min=tempo_min,
            tem_relatorio=tem_relatorio,
        )
        if self._dlg_palestra_expandido is not None and shiboken6.isValid(self._dlg_palestra_expandido):
            self._dlg_palestra_expandido.atualizar_conteudo(
                self._dados_palestra,
                self.lbl_resumo.text(),
                tempo_min_min=tempo_min,
                tem_relatorio=tem_relatorio,
            )

    def _renderizar_matriz(self) -> None:
        self.painel_matriz.renderizar()

    def _preparar_parametros_relatorio(self) -> Optional[Dict[str, Any]]:
        if self._pasta_curso is None:
            return None

        eh_palestra = self._eh_palestra()
        try:
            if eh_palestra:
                auditoria = validar_estrutura_palestra(self._pasta_curso, raiz_dados=self._raiz_dados)
            else:
                auditoria = validar_estrutura_curso(self._pasta_curso, raiz_dados=self._raiz_dados)
        except ValidationError as exc:
            QMessageBox.warning(self, "Estrutura ou arquivos pendentes", "\n".join(exc.erros))
            return None

        if auditoria.get("avisos"):
            msg_avisos = "\n".join(auditoria["avisos"])
            resp = QMessageBox.question(
                self,
                "Avisos detectados",
                f"{msg_avisos}\n\nDeseja continuar mesmo assim?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                return None

        try:
            config = obter_configuracao(self._pasta_curso)
        except ConfigValidationError as exc:
            aba_nome = "2. Configurações" if eh_palestra else "2. Dados e Critérios"
            QMessageBox.warning(
                self,
                "Configurações inválidas",
                f"Corrija os campos na aba '{aba_nome}':\n\n" + "\n".join(exc.errors),
            )
            return None

        if self._cfg is not None:
            config["CONVIDADOS_NOME_ORIGINAL"] = self._cfg.convidados_nome_original

        arquivos = auditoria["arquivos"]
        nome_seguro_curso = sanitizar_nome_arquivo(config["NOME_DO_CURSO"])
        pasta_saida_rel = obter_pasta_saida_curso(self._pasta_curso) / "relatorio_presencas"
        prefixo_rel = "Relatório de Palestra - " if eh_palestra else "Relatório de Presença - "
        nome_arq_rel = f"{prefixo_rel}{nome_seguro_curso}.xlsx"
        if len(str(pasta_saida_rel / nome_arq_rel)) > 210 or len(nome_seguro_curso) > 40:
            curso_curto = reduzir_nome_curso_para_arquivo(config["NOME_DO_CURSO"], max_chars=35)
            nome_arq_rel = f"{prefixo_rel}{curso_curto}.xlsx"

        caminho_saida = pasta_saida_rel / nome_arq_rel
        return {
            "eh_palestra": eh_palestra,
            "auditoria": auditoria,
            "config": config,
            "pasta_saida_rel": pasta_saida_rel,
            "caminho_saida": caminho_saida,
        }

    def acao_gerar_relatorio(self) -> None:
        """Valida entradas/configurações e dispara geração do relatório Excel em thread."""
        params = self._preparar_parametros_relatorio()
        if params is None:
            return

        eh_palestra = bool(params.get("eh_palestra"))

        def _tarefa_relatorio(on_log=None, on_progress=None):
            esvaziar_pasta(params["pasta_saida_rel"], (".xlsx",))
            arquivos = params["auditoria"]["arquivos"]
            config = params["config"]
            if eh_palestra:
                return gerar_relatorio_palestra(
                    arquivo_presenca=arquivos["presenca"],
                    caminho_saida_excel=params["caminho_saida"],
                    duracao_prevista_horas=config["CARGA_HORARIA"],
                    tempo_comparecimento_minutos=config["TEMPO_MINIMO_PRESENCA_MINUTOS"],
                    caminho_servidores=arquivos.get("servidores"),
                    caminho_convocados=arquivos.get("convidados"),
                    config=config,
                    on_log=on_log,
                    on_progress=on_progress,
                )
            return gerar_relatorio(
                caminho_servidores=arquivos["servidores"],
                caminho_convocados=arquivos["convidados"],
                arquivos_presenca=arquivos["presencas"],
                caminho_saida_excel=params["caminho_saida"],
                carga_horaria_horas=config["CARGA_HORARIA"],
                tempo_comparecimento_minutos=config["TEMPO_MINIMO_PRESENCA_MINUTOS"],
                percentual_minimo_carga=config["PERCENTUAL_MINIMO_CARGA"],
                percentual_minimo_encontros=config["PERCENTUAL_MINIMO_ENCONTROS"],
                config=config,
                on_log=on_log,
                on_progress=on_progress,
            )

        worker = BaseTaskWorker(
            _tarefa_relatorio,
            usar_com=False,
            suporta_cancelamento=False,
            suporta_progresso=True,
            suporta_log=True,
        )

        def _liberar_dlg() -> None:
            if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
                self._dlg_expandido.definir_ocupado(False)

        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.definir_ocupado(True)
        worker.finished.connect(_liberar_dlg)

        def _ao_interromper():
            self.atualizar_visao_relatorio()
            self.relatorio_atualizado.emit()
            return "Confira os arquivos de entrada e gere o relatório novamente."

        def _ao_concluir(_df):
            _liberar_dlg()
            if self._pasta_curso is not None:
                self._cfg = registrar_geracao_relatorio(
                    self._pasta_curso,
                    self._cfg,
                    raiz=self._raiz_dados,
                )
            self.atualizar_visao_relatorio()
            if self._cfg is not None:
                self.curso_atualizado.emit(self._cfg)
            self.relatorio_atualizado.emit()

        self._executar_worker(
            worker,
            titulo_inicio=(
                "Gerando relatório de desempenho da palestra..."
                if eh_palestra
                else "Gerando relatório de presenças Excel..."
            ),
            titulo_fim=(
                "Relatório da palestra gerado com sucesso!"
                if eh_palestra
                else "Relatório de presenças gerado com sucesso!"
            ),
            cancelavel=False,
            ao_concluir=_ao_concluir,
            ao_interromper=_ao_interromper,
        )

    def _ao_abrir_excel(self) -> None:
        if self._caminho_relatorio is not None:
            abrir_no_sistema(self, self._caminho_relatorio)

    def _ao_salvar_copia(self) -> None:
        if self._caminho_relatorio is not None:
            salvar_copia_como(self, self._caminho_relatorio, "Planilha Excel (*.xlsx)")

    def _ao_expandir_visualizacao(self) -> None:
        if self._caminho_relatorio is None:
            return
        if self._eh_palestra():
            tempo_min = int(self._cfg.tempo_minimo_presenca_minutos) if self._cfg else 30
            dlg_p = DialogDesempenhoPalestraExpandido(
                dados=self._dados_palestra,
                resumo_texto=self.lbl_resumo.text(),
                tempo_min_min=tempo_min,
                tem_relatorio=True,
                estado_inicial=self.painel_palestra.obter_estado(),
                parent=self,
            )
            self._dlg_palestra_expandido = dlg_p
            dlg_p.showMaximized()
            try:
                dlg_p.exec()
            finally:
                if shiboken6.isValid(dlg_p):
                    self.painel_palestra.aplicar_estado(dlg_p.painel.obter_estado())
                self._dlg_palestra_expandido = None
            return
        dlg = _DialogMatrizExpandida(
            matriz=self._matriz,
            resumo_texto=self.lbl_resumo.text(),
            tem_relatorio=True,
            estado_inicial=self.painel_matriz.obter_estado(),
            parent=self,
        )
        dlg.painel.justificar_solicitado.connect(
            lambda: self._ao_clicar_justificar_no_painel(dlg.painel, parent_widget=dlg)
        )
        dlg.painel.celula_duplo_clique.connect(
            lambda r, c: self._ao_duplo_clique_no_painel(dlg.painel, r, c, parent_widget=dlg)
        )
        self._dlg_expandido = dlg
        dlg.showMaximized()
        try:
            dlg.exec()
        finally:
            if shiboken6.isValid(dlg):
                self.painel_matriz.aplicar_estado(dlg.painel.obter_estado())
            self._dlg_expandido = None

    def _ao_clicar_justificar(self) -> None:
        self._ao_clicar_justificar_no_painel(self.painel_matriz, parent_widget=self)

    def _ao_clicar_justificar_no_painel(self, painel: _PainelMatrizPresencas, parent_widget: QWidget) -> None:
        alvo = painel.resolver_celula_justificativa_atual()
        if alvo is None:
            return
        self._ao_duplo_clique_no_painel(painel, alvo[0], alvo[1], parent_widget=parent_widget)

    def _ao_duplo_clique_celula(self, row: int, col: int) -> None:
        self._ao_duplo_clique_no_painel(self.painel_matriz, row, col, parent_widget=self)

    def _ao_duplo_clique_no_painel(
        self,
        painel: _PainelMatrizPresencas,
        row: int,
        col: int,
        parent_widget: QWidget,
    ) -> None:
        if self._pasta_curso is None or self._cfg is None:
            return
        titulos = self._matriz.get("titulos_encontros", [])
        if len(titulos) != len(self._cfg.encontros):
            QMessageBox.warning(
                parent_widget,
                "Relatório desatualizado",
                "As listas de presença foram alteradas após a geração deste relatório.\n"
                "Clique em 'Validar e Gerar Relatório de Presenças' antes de aplicar justificativas.",
            )
            return
        if col < 2 or col >= 2 + len(titulos):
            return

        item_nome = painel.tabela_matriz.item(row, 0)
        if item_nome is None:
            return
        p = item_nome.data(Qt.ItemDataRole.UserRole)
        idx_enc = col - 2
        if not p or idx_enc >= len(self._cfg.encontros):
            return

        enc_cfg = self._cfg.encontros[idx_enc]
        enc_status = p["encontros"][idx_enc] if idx_enc < len(p.get("encontros", [])) else {}
        status_atual = str(enc_status.get("status", "Ausente")).strip().upper()
        tempo_registrado_seg = tempo_em_segundos(enc_status.get("duracao", "00:00:00"))

        ja_just = status_atual == "JUSTIFICADO"
        just_existente = next(
            (
                j for j in self._cfg.justificativas
                if j.arquivo_encontro == enc_cfg.arquivo
                and (
                    (p.get("email") and j.email.lower() == p["email"].lower())
                    or j.nome.upper() == p["nome"].upper()
                )
            ),
            None,
        )

        tempo_sugerido = (
            just_existente.tempo_abonado_segundos
            if just_existente is not None
            else max(
                calcular_tempo_sugerido_encontro(self._cfg, enc_cfg.arquivo),
                tempo_registrado_seg,
            )
        )

        dlg = _DialogJustificativa(
            nome_participante=p["nome"],
            titulo_encontro=titulos[idx_enc],
            tempo_sugerido_seg=tempo_sugerido,
            motivo_atual=just_existente.motivo if just_existente else "",
            ja_justificado=ja_just,
            tempo_registrado_seg=tempo_registrado_seg if not ja_just else 0,
            status_atual=status_atual,
            parent=parent_widget,
        )
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        if dlg.remover_solicitado:
            cfg_novo = remover_justificativa(
                self._pasta_curso,
                nome=p["nome"],
                email=p.get("email", ""),
                arquivo_encontro=enc_cfg.arquivo,
            )
            self.log_solicitado.emit("info", f"Justificativa removida: {p['nome']} ({enc_cfg.arquivo})")
        else:
            cfg_novo = salvar_justificativa(
                self._pasta_curso,
                nome=p["nome"],
                email=p.get("email", ""),
                arquivo_encontro=enc_cfg.arquivo,
                tempo_abonado_segundos=dlg.obter_tempo_segundos(),
                motivo=dlg.obter_motivo(),
            )
            acao_msg = "Abono complementar aplicado" if status_atual == "PRESENTE" else "Falta justificada"
            self.log_solicitado.emit("sucesso", f"{acao_msg}: {p['nome']} ({enc_cfg.arquivo})")

        self._cfg = cfg_novo
        self.curso_atualizado.emit(cfg_novo)
        self.acao_gerar_relatorio()
