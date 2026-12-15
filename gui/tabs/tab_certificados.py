"""
Aba 4: Conferência de participantes aptos, emissão unificada dos certificados
(PDFs individuais + PowerPoint único + PDF único consolidado) e acesso individual.
"""

from pathlib import Path
from typing import Optional

import pandas as pd
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import localizar_modelo_global, obter_pasta_saida_curso
from core.caminhos import (
    LIMITE_CARACTERES_DIRETORIO_CURSO,
    esvaziar_pasta,
    existe_com_fallback,
    obter_nome_arquivo_junto,
    verificar_profundidade_caminho,
)
from core.certificados import (
    carregar_relatorio_presenca,
    filtrar_aptos,
    gerar_todos_certificados,
    juntar_certificados_pdf,
)
from core.config import ConfigValidationError, CursoConfig, obter_configuracao
from core.cursos_repo import registrar_geracao_certificados, verificar_desatualizacao_certificados
from core.diagnostico import (
    RelatorioDiagnosticoAmbiente,
    verificar_powerpoint,
    verificar_recursos_sistema,
)
from core.emails import localizar_certificado_pdf
from gui.file_actions import abrir_no_sistema, localizar_primeiro_arquivo, salvar_copia_como
from gui.widgets.controls import BannerAvisoDesatualizadoWidget, repolish_widget
from gui.widgets.diagnostico_dialog import BannerDiagnosticoWidget, exibir_bloqueios_se_houver
from gui.workers import BaseTaskWorker


from gui.tabs.painel_certificados import (
    _DialogCertificadosExpandido,
    _PainelTabelaCertificados,
)


class TabCertificadosWidget(QWidget):
    """Aba 4: Emissão unificada e visualização/download de certificados individuais e consolidados."""

    certificados_atualizados = Signal()
    curso_atualizado = Signal(object)
    ir_para_relatorio_solicitado = Signal()
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()
    solicitar_teste_ambiente = Signal(bool)
    solicitar_diagnostico_ambiente = Signal()

    def __init__(self, executar_worker_fn, raiz_dados: Path, parent=None):
        super().__init__(parent)
        self._executar_worker = executar_worker_fn
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._df_relatorio: Optional[pd.DataFrame] = None
        self._df_aptos: pd.DataFrame = pd.DataFrame()
        self._df_nao_aptos: pd.DataFrame = pd.DataFrame()
        self.geracao_incompleta = False
        self._caminho_pdf_junto: Optional[Path] = None
        self._caminho_ppt_junto: Optional[Path] = None
        self._dlg_expandido: Optional[_DialogCertificadosExpandido] = None
        self._construir_ui()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.banner_diagnostico = BannerDiagnosticoWidget(self, ocultar_quando_ok=True)
        self.banner_diagnostico.solicitar_acao.connect(self.solicitar_teste_ambiente.emit)
        self.banner_diagnostico.solicitar_detalhes.connect(self.solicitar_diagnostico_ambiente.emit)
        layout.addWidget(self.banner_diagnostico)

        self.banner_desatualizado = BannerAvisoDesatualizadoWidget(self)
        self.banner_desatualizado.solicitar_acao.connect(self.ir_para_relatorio_solicitado.emit)
        layout.addWidget(self.banner_desatualizado)

        # Card 1: Geração unificada (individuais + PPTX único + PDF único)
        card_op = QFrame()
        card_op.setProperty("class", "Card")
        op_h = QHBoxLayout(card_op)
        op_h.setContentsMargins(14, 9, 14, 9)
        op_h.setSpacing(12)

        op_info = QVBoxLayout()
        op_info.setSpacing(3)
        lbl_op = QLabel("Emissão de Certificados (PDFs Individuais + PowerPoint + PDF Único)")
        lbl_op.setProperty("class", "SectionHeader")
        lbl_desc = QLabel(
            "Gera em uma única etapa os PDFs individuais dos aptos e os arquivos únicos consolidados (.pptx e .pdf)."
        )
        lbl_desc.setProperty("class", "MutedText")
        lbl_desc.setWordWrap(True)
        self.lbl_resumo_aptos = QLabel("Gere o relatório de presenças na Aba 3 para visualizar os aptos.")
        self.lbl_resumo_aptos.setProperty("class", "MutedText")
        op_info.addWidget(lbl_op)
        op_info.addWidget(lbl_desc)
        op_info.addWidget(self.lbl_resumo_aptos)

        self.btn_executar = QPushButton("Gerar Certificados")
        self.btn_executar.setObjectName("PrimaryButton")
        self.btn_executar.clicked.connect(self.acao_executar)

        op_h.addLayout(op_info, 1)
        op_h.addWidget(self.btn_executar, 0, Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(card_op)

        # Card 2: Conferência de participantes + acesso individual
        card_tab = QFrame()
        card_tab.setProperty("class", "Card")
        tab_v = QVBoxLayout(card_tab)
        tab_v.setContentsMargins(14, 9, 14, 9)
        tab_v.setSpacing(6)

        self.painel_tabela = _PainelTabelaCertificados(permitir_expandir=True)
        self.painel_tabela.visualizar_solicitado.connect(self._visualizar_certificado_individual)
        self.painel_tabela.baixar_solicitado.connect(self._baixar_certificado_individual)
        self.painel_tabela.expandir_solicitado.connect(self._ao_expandir_visualizacao)

        self.cmb_filtro = self.painel_tabela.cmb_filtro
        self.txt_busca = self.painel_tabela.txt_busca
        self.lbl_contagem = self.painel_tabela.lbl_contagem
        self.btn_expandir = self.painel_tabela.btn_expandir
        self.tabela = self.painel_tabela.tabela

        tab_v.addWidget(self.painel_tabela, 1)
        layout.addWidget(card_tab, 1)

        # Card 3: Arquivos consolidados e exportação
        card_saida = QFrame()
        card_saida.setProperty("class", "Card")
        sai_v = QVBoxLayout(card_saida)
        sai_v.setContentsMargins(14, 8, 14, 8)
        sai_v.setSpacing(6)

        topo_sai = QHBoxLayout()
        topo_sai.setSpacing(8)
        self.lbl_saidas = QLabel("Nenhum certificado gerado ainda.")
        self.lbl_saidas.setProperty("class", "MutedText")
        self.lbl_saidas.setWordWrap(True)

        self.chip_pdf_junto = QLabel("PDF único: Pendente")
        self.chip_pdf_junto.setObjectName("OutputStatusChip")
        self.chip_pdf_junto.setProperty("nivel", "PENDENTE")

        self.chip_ppt_junto = QLabel("PPTX único: Pendente")
        self.chip_ppt_junto.setObjectName("OutputStatusChip")
        self.chip_ppt_junto.setProperty("nivel", "PENDENTE")

        topo_sai.addWidget(self.lbl_saidas, 1)
        topo_sai.addWidget(self.chip_pdf_junto)
        topo_sai.addWidget(self.chip_ppt_junto)
        sai_v.addLayout(topo_sai)

        sai_h = QHBoxLayout()
        sai_h.setSpacing(8)

        self.btn_abrir_pdf = QPushButton("Abrir PDF Único")
        self.btn_abrir_pdf.clicked.connect(lambda: self._abrir(self._caminho_pdf_junto))
        self.btn_salvar_pdf = QPushButton("Salvar PDF Único...")
        self.btn_salvar_pdf.clicked.connect(lambda: self._salvar(self._caminho_pdf_junto, "Arquivo PDF (*.pdf)"))

        self.btn_abrir_ppt = QPushButton("Abrir PPTX Único")
        self.btn_abrir_ppt.clicked.connect(lambda: self._abrir(self._caminho_ppt_junto))
        self.btn_salvar_ppt = QPushButton("Salvar PPTX Único...")
        self.btn_salvar_ppt.clicked.connect(lambda: self._salvar(self._caminho_ppt_junto, "PowerPoint (*.pptx *.pptm)"))

        self.btn_avancar = QPushButton("Avançar para E-mails →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)

        sai_h.addWidget(self.btn_abrir_pdf)
        sai_h.addWidget(self.btn_salvar_pdf)
        sai_h.addWidget(self.btn_abrir_ppt)
        sai_h.addWidget(self.btn_salvar_ppt)
        sai_h.addStretch(1)
        sai_h.addWidget(self.btn_avancar)
        sai_v.addLayout(sai_h)
        layout.addWidget(card_saida)

    def _ajustar_tabela(self) -> None:
        self.painel_tabela.ajustar_tabela()

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        self.atualizar_dados()

    def atualizar_dados(self) -> None:
        if self._pasta_curso is None:
            return

        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        caminho_rel = localizar_primeiro_arquivo(pasta_saida / "relatorio_presencas", (".xlsx",))

        if caminho_rel is None:
            self._df_relatorio = None
            self._df_aptos = pd.DataFrame()
            self._df_nao_aptos = pd.DataFrame()
            self.lbl_resumo_aptos.setText("Nenhum relatório encontrado. Gere o relatório na Aba 3 primeiro.")
        else:
            try:
                self._df_relatorio = carregar_relatorio_presenca(caminho_rel)
                self._df_aptos, self._df_nao_aptos = filtrar_aptos(self._df_relatorio)
                self.lbl_resumo_aptos.setText(
                    f"Convocados: {len(self._df_relatorio)}  |  "
                    f"Aptos para certificação: {len(self._df_aptos)}  |  "
                    f"Não aptos: {len(self._df_nao_aptos)}"
                )
            except Exception as exc:
                self._df_relatorio = None
                self._df_aptos = pd.DataFrame()
                self._df_nao_aptos = pd.DataFrame()
                self.lbl_resumo_aptos.setText(f"Erro ao carregar relatório: {exc}")

        self._renderizar_tabela()
        self._atualizar_saidas_existentes()

    @staticmethod
    def _contar_pdfs(pasta: Path, aptos: pd.DataFrame) -> int:
        esperados = {localizar_certificado_pdf(pasta, str(nome)) for nome in aptos.get("Nome", [])}
        return sum(existe_com_fallback(pdf) for pdf in esperados)

    def _atualizar_saidas_existentes(self, interrompida: bool = False) -> None:
        if self._pasta_curso is None:
            return
        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        quantidade = self._contar_pdfs(pasta_saida / "certificados_pdf", self._df_aptos)
        total = len(self._df_aptos)
        self._caminho_pdf_junto = localizar_primeiro_arquivo(pasta_saida / "certificados_juntos_pdf", (".pdf",))
        self._caminho_ppt_junto = localizar_primeiro_arquivo(pasta_saida / "certificados_juntos_ppt", (".pptx", ".pptm"))

        self.btn_abrir_pdf.setEnabled(self._caminho_pdf_junto is not None)
        self.btn_salvar_pdf.setEnabled(self._caminho_pdf_junto is not None)
        self.btn_abrir_ppt.setEnabled(self._caminho_ppt_junto is not None)
        self.btn_salvar_ppt.setEnabled(self._caminho_ppt_junto is not None)

        self.lbl_saidas.setText(f"PDFs individuais disponíveis: {quantidade} de {total}")

        tem_pdf_junto = self._caminho_pdf_junto is not None
        self.chip_pdf_junto.setText("✓ PDF único pronto" if tem_pdf_junto else "PDF único: pendente")
        self.chip_pdf_junto.setProperty("nivel", "OK" if tem_pdf_junto else "PENDENTE")
        repolish_widget(self.chip_pdf_junto)

        tem_ppt_junto = self._caminho_ppt_junto is not None
        self.chip_ppt_junto.setText("✓ PPTX único pronto" if tem_ppt_junto else "PPTX único: pendente")
        self.chip_ppt_junto.setProperty("nivel", "OK" if tem_ppt_junto else "PENDENTE")
        repolish_widget(self.chip_ppt_junto)

        status_desat = verificar_desatualizacao_certificados(
            self._pasta_curso,
            config=self._cfg,
            raiz=self._raiz_dados,
        )
        desatualizado = bool(status_desat["tem_certificados"] and status_desat["desatualizado"])
        self.geracao_incompleta = interrompida or (
            total > 0 and status_desat["tem_certificados"]
            and (quantidade < total or not tem_pdf_junto or not tem_ppt_junto)
        )
        self._aplicar_estilo_botao_executar(desatualizado=desatualizado or self.geracao_incompleta)
        if desatualizado:
            if status_desat["relatorio_desatualizado"]:
                titulo_aviso = "Etapas anteriores alteradas — regere o relatório (Aba 3) e os certificados"
                texto_btn_banner = "Ir para Aba 3 (Relatório) →"
            else:
                titulo_aviso = "Certificados desatualizados — gere os certificados novamente"
                texto_btn_banner = ""
            self.banner_desatualizado.exibir_aviso(
                titulo=titulo_aviso,
                mensagem=status_desat["mensagem"],
                texto_acao=texto_btn_banner,
            )
        elif self.geracao_incompleta:
            self.banner_desatualizado.exibir_aviso(
                titulo="Geração incompleta",
                mensagem=f"{self.lbl_saidas.text()}. Confira o log e gere os certificados novamente.",
            )
        else:
            self.banner_desatualizado.ocultar()

    def _aplicar_estilo_botao_executar(self, desatualizado: bool) -> None:
        if desatualizado:
            self.btn_executar.setObjectName("WarningPrimaryButton")
            self.btn_executar.setText("Gerar Certificados Novamente")
        else:
            self.btn_executar.setObjectName("PrimaryButton")
            self.btn_executar.setText("Gerar Certificados")
        repolish_widget(self.btn_executar)

    def _obter_pasta_pdf(self) -> Optional[Path]:
        if self._pasta_curso is None:
            return None
        return obter_pasta_saida_curso(self._pasta_curso) / "certificados_pdf"

    def _sincronizar_dialog_expandido(self) -> None:
        if self._dlg_expandido is not None and shiboken6.isValid(self._dlg_expandido):
            self._dlg_expandido.atualizar_conteudo(
                resumo_texto=self.lbl_resumo_aptos.text(),
                df_relatorio=self._df_relatorio,
                df_aptos=self._df_aptos,
                df_nao_aptos=self._df_nao_aptos,
                pasta_pdf=self._obter_pasta_pdf(),
            )

    def _renderizar_tabela(self) -> None:
        self.painel_tabela.definir_dados(
            df_relatorio=self._df_relatorio,
            df_aptos=self._df_aptos,
            df_nao_aptos=self._df_nao_aptos,
            pasta_pdf=self._obter_pasta_pdf(),
        )
        self._sincronizar_dialog_expandido()

    def _ao_expandir_visualizacao(self) -> None:
        if self._df_relatorio is None:
            return
        dlg = _DialogCertificadosExpandido(
            resumo_texto=self.lbl_resumo_aptos.text(),
            df_relatorio=self._df_relatorio,
            df_aptos=self._df_aptos,
            df_nao_aptos=self._df_nao_aptos,
            pasta_pdf=self._obter_pasta_pdf(),
            estado_inicial=self.painel_tabela.obter_estado(),
            parent=self,
        )
        dlg.painel.visualizar_solicitado.connect(
            lambda p: self._visualizar_certificado_individual(p, parent_widget=dlg)
        )
        dlg.painel.baixar_solicitado.connect(
            lambda p: self._baixar_certificado_individual(p, parent_widget=dlg)
        )
        self._dlg_expandido = dlg
        dlg.showMaximized()
        try:
            dlg.exec()
        finally:
            if shiboken6.isValid(dlg):
                self.painel_tabela.aplicar_estado(dlg.painel.obter_estado())
            self._dlg_expandido = None

    def _ao_duplo_clique_linha(self, row: int, _col: int) -> None:
        self.painel_tabela._ao_duplo_clique_linha(row, _col)

    def _visualizar_certificado_individual(self, caminho_pdf: Path, parent_widget: Optional[QWidget] = None) -> None:
        self._abrir(caminho_pdf, parent_widget=parent_widget)

    def _baixar_certificado_individual(self, caminho_pdf: Path, parent_widget: Optional[QWidget] = None) -> None:
        self._salvar(caminho_pdf, "Arquivo PDF (*.pdf)", parent_widget=parent_widget)

    def _abrir(self, caminho: Optional[Path], parent_widget: Optional[QWidget] = None) -> None:
        if caminho is not None:
            abrir_no_sistema(parent_widget or self, caminho)

    def _salvar(self, caminho: Optional[Path], filtro: str, parent_widget: Optional[QWidget] = None) -> None:
        if caminho is not None:
            salvar_copia_como(parent_widget or self, caminho, filtro)

    def atualizar_diagnostico(self, relatorio: Optional[RelatorioDiagnosticoAmbiente]) -> None:
        if relatorio is None:
            self.banner_diagnostico.atualizar_de_itens([], rotulo_padrao_ok="Testar Ambiente")
            return
        itens = [it for it in (relatorio.obter("powerpoint"), relatorio.obter("recursos")) if it is not None]
        self.banner_diagnostico.atualizar_de_itens(itens, rotulo_padrao_ok="Testar Ambiente")

    def _verificar_prereq_certificados(self) -> bool:
        """Verifica rapidamente PowerPoint e permissões antes de iniciar worker."""
        itens = [
            verificar_powerpoint(testar_com=False),
            verificar_recursos_sistema(raiz_dados=self._raiz_dados, pasta_curso=self._pasta_curso),
        ]
        return exibir_bloqueios_se_houver(
            parent=self,
            banner=self.banner_diagnostico,
            itens=itens,
            titulo_alerta="PowerPoint / Ambiente necessário",
            prefixo_alerta="Não é possível emitir os certificados no momento:",
            rotulo_padrao_ok="Testar Ambiente",
        )

    def acao_executar(self) -> None:
        """Executa o fluxo completo: PDFs individuais + PPTX consolidado + PDF único consolidado."""
        if self._pasta_curso is None:
            return

        eh_profundo, _, msg_prof = verificar_profundidade_caminho(self._pasta_curso, LIMITE_CARACTERES_DIRETORIO_CURSO)
        if eh_profundo:
            QMessageBox.warning(self, "Caminho longo detectado", msg_prof)
            return

        if self._df_relatorio is None or self._df_aptos.empty:
            QMessageBox.information(
                self,
                "Nenhum participante apto",
                "Não há participantes aptos no relatório de presença para emitir certificados.",
            )
            return

        modelo_ppt = localizar_modelo_global(self._raiz_dados)
        if modelo_ppt is None or not existe_com_fallback(modelo_ppt):
            QMessageBox.warning(
                self,
                "Modelo não cadastrado",
                "Cadastre o modelo de certificado (.pptx/.pptm) nos Recursos Globais na barra lateral.",
            )
            return

        try:
            config = obter_configuracao(self._pasta_curso)
        except ConfigValidationError as exc:
            QMessageBox.warning(self, "Configurações inválidas", "\n".join(exc.errors))
            return

        if not self._verificar_prereq_certificados():
            return

        pasta_saida = obter_pasta_saida_curso(self._pasta_curso)
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_juntos_pdf = pasta_saida / "certificados_juntos_pdf"
        pasta_juntos_ppt = pasta_saida / "certificados_juntos_ppt"
        pasta_logs = pasta_saida / "logs"

        nome_curso = config.get("NOME_DO_CURSO", self._pasta_curso.name)
        ext_modelo = modelo_ppt.suffix.lower()
        caminho_ppt_junto = pasta_juntos_ppt / obter_nome_arquivo_junto(nome_curso, pasta_juntos_ppt, ext_modelo)
        caminho_pdf_junto = pasta_juntos_pdf / obter_nome_arquivo_junto(nome_curso, pasta_juntos_pdf, ".pdf")

        aptos = self._df_aptos.copy()

        def _tarefa_certificados(on_log=None, on_progress=None, cancel_event=None):
            esvaziar_pasta(pasta_juntos_pdf, (".pdf",))
            esvaziar_pasta(pasta_juntos_ppt, (".pptx", ".pptm"))
            esvaziar_pasta(pasta_pdf, (".pdf",))

            df_res = gerar_todos_certificados(
                df_aptos=aptos,
                modelo_powerpoint=modelo_ppt,
                pasta_ppt=None,
                pasta_pdf=pasta_pdf,
                pasta_logs=pasta_logs,
                config=config,
                caminho_ppt_junto=caminho_ppt_junto,
                salvar_ppt_individual=False,
                on_log=on_log,
                on_progress=on_progress,
                cancel_event=cancel_event,
            )

            if not (cancel_event and cancel_event.is_set()):
                if (
                    len(df_res) != len(aptos)
                    or not df_res["Status"].eq("OK").all()
                    or self._contar_pdfs(pasta_pdf, aptos) != len(aptos)
                ):
                    raise RuntimeError("Nem todos os PDFs individuais foram gerados. Consulte o log de geração.")
                if not existe_com_fallback(caminho_ppt_junto):
                    raise RuntimeError("O PowerPoint consolidado não foi gerado.")
                consolidado = juntar_certificados_pdf(
                    pasta_pdf,
                    caminho_pdf_junto,
                    on_log=on_log,
                    on_progress=on_progress,
                    cancel_event=cancel_event,
                )
                if not existe_com_fallback(consolidado):
                    raise RuntimeError("O PDF consolidado não foi gerado.")

            return df_res

        worker = BaseTaskWorker(_tarefa_certificados, usar_com=True)

        def _interromper():
            self._atualizar_saidas_existentes(interrompida=True)
            self._renderizar_tabela()
            self.certificados_atualizados.emit()
            return f"{self.lbl_saidas.text()}. Confira o log e gere os certificados novamente."

        def _fim_certs(_res):
            self._cfg = registrar_geracao_certificados(self._pasta_curso, self._cfg, raiz=self._raiz_dados)
            self._atualizar_saidas_existentes()
            self._renderizar_tabela()
            self.curso_atualizado.emit(self._cfg)
            self.certificados_atualizados.emit()

        self._executar_worker(
            worker,
            titulo_inicio=f"Gerando certificados para {len(self._df_aptos)} participante(s)...",
            titulo_fim="Certificados individuais e consolidados (PPTX + PDF) gerados!",
            cancelavel=True,
            ao_concluir=_fim_certs,
            ao_interromper=_interromper,
        )
