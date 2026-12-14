"""
Aba 2: Revisão e edição das variáveis pré-preenchidas do curso,
critérios de aprovação e e-mails ignorados.
"""

from pathlib import Path
from typing import Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import obter_caminho_curso_json
from core.caminhos import existe_com_fallback
from core.config import (
    ConfigValidationError,
    CursoConfig,
    DEFAULT_LOCAL_EMISSAO,
    carregar_curso_json,
    corrigir_data_automatica,
    email_parece_valido,
    normalizar_data_flexivel,
    parse_date,
    validar_curso_config,
)
from core.cursos_repo import (
    listar_participantes_conhecidos_curso,
    salvar_curso,
    sincronizar_encontros_e_autopreencher,
)
from gui.widgets.controls import (
    ControladorBotaoSalvar,
    DoubleSpinBoxSemScroll,
    SpinBoxSemScroll,
    aplicar_estado_validacao_campo,
)
from gui.widgets.date_input import CampoDataWidget
from gui.widgets.email_input import ListaEmailsIgnoradosWidget


class TabConfigWidget(QWidget):
    """Aba 2: Formulário estruturado para curso.json com pré-preenchimento automático."""

    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, parent=None, raiz_dados: Optional[Path] = None):
        super().__init__(parent)
        self._raiz_dados = raiz_dados
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._carregando_form = False
        self._valores_carregados: Dict[str, object] = {}
        self._construir_ui()

    def _construir_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFrameShape(QFrame.Shape.NoFrame)

        conteudo = QWidget()
        conteudo.setObjectName("ScrollAreaContent")
        layout = QVBoxLayout(conteudo)
        layout.setContentsMargins(6, 4, 8, 4)
        layout.setSpacing(8)

        # Card 1: Dados Gerais e Emissão
        self.card_gerais = QFrame()
        self.card_gerais.setProperty("class", "Card")
        gerais_v = QVBoxLayout(self.card_gerais)
        gerais_v.setContentsMargins(14, 9, 14, 9)
        gerais_v.setSpacing(6)

        topo_g = QHBoxLayout()
        self.lbl_g = QLabel("Dados Gerais e Emissão do Certificado")
        self.lbl_g.setProperty("class", "SectionHeader")
        self.btn_recalcular_vars = QPushButton("Recalcular pelos CSVs")
        self.btn_recalcular_vars.clicked.connect(self._ao_recalcular)
        topo_g.addWidget(self.lbl_g, 1)
        topo_g.addWidget(self.btn_recalcular_vars)
        gerais_v.addLayout(topo_g)

        grid_g = QGridLayout()
        grid_g.setHorizontalSpacing(10)
        grid_g.setVerticalSpacing(6)

        self.txt_nome_curso = QLineEdit()
        self.spin_carga_horaria = DoubleSpinBoxSemScroll()
        self.spin_carga_horaria.setRange(0.0, 2000.0)
        self.spin_carga_horaria.setDecimals(2)
        self.spin_carga_horaria.setSingleStep(1.0)
        self.spin_carga_horaria.setSuffix(" h")
        self.spin_carga_horaria.setFixedWidth(115)

        self.spin_custo_total = DoubleSpinBoxSemScroll()
        self.spin_custo_total.setRange(0.0, 99999999.99)
        self.spin_custo_total.setDecimals(2)
        self.spin_custo_total.setPrefix("R$ ")
        self.spin_custo_total.setFixedWidth(135)

        datas_row = QHBoxLayout()
        datas_row.setSpacing(8)
        self.txt_data_inicio = CampoDataWidget("DD/MM/AAAA", permitir_vazio=False)
        self.txt_data_fim = CampoDataWidget("Opcional (1 dia)", permitir_vazio=True)
        self.txt_data_emissao = CampoDataWidget("DD/MM/AAAA", permitir_vazio=False)

        self.txt_data_fim.definir_fallback_data(self.txt_data_inicio.text)
        self.txt_data_fim.definir_data_minima(self.txt_data_inicio.text)
        self.txt_data_emissao.definir_fallback_data(
            lambda: self.txt_data_fim.text().strip() or self.txt_data_inicio.text().strip()
        )
        self.txt_data_inicio.editingFinished.connect(self._ao_finalizar_data_inicio)

        self.lbl_data_ini = QLabel("Início:")
        self.lbl_data_fim = QLabel("Fim:")
        self.lbl_data_emi = QLabel("Emissão:")

        datas_row.addWidget(self.lbl_data_ini)
        datas_row.addWidget(self.txt_data_inicio, 1)
        datas_row.addWidget(self.lbl_data_fim)
        datas_row.addWidget(self.txt_data_fim, 1)
        datas_row.addWidget(self.lbl_data_emi)
        datas_row.addWidget(self.txt_data_emissao, 1)
        self._espacador_data_palestra = QWidget()
        self._espacador_data_palestra.setVisible(False)
        datas_row.addWidget(self._espacador_data_palestra, 2)

        self.txt_local_emissao = QLineEdit()
        self.txt_nome_curso.editingFinished.connect(self._ao_finalizar_nome_curso)

        self.lbl_palestrante = QLabel("Palestrante:")
        self.txt_palestrante = QLineEdit()
        self.txt_palestrante.setPlaceholderText("Ex: Maria Silva — SGP/ANM (opcional)")

        self.lbl_observacoes = QLabel("Tema / observação:")
        self.txt_observacoes = QLineEdit()
        self.txt_observacoes.setPlaceholderText("Tema central, público-alvo ou observação para o relatório (opcional)")

        self.lbl_nome_campo = QLabel("Nome oficial do curso:")
        self.lbl_carga_campo = QLabel("Carga horária total:")
        self.lbl_custo_campo = QLabel("Custo total:")
        self.lbl_local_emissao = QLabel("Local de emissão:")
        self.lbl_datas_campo = QLabel("Datas do curso:")

        grid_g.addWidget(self.lbl_nome_campo, 0, 0)
        grid_g.addWidget(self.txt_nome_curso, 0, 1, 1, 5)

        grid_g.addWidget(self.lbl_carga_campo, 1, 0)
        grid_g.addWidget(self.spin_carga_horaria, 1, 1)
        grid_g.addWidget(self.lbl_custo_campo, 1, 2)
        grid_g.addWidget(self.spin_custo_total, 1, 3)
        grid_g.addWidget(self.lbl_local_emissao, 1, 4)
        grid_g.addWidget(self.txt_local_emissao, 1, 5)

        grid_g.addWidget(self.lbl_datas_campo, 2, 0)
        grid_g.addLayout(datas_row, 2, 1, 1, 5)

        grid_g.addWidget(self.lbl_palestrante, 3, 0)
        grid_g.addWidget(self.txt_palestrante, 3, 1, 1, 5)
        grid_g.addWidget(self.lbl_observacoes, 4, 0)
        grid_g.addWidget(self.txt_observacoes, 4, 1, 1, 5)

        self.lbl_palestrante.setVisible(False)
        self.txt_palestrante.setVisible(False)
        self.lbl_observacoes.setVisible(False)
        self.txt_observacoes.setVisible(False)

        grid_g.setColumnStretch(5, 1)
        gerais_v.addLayout(grid_g)

        self.lbl_validacao_gerais = QLabel("")
        self.lbl_validacao_gerais.setWordWrap(True)
        gerais_v.addWidget(self.lbl_validacao_gerais)

        for sinal_campo in (
            self.txt_nome_curso.textChanged,
            self.txt_palestrante.textChanged,
            self.txt_observacoes.textChanged,
            self.spin_carga_horaria.valueChanged,
            self.spin_custo_total.valueChanged,
            self.txt_data_inicio.textChanged,
            self.txt_data_fim.textChanged,
            self.txt_data_emissao.textChanged,
            self.txt_local_emissao.textChanged,
        ):
            sinal_campo.connect(self._atualizar_validacao_campos)

        layout.addWidget(self.card_gerais)

        # Card 2: Critérios de Aprovação
        self.card_criterios = QFrame()
        self.card_criterios.setProperty("class", "Card")
        crit_v = QVBoxLayout(self.card_criterios)
        crit_v.setContentsMargins(14, 9, 14, 9)
        crit_v.setSpacing(6)

        self.lbl_c = QLabel("Critérios de Aprovação")
        self.lbl_c.setProperty("class", "SectionHeader")
        crit_v.addWidget(self.lbl_c)

        self.grid_c = QGridLayout()
        self.grid_c.setHorizontalSpacing(18)
        self.grid_c.setVerticalSpacing(4)

        self.spin_pct_carga = SpinBoxSemScroll()
        self.spin_pct_carga.setRange(0, 100)
        self.spin_pct_carga.setSuffix("%")
        self.spin_pct_carga.setFixedWidth(92)
        self.spin_pct_carga.setToolTip("Percentual mínimo da carga horária total que o participante deve somar.")

        self.spin_pct_encontros = SpinBoxSemScroll()
        self.spin_pct_encontros.setRange(0, 100)
        self.spin_pct_encontros.setSuffix("%")
        self.spin_pct_encontros.setFixedWidth(92)
        self.spin_pct_encontros.setToolTip("Percentual mínimo de encontros com presença validada.")

        self.spin_tempo_min = SpinBoxSemScroll()
        self.spin_tempo_min.setRange(0, 600)
        self.spin_tempo_min.setSuffix(" min")
        self.spin_tempo_min.setFixedWidth(104)
        self.spin_tempo_min.setToolTip("Tempo mínimo na reunião para contabilizar presença naquele encontro.")

        self.lbl_carga_min_titulo = QLabel("Carga mínima:")
        col0_topo = QHBoxLayout()
        col0_topo.setSpacing(6)
        col0_topo.addWidget(self.lbl_carga_min_titulo)
        col0_topo.addWidget(self.spin_pct_carga)
        col0_topo.addStretch(1)

        self.lbl_freq_min_titulo = QLabel("Frequência mínima:")
        col1_topo = QHBoxLayout()
        col1_topo.setSpacing(6)
        col1_topo.addWidget(self.lbl_freq_min_titulo)
        col1_topo.addWidget(self.spin_pct_encontros)
        col1_topo.addStretch(1)

        self.lbl_perm_titulo = QLabel("Permanência mínima/encontro:")
        col2_topo = QHBoxLayout()
        col2_topo.setSpacing(6)
        col2_topo.addWidget(self.lbl_perm_titulo)
        col2_topo.addWidget(self.spin_tempo_min)
        col2_topo.addStretch(1)

        self.lbl_exp_carga = QLabel(
            "Percentual mínimo da carga horária total que o participante deve somar ao longo do curso."
        )
        self.lbl_exp_freq = QLabel(
            "Percentual mínimo de encontros com presença validada (arredondado para cima)."
        )
        self.lbl_exp_perm = QLabel(
            "Tempo mínimo dentro da reunião para que o comparecimento conte como presença no encontro."
        )
        for lbl_exp in (self.lbl_exp_carga, self.lbl_exp_freq, self.lbl_exp_perm):
            lbl_exp.setProperty("class", "MutedText")
            lbl_exp.setStyleSheet("color: #475569; font-size: 8.3pt;")
            lbl_exp.setWordWrap(True)

        self.grid_c.addLayout(col0_topo, 0, 0)
        self.grid_c.addLayout(col1_topo, 0, 1)
        self.grid_c.addLayout(col2_topo, 0, 2)
        self.grid_c.addWidget(self.lbl_exp_carga, 1, 0, Qt.AlignmentFlag.AlignTop)
        self.grid_c.addWidget(self.lbl_exp_freq, 1, 1, Qt.AlignmentFlag.AlignTop)
        self.grid_c.addWidget(self.lbl_exp_perm, 1, 2, Qt.AlignmentFlag.AlignTop)
        self.grid_c.setColumnStretch(0, 1)
        self.grid_c.setColumnStretch(1, 1)
        self.grid_c.setColumnStretch(2, 1)
        crit_v.addLayout(self.grid_c)

        for spin_c in (self.spin_pct_carga, self.spin_pct_encontros, self.spin_tempo_min):
            spin_c.valueChanged.connect(self._atualizar_validacao_campos)

        layout.addWidget(self.card_criterios)

        # Card 3: E-mails Ignorados na Apuração
        self.card_ignorados = QFrame()
        self.card_ignorados.setProperty("class", "Card")
        ign_v = QVBoxLayout(self.card_ignorados)
        ign_v.setContentsMargins(14, 9, 14, 9)
        ign_v.setSpacing(5)

        topo_ign = QHBoxLayout()
        lbl_ign_tit = QLabel("E-mails Ignorados na Apuração")
        lbl_ign_tit.setProperty("class", "SectionHeader")
        self.lbl_qtd_ignorados = QLabel("0 cadastrado(s)")
        self.lbl_qtd_ignorados.setProperty("class", "MutedText")
        topo_ign.addWidget(lbl_ign_tit, 1)
        topo_ign.addWidget(self.lbl_qtd_ignorados)
        ign_v.addLayout(topo_ign)

        self.lbl_ign = QLabel("Organizadores, instrutores e apoio técnico que não devem entrar na apuração ou receber certificado.")
        self.lbl_ign.setProperty("class", "MutedText")
        self.lbl_ign.setWordWrap(True)
        ign_v.addWidget(self.lbl_ign)

        self.txt_ignorar_emails = ListaEmailsIgnoradosWidget()
        self.txt_ignorar_emails.definir_fornecedor_participantes(self._listar_participantes_das_listas)
        self.txt_ignorar_emails.textChanged.connect(self._atualizar_validacao_campos)
        ign_v.addWidget(self.txt_ignorar_emails)
        layout.addWidget(self.card_ignorados)

        layout.addStretch(1)
        self.scroll_area.setWidget(conteudo)
        root.addWidget(self.scroll_area, 1)

        # Rodapé de ações
        rodape = QHBoxLayout()
        rodape.setSpacing(8)
        rodape.addStretch(1)
        self.lbl_feedback_salvar = QLabel("")
        self.btn_salvar = QPushButton("Salvar Configurações")
        self.btn_salvar.setObjectName("SuccessOutlineButton")
        self.btn_salvar.clicked.connect(self.salvar_configuracoes)
        self._ctrl_salvar = ControladorBotaoSalvar(
            self.btn_salvar,
            self.lbl_feedback_salvar,
            texto_base="Salvar Configurações",
            texto_salvo="✓ Salvo!",
        )

        self.btn_avancar = QPushButton("Avançar para Relatório →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self._salvar_e_avancar)

        rodape.addWidget(self.lbl_feedback_salvar)
        rodape.addWidget(self.btn_salvar)
        rodape.addWidget(self.btn_avancar)
        root.addLayout(rodape)

    def _listar_participantes_das_listas(self) -> List[Dict[str, object]]:
        return listar_participantes_conhecidos_curso(self._pasta_curso, raiz=self._raiz_dados)

    def _aplicar_modo_formulario(self, eh_palestra: bool) -> None:
        """Alterna rótulos e visibilidade de campos entre Curso e Palestra."""
        widgets_so_curso = (
            self.lbl_local_emissao,
            self.txt_local_emissao,
            self.lbl_data_ini,
            self.lbl_data_fim,
            self.txt_data_fim,
            self.lbl_data_emi,
            self.txt_data_emissao,
            self.lbl_carga_min_titulo,
            self.spin_pct_carga,
            self.lbl_exp_carga,
            self.lbl_freq_min_titulo,
            self.spin_pct_encontros,
            self.lbl_exp_freq,
        )
        for w in widgets_so_curso:
            w.setVisible(not eh_palestra)

        for w in (self.lbl_palestrante, self.txt_palestrante, self.lbl_observacoes, self.txt_observacoes):
            w.setVisible(eh_palestra)

        self._espacador_data_palestra.setVisible(eh_palestra)
        self.txt_data_inicio.setMaximumWidth(210 if eh_palestra else 16777215)
        self.grid_c.setHorizontalSpacing(0 if eh_palestra else 18)
        self.grid_c.setColumnStretch(0, 0 if eh_palestra else 1)
        self.grid_c.setColumnStretch(1, 0 if eh_palestra else 1)
        self.grid_c.setColumnStretch(2, 1)

        if eh_palestra:
            self.lbl_g.setText("Dados da Palestra")
            self.btn_recalcular_vars.setText("Recalcular pelo CSV")
            self.lbl_nome_campo.setText("Nome da palestra:")
            self.lbl_carga_campo.setText("Duração prevista:")
            self.lbl_datas_campo.setText("Data da palestra:")
            self.lbl_c.setText("Critério de Permanência")
            self.lbl_perm_titulo.setText("Permanência mínima:")
            self.lbl_exp_perm.setText(
                "Tempo mínimo dentro da reunião para classificar como participante válido ('Presente') "
                "em vez de 'Tempo insuficiente'."
            )
            self.lbl_ign.setText(
                "Palestrante, mediadores, organizadores e apoio técnico que não devem entrar na apuração."
            )
            self.btn_avancar.setText("Avançar para Relatório de Desempenho →")
        else:
            self.lbl_g.setText("Dados Gerais e Emissão do Certificado")
            self.btn_recalcular_vars.setText("Recalcular pelos CSVs")
            self.lbl_nome_campo.setText("Nome oficial do curso:")
            self.lbl_carga_campo.setText("Carga horária total:")
            self.lbl_datas_campo.setText("Datas do curso:")
            self.lbl_c.setText("Critérios de Aprovação")
            self.lbl_perm_titulo.setText("Permanência mínima/encontro:")
            self.lbl_exp_perm.setText(
                "Tempo mínimo dentro da reunião para que o comparecimento conte como presença no encontro."
            )
            self.lbl_ign.setText(
                "Organizadores, instrutores e apoio técnico que não devem entrar na apuração ou receber certificado."
            )
            self.btn_avancar.setText("Avançar para Relatório →")

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        trocou_curso = pasta_curso != self._pasta_curso
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        self._aplicar_modo_formulario(bool(cfg.eh_palestra))
        self._carregando_form = True
        try:
            self.txt_nome_curso.setText(cfg.nome_do_curso)
            self.txt_palestrante.setText(cfg.palestrante)
            self.txt_observacoes.setText(cfg.observacoes)
            self.spin_carga_horaria.setValue(float(cfg.carga_horaria or 0.0))
            self.spin_custo_total.setValue(float(cfg.custo_total_em_reais or 0.0))
            self.txt_data_inicio.setText(cfg.data_inicio)
            self.txt_data_fim.setText(cfg.data_fim)
            self.txt_data_emissao.setText(cfg.data_emissao)
            self.txt_local_emissao.setText(cfg.local_emissao or DEFAULT_LOCAL_EMISSAO)

            self.spin_pct_carga.setValue(int(round(float(cfg.percentual_minimo_carga) * 100)))
            self.spin_pct_encontros.setValue(int(round(float(cfg.percentual_minimo_encontros) * 100)))
            self.spin_tempo_min.setValue(int(cfg.tempo_minimo_presenca_minutos))
            self.txt_ignorar_emails.definir_emails(cfg.ignorar_emails, emitir_sinal=False)

            self._valores_carregados = {
                "carga_horaria": round(float(cfg.carga_horaria or 0.0), 2),
                "data_inicio": cfg.data_inicio.strip(),
                "data_fim": cfg.data_fim.strip(),
                "data_emissao": cfg.data_emissao.strip(),
            }
        finally:
            self._carregando_form = False
        if trocou_curso:
            self._ctrl_salvar.resetar()
        self._atualizar_validacao_campos()

    def _atualizar_validacao_campos(self, *_args) -> None:
        """Verifica em tempo real os campos de Dados Gerais e Emissão e destaca pendências."""
        if self._carregando_form:
            return
        erros: List[str] = []
        avisos: List[str] = []
        eh_palestra = bool(self._cfg and self._cfg.eh_palestra)
        tem_encontros = bool(self._cfg and self._cfg.encontros)

        nome = self.txt_nome_curso.text().strip()
        if not nome:
            rot_nome = "Nome da palestra é obrigatório." if eh_palestra else "Nome oficial do curso é obrigatório."
            aplicar_estado_validacao_campo(self.txt_nome_curso, "invalid", rot_nome)
            erros.append("Nome da palestra obrigatório" if eh_palestra else "Nome do curso obrigatório")
        else:
            aplicar_estado_validacao_campo(self.txt_nome_curso, "")

        ch = float(self.spin_carga_horaria.value())
        if ch <= 0.0:
            est_ch = "invalid" if tem_encontros else "warning"
            rot_ch = "Informe uma duração prevista maior que zero." if eh_palestra else "Informe uma carga horária maior que zero."
            aplicar_estado_validacao_campo(self.spin_carga_horaria, est_ch, rot_ch)
            (erros if tem_encontros else avisos).append("Duração > 0 h" if eh_palestra else "Carga horária > 0 h")
        else:
            aplicar_estado_validacao_campo(self.spin_carga_horaria, "")

        dt_ini = None
        s_ini = self.txt_data_inicio.text().strip()
        if not s_ini:
            est_ini = "invalid" if tem_encontros else "warning"
            msg_dt = "Informe a data da palestra (DD/MM/AAAA)." if eh_palestra else "Informe a data de início (DD/MM/AAAA)."
            self.txt_data_inicio.definir_estado_validacao(est_ini, msg_dt)
            (erros if tem_encontros else avisos).append("Data da palestra" if eh_palestra else "Data de início")
        else:
            try:
                dt_ini = parse_date(normalizar_data_flexivel(s_ini))
                self.txt_data_inicio.definir_estado_validacao("")
            except Exception:
                msg_inv = "Data da palestra inválida. Use DD/MM/AAAA." if eh_palestra else "Data de início inválida. Use DD/MM/AAAA."
                self.txt_data_inicio.definir_estado_validacao("invalid", msg_inv)
                erros.append("Data da palestra inválida" if eh_palestra else "Data de início inválida")

        s_emi = ""
        if not eh_palestra:
            s_fim = self.txt_data_fim.text().strip()
            if not s_fim:
                self.txt_data_fim.definir_estado_validacao("")
            else:
                try:
                    dt_fim = parse_date(normalizar_data_flexivel(s_fim))
                    if dt_ini is not None and dt_fim < dt_ini:
                        self.txt_data_fim.definir_estado_validacao(
                            "invalid",
                            f"Data de término ({s_fim}) não pode ser anterior à Data de início ({s_ini}).",
                        )
                        erros.append("Data de término anterior à Data de início")
                    else:
                        self.txt_data_fim.definir_estado_validacao("")
                except Exception:
                    self.txt_data_fim.definir_estado_validacao("invalid", "Data de término inválida. Use DD/MM/AAAA ou deixe vazio.")
                    erros.append("Data de término inválida")

            s_emi = self.txt_data_emissao.text().strip()
            if not s_emi:
                est_emi = "invalid" if tem_encontros else "warning"
                self.txt_data_emissao.definir_estado_validacao(est_emi, "Informe a data de emissão (DD/MM/AAAA).")
                (erros if tem_encontros else avisos).append("Data de emissão")
            else:
                try:
                    parse_date(normalizar_data_flexivel(s_emi))
                    self.txt_data_emissao.definir_estado_validacao("")
                except Exception:
                    self.txt_data_emissao.definir_estado_validacao("invalid", "Data de emissão inválida. Use DD/MM/AAAA.")
                    erros.append("Data de emissão inválida")

            if not self.txt_local_emissao.text().strip():
                aplicar_estado_validacao_campo(
                    self.txt_local_emissao,
                    "warning",
                    f"Se ficar em branco, será usado o padrão '{DEFAULT_LOCAL_EMISSAO}'.",
                )
            else:
                aplicar_estado_validacao_campo(self.txt_local_emissao, "")

        emails_ign = self.txt_ignorar_emails.obter_emails()
        self.lbl_qtd_ignorados.setText(f"{len(emails_ign)} cadastrado(s)")
        emails_ruins = [e for e in emails_ign if not email_parece_valido(e)]
        if emails_ruins:
            aplicar_estado_validacao_campo(
                self.txt_ignorar_emails.tabela,
                "warning",
                f"Verifique o formato de e-mail ignorado: {', '.join(emails_ruins[:3])}",
            )
            avisos.append(f"E-mail ignorado incompleto ({emails_ruins[0]})")
        else:
            aplicar_estado_validacao_campo(self.txt_ignorar_emails.tabela, "")

        if eh_palestra:
            pode_salvar = not erros and ch > 0.0 and bool(s_ini)
        else:
            pode_salvar = not erros and ch > 0.0 and bool(s_ini) and bool(s_emi)
        self._ctrl_salvar.definir_alterado(self.tem_alteracoes_nao_salvas(), habilitado=pode_salvar)
        self.btn_avancar.setEnabled(pode_salvar)

        if erros:
            msg_status = "Corrija: " + " | ".join(erros)
            self.lbl_validacao_gerais.setStyleSheet("color: #C62828; font-size: 9pt; font-weight: 600;")
            self.lbl_validacao_gerais.setText(msg_status)
            self.btn_salvar.setToolTip(msg_status)
            self.btn_avancar.setToolTip(msg_status)
        elif avisos:
            msg_aviso = "Pendente (preenchido ao importar presenças ou manualmente): " + ", ".join(avisos)
            self.lbl_validacao_gerais.setStyleSheet("color: #B45309; font-size: 9pt;")
            self.lbl_validacao_gerais.setText(msg_aviso)
            tip_pend = (
                "Informe duração > 0 h e data válida (ou importe o CSV) para salvar."
                if eh_palestra
                else "Informe carga horária > 0 h e datas válidas (ou importe os CSVs) para salvar."
            )
            self.btn_salvar.setToolTip(tip_pend if not pode_salvar else "")
            self.btn_avancar.setToolTip(tip_pend if not pode_salvar else "")
        else:
            self.lbl_validacao_gerais.setStyleSheet("color: #168821; font-size: 9pt; font-weight: 600;")
            self.lbl_validacao_gerais.setText("✓ Dados da palestra válidos." if eh_palestra else "✓ Dados gerais e datas válidos.")
            self.btn_salvar.setToolTip("")
            self.btn_avancar.setToolTip("")

    def _ao_finalizar_nome_curso(self) -> None:
        limpo = " ".join(self.txt_nome_curso.text().split())
        if not limpo and self._cfg is not None and self._cfg.nome_do_curso.strip():
            limpo = self._cfg.nome_do_curso.strip()
        if limpo != self.txt_nome_curso.text():
            self.txt_nome_curso.setText(limpo)

    def _ao_finalizar_data_inicio(self) -> None:
        s_ini = self.txt_data_inicio.text().strip()
        s_fim = self.txt_data_fim.text().strip()
        if not s_ini or not s_fim:
            return
        try:
            dt_ini = parse_date(normalizar_data_flexivel(s_ini))
            dt_fim = parse_date(normalizar_data_flexivel(s_fim))
            if dt_fim < dt_ini:
                self.txt_data_fim.setText(dt_ini.strftime("%d/%m/%Y"))
        except Exception:
            pass

    def _ao_recalcular(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            snap = self._construir_config_do_formulario() if self._cfg is not None else None
            cfg_novo = sincronizar_encontros_e_autopreencher(self._pasta_curso, forcar_recalculo=True)
            if snap is not None and self._aplicar_campos_nao_csv(snap, cfg_novo):
                salvar_curso(self._pasta_curso, cfg_novo)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit(
                "sucesso",
                "Carga horária, datas e horários recalculados a partir dos CSVs (custo e critérios preservados).",
            )
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao recalcular", str(exc))

    @staticmethod
    def _aplicar_campos_nao_csv(origem: CursoConfig, destino: CursoConfig) -> bool:
        """Preserva no curso recalculado os campos manuais que não vêm dos CSVs (ex.: custo)."""
        alterado = False
        if origem.nome_do_curso.strip() and origem.nome_do_curso != destino.nome_do_curso:
            destino.nome_do_curso = origem.nome_do_curso
            alterado = True
        if origem.palestrante != destino.palestrante:
            destino.palestrante = origem.palestrante
            alterado = True
        if origem.observacoes != destino.observacoes:
            destino.observacoes = origem.observacoes
            alterado = True
        if abs(float(origem.custo_total_em_reais) - float(destino.custo_total_em_reais or 0.0)) > 1e-6:
            destino.custo_total_em_reais = float(origem.custo_total_em_reais)
            alterado = True
        if origem.local_emissao != destino.local_emissao:
            destino.local_emissao = origem.local_emissao
            alterado = True
        if abs(float(origem.percentual_minimo_carga) - float(destino.percentual_minimo_carga)) > 1e-6:
            destino.percentual_minimo_carga = float(origem.percentual_minimo_carga)
            alterado = True
        if abs(float(origem.percentual_minimo_encontros) - float(destino.percentual_minimo_encontros)) > 1e-6:
            destino.percentual_minimo_encontros = float(origem.percentual_minimo_encontros)
            alterado = True
        if int(origem.tempo_minimo_presenca_minutos) != int(destino.tempo_minimo_presenca_minutos):
            destino.tempo_minimo_presenca_minutos = int(origem.tempo_minimo_presenca_minutos)
            alterado = True
        if list(origem.ignorar_emails) != list(destino.ignorar_emails):
            destino.ignorar_emails = list(origem.ignorar_emails)
            alterado = True
        return alterado

    def preservar_campos_nao_csv_em(self, destino: CursoConfig) -> bool:
        """Mescla os campos não-CSV atuais do formulário de Aba 2 sobre um CursoConfig externo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        if self._cfg.id_curso and destino.id_curso and self._cfg.id_curso != destino.id_curso:
            return False
        snap = self._construir_config_do_formulario()
        return self._aplicar_campos_nao_csv(snap, destino)

    @staticmethod
    def _normalizar_data_se_valida(valor: str) -> str:
        limpo = valor.strip()
        if not limpo:
            return ""
        return corrigir_data_automatica(limpo, fallback=limpo)

    def _construir_config_do_formulario(self) -> CursoConfig:
        for spin in (
            self.spin_carga_horaria,
            self.spin_custo_total,
            self.spin_pct_carga,
            self.spin_pct_encontros,
            self.spin_tempo_min,
        ):
            spin.interpretText()

        base = CursoConfig.from_dict(self._cfg.to_dict()) if self._cfg is not None else CursoConfig()

        ch_val = round(float(self.spin_carga_horaria.value()), 2)
        d_ini = self._normalizar_data_se_valida(self.txt_data_inicio.text())
        d_fim = self._normalizar_data_se_valida(self.txt_data_fim.text())
        d_emi = self._normalizar_data_se_valida(self.txt_data_emissao.text())

        editados = set(base.campos_editados_manualmente)
        if abs(ch_val - float(self._valores_carregados.get("carga_horaria", 0.0))) > 1e-6:
            editados.add("carga_horaria")
        if d_ini != self._valores_carregados.get("data_inicio", ""):
            editados.add("data_inicio")
        if d_fim != self._valores_carregados.get("data_fim", ""):
            editados.add("data_fim")
        if d_emi != self._valores_carregados.get("data_emissao", ""):
            editados.add("data_emissao")

        base.nome_do_curso = self.txt_nome_curso.text().strip()
        base.palestrante = self.txt_palestrante.text().strip()
        base.observacoes = self.txt_observacoes.text().strip()
        base.carga_horaria = int(ch_val) if ch_val.is_integer() else ch_val
        base.custo_total_em_reais = round(float(self.spin_custo_total.value()), 2)
        base.data_inicio = d_ini
        if base.eh_palestra:
            base.data_fim = d_ini
            base.data_emissao = ""
            base.local_emissao = ""
        else:
            base.data_fim = d_fim
            base.data_emissao = d_emi
            base.local_emissao = self.txt_local_emissao.text().strip() or DEFAULT_LOCAL_EMISSAO
        base.percentual_minimo_carga = round(self.spin_pct_carga.value() / 100.0, 4)
        base.percentual_minimo_encontros = round(self.spin_pct_encontros.value() / 100.0, 4)
        base.tempo_minimo_presenca_minutos = int(self.spin_tempo_min.value())
        base.ignorar_emails = self.txt_ignorar_emails.obter_emails()
        base.campos_editados_manualmente = sorted(editados)
        return base

    def tem_alteracoes_nao_salvas(self) -> bool:
        """Retorna True se o formulário difere do último CursoConfig carregado/salvo."""
        if self._cfg is None or self._pasta_curso is None:
            return False
        atual = self._construir_config_do_formulario()
        ref = self._cfg
        if ref.eh_palestra:
            return any([
                atual.nome_do_curso != ref.nome_do_curso,
                atual.palestrante != ref.palestrante,
                atual.observacoes != ref.observacoes,
                abs(float(atual.carga_horaria) - float(ref.carga_horaria or 0.0)) > 1e-6,
                abs(float(atual.custo_total_em_reais) - float(ref.custo_total_em_reais or 0.0)) > 1e-6,
                atual.data_inicio != ref.data_inicio,
                int(atual.tempo_minimo_presenca_minutos) != int(ref.tempo_minimo_presenca_minutos),
                atual.ignorar_emails != list(ref.ignorar_emails),
            ])
        return any([
            atual.nome_do_curso != ref.nome_do_curso,
            abs(float(atual.carga_horaria) - float(ref.carga_horaria or 0.0)) > 1e-6,
            abs(float(atual.custo_total_em_reais) - float(ref.custo_total_em_reais or 0.0)) > 1e-6,
            atual.data_inicio != ref.data_inicio,
            atual.data_fim != ref.data_fim,
            atual.data_emissao != ref.data_emissao,
            atual.local_emissao != (ref.local_emissao or DEFAULT_LOCAL_EMISSAO),
            abs(float(atual.percentual_minimo_carga) - float(ref.percentual_minimo_carga)) > 1e-6,
            abs(float(atual.percentual_minimo_encontros) - float(ref.percentual_minimo_encontros)) > 1e-6,
            int(atual.tempo_minimo_presenca_minutos) != int(ref.tempo_minimo_presenca_minutos),
            atual.ignorar_emails != list(ref.ignorar_emails),
        ])

    def salvar_configuracoes(self, exibir_alerta_erro: bool = True) -> bool:
        """Valida o formulário atual e grava em curso.json."""
        if self._pasta_curso is None or self._cfg is None:
            return False

        candidato = self._construir_config_do_formulario()
        try:
            validar_curso_config(candidato)
        except ConfigValidationError as exc:
            if exibir_alerta_erro:
                QMessageBox.warning(self, "Configurações inválidas", "\n".join(exc.errors))
            return False

        caminho_json = obter_caminho_curso_json(self._pasta_curso)
        if existe_com_fallback(caminho_json):
            cfg_disco = carregar_curso_json(caminho_json)
            candidato.assinatura_relatorio = cfg_disco.assinatura_relatorio
            candidato.assinatura_certificados = cfg_disco.assinatura_certificados

        salvar_curso(self._pasta_curso, candidato)
        self.carregar_curso(self._pasta_curso, candidato)
        self._ctrl_salvar.marcar_salvo()
        self.curso_atualizado.emit(candidato)
        rotulo_tipo = "palestra" if candidato.eh_palestra else "curso"
        self.log_solicitado.emit("sucesso", f"Configurações da {rotulo_tipo} '{candidato.nome_do_curso}' salvas.")
        return True

    def _salvar_e_avancar(self) -> None:
        if self.salvar_configuracoes():
            self.avancar_solicitado.emit()
