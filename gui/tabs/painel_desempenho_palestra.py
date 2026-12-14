"""Painel interativo de desempenho, engajamento e participantes para Palestras (Aba 3)."""

from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QSizePolicy,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from gui.widgets.controls import repolish_widget
from gui.widgets.expanded_dialog import DialogVisualizacaoExpandida
from gui.widgets.tables import TabelaMatrizNomeCongelado, ajustar_colunas_tabela


class _CardKpiPalestra(QFrame):
    """Card compacto de indicador-chave de desempenho (KPI) da palestra."""

    def __init__(self, titulo: str, accent: str = "neutral", parent=None):
        super().__init__(parent)
        self.setObjectName("KpiCard")
        self.setProperty("accent", accent)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.setMinimumHeight(68)

        v = QVBoxLayout(self)
        v.setContentsMargins(10, 6, 10, 6)
        v.setSpacing(2)

        self.lbl_titulo = QLabel(titulo)
        self.lbl_titulo.setObjectName("KpiTitle")
        self.lbl_titulo.setWordWrap(True)

        self.lbl_valor = QLabel("-")
        self.lbl_valor.setObjectName("KpiValue")

        self.lbl_sub = QLabel("")
        self.lbl_sub.setObjectName("KpiSub")
        self.lbl_sub.setWordWrap(True)

        v.addWidget(self.lbl_titulo)
        v.addWidget(self.lbl_valor)
        v.addWidget(self.lbl_sub)

    def definir_dados(self, valor: str, subtitulo: str, accent: Optional[str] = None) -> None:
        self.lbl_valor.setText(valor)
        self.lbl_sub.setText(subtitulo)
        if accent is not None and self.property("accent") != accent:
            self.setProperty("accent", accent)
            repolish_widget(self)


class PainelDesempenhoPalestra(QWidget):
    """Painel de desempenho da palestra com cards KPI, engajamento e tabela filtrável."""

    expandir_solicitado = Signal()
    preferencias_alteradas = Signal()

    COLUNAS_BASE = [
        "Nome",
        "UORG",
        "E-mail",
        "Tempo",
        "% Duração",
        "Status",
        "Câmera",
        "Microfone",
        "Mãos",
        "Reações",
    ]
    COLUNAS_COM_CONVIDADO = [
        "Nome",
        "UORG",
        "E-mail",
        "Tempo",
        "% Duração",
        "Status",
        "Convidado",
        "Câmera",
        "Microfone",
        "Mãos",
        "Reações",
    ]
    COLUNAS = COLUNAS_BASE

    def __init__(self, permitir_expandir: bool = True, parent=None):
        super().__init__(parent)
        self._permitir_expandir = permitir_expandir
        self._dados: Dict[str, Any] = {
            "tem_convidados": False,
            "indicadores": {},
            "participantes": [],
            "por_uorg": [],
        }
        self._tempo_min_min: int = 30
        self._tem_relatorio: bool = False
        self._bloqueando_prefs: bool = False
        self._construir_ui()

    def _construir_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(6)

        # 1. Linha de 4 cards KPI
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(8)
        self.card_validos = _CardKpiPalestra("Participantes totais", accent="ok")
        self.card_insuf = _CardKpiPalestra("Abaixo do tempo mínimo", accent="warn")
        self.card_comp = _CardKpiPalestra("Comparecimento", accent="info")
        self.card_retencao = _CardKpiPalestra("Retenção média", accent="info")

        for card in (self.card_validos, self.card_insuf, self.card_comp, self.card_retencao):
            kpi_row.addWidget(card, 1)
        v.addLayout(kpi_row)

        # 2. Faixa compacta de engajamento
        eng_bar = QFrame()
        eng_bar.setObjectName("EngagementBar")
        eng_bar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        eng_row = QHBoxLayout(eng_bar)
        eng_row.setContentsMargins(10, 4, 10, 4)
        eng_row.setSpacing(8)

        lbl_eng_tit = QLabel("Engajamento:")
        lbl_eng_tit.setObjectName("EngagementTitle")
        eng_row.addWidget(lbl_eng_tit)

        self.lbl_eng_camera = QLabel("Câmera: -")
        self.lbl_eng_mic = QLabel("Microfone: -")
        self.lbl_eng_maos = QLabel("Mãos levantadas: -")
        self.lbl_eng_reacoes = QLabel("Reações: -")
        for chip in (self.lbl_eng_camera, self.lbl_eng_mic, self.lbl_eng_maos, self.lbl_eng_reacoes):
            chip.setObjectName("EngagementChip")
            eng_row.addWidget(chip)
        eng_row.addStretch(1)
        v.addWidget(eng_bar)

        # 3. Cabeçalho da tabela + botão expandir
        topo_tab = QHBoxLayout()
        topo_tab.setSpacing(8)
        lbl_tab = QLabel("Participantes da Palestra")
        lbl_tab.setProperty("class", "SectionHeader")

        self.lbl_contagem = QLabel("")
        self.lbl_contagem.setProperty("class", "MutedText")

        topo_tab.addWidget(lbl_tab)
        topo_tab.addWidget(self.lbl_contagem, 1)

        self.btn_expandir: Optional[QPushButton] = None
        if self._permitir_expandir:
            self.btn_expandir = QPushButton("Expandir Visualização ⤢")
            self.btn_expandir.setToolTip(
                "Abre o painel de desempenho e participantes em uma janela ampliada"
            )
            self.btn_expandir.setEnabled(False)
            self.btn_expandir.clicked.connect(self.expandir_solicitado.emit)
            topo_tab.addWidget(self.btn_expandir)

        v.addLayout(topo_tab)

        # 4. Barra de busca, filtros e legenda compacta
        filtros_row = QHBoxLayout()
        filtros_row.setSpacing(6)

        self.txt_busca = QLineEdit()
        self.txt_busca.setPlaceholderText("Buscar por nome, UORG ou e-mail...")
        self.txt_busca.setMinimumWidth(140)
        self.txt_busca.textChanged.connect(self._ao_alterar_filtro)

        self.cmb_filtro_status = QComboBox()
        self.cmb_filtro_status.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)
        self.cmb_filtro_status.setMinimumWidth(130)
        self.cmb_filtro_origem = QComboBox()
        self.cmb_filtro_origem.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)
        self.cmb_filtro_origem.setMinimumWidth(122)
        self.cmb_filtro_origem.addItem("Origem: Todas", "TODOS")
        self.cmb_filtro_origem.addItem("Convidados", "Sim")
        self.cmb_filtro_origem.addItem("Não convidados", "Não")
        self.cmb_filtro_origem.setVisible(False)
        self._atualizar_opcoes_filtro(tem_convidados=False)
        self.cmb_filtro_status.currentIndexChanged.connect(self._ao_alterar_filtro)
        self.cmb_filtro_origem.currentIndexChanged.connect(self._ao_alterar_filtro)

        self.chk_exibir_email = QCheckBox("Exibir E-mail")
        self.chk_exibir_email.setChecked(True)
        self.chk_exibir_email.setToolTip("Oculte a coluna E-mail temporariamente para ganhar largura na tabela")
        self.chk_exibir_email.toggled.connect(self._ao_alterar_filtro)

        self.chip_presente = self._criar_chip_legenda("● Presente", "#168821", "#F0FDF4", "#BBF7D0")
        self.chip_insuf = self._criar_chip_legenda("● Tempo insuficiente", "#9C6500", "#FEF3C7", "#FDE68A")
        self.chip_ausente = self._criar_chip_legenda("● Ausente", "#C62828", "#FEF2F2", "#FECACA")

        filtros_row.addWidget(self.txt_busca, 1)
        filtros_row.addWidget(self.cmb_filtro_status, 0)
        filtros_row.addWidget(self.cmb_filtro_origem, 0)
        filtros_row.addWidget(self.chk_exibir_email, 0)
        v.addLayout(filtros_row)

        legenda_row = QHBoxLayout()
        legenda_row.setSpacing(6)
        lbl_dica_pal = QLabel("A coluna Nome permanece fixa ao rolar horizontalmente.")
        lbl_dica_pal.setProperty("class", "MutedText")
        legenda_row.addWidget(lbl_dica_pal, 1)
        legenda_row.addWidget(self.chip_presente)
        legenda_row.addWidget(self.chip_insuf)
        legenda_row.addWidget(self.chip_ausente)
        v.addLayout(legenda_row)

        # 5. Tabela de participantes
        self.tabela_participantes = TabelaMatrizNomeCongelado(0, len(self.COLUNAS))
        self.tabela_participantes.setHorizontalHeaderLabels(self.COLUNAS)
        self.tabela_participantes.setAlternatingRowColors(True)
        self.tabela_participantes.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tabela_participantes.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela_participantes.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.tabela_participantes.verticalHeader().setVisible(False)
        self.tabela_participantes.setMinimumHeight(155)
        v.addWidget(self.tabela_participantes, 1)

        self._atualizar_kpis()

    @staticmethod
    def _criar_chip_legenda(texto: str, cor_txt: str, cor_bg: str, cor_bd: str) -> QLabel:
        chip = QLabel(texto)
        chip.setStyleSheet(
            f"color: {cor_txt}; background-color: {cor_bg}; border: 1px solid {cor_bd}; "
            "border-radius: 9px; padding: 1px 7px; font-size: 7.8pt; font-weight: 600;"
        )
        return chip

    def _atualizar_opcoes_filtro(self, tem_convidados: bool) -> None:
        atual = self.cmb_filtro_status.currentData()
        self.cmb_filtro_status.blockSignals(True)
        self.cmb_filtro_status.clear()
        self.cmb_filtro_status.addItem("Todos os status", "TODOS")
        self.cmb_filtro_status.addItem("Presente", "Presente")
        self.cmb_filtro_status.addItem("Tempo insuficiente", "Tempo insuficiente")
        if tem_convidados:
            self.cmb_filtro_status.addItem("Ausente", "Ausente")
        idx = self.cmb_filtro_status.findData(atual)
        self.cmb_filtro_status.setCurrentIndex(idx if idx >= 0 else 0)
        self.cmb_filtro_status.blockSignals(False)

        self.cmb_filtro_origem.setVisible(tem_convidados)
        if not tem_convidados:
            self.cmb_filtro_origem.blockSignals(True)
            self.cmb_filtro_origem.setCurrentIndex(0)
            self.cmb_filtro_origem.blockSignals(False)

    def _ao_alterar_filtro(self, *_args) -> None:
        self.renderizar()
        if not self._bloqueando_prefs:
            self.preferencias_alteradas.emit()

    def definir_dados(
        self,
        dados: Dict[str, Any],
        tempo_min_min: int = 30,
        tem_relatorio: bool = True,
    ) -> None:
        self._dados = dados or {
            "tem_convidados": False,
            "indicadores": {},
            "participantes": [],
            "por_uorg": [],
        }
        self._tempo_min_min = int(tempo_min_min or 0)
        self._tem_relatorio = bool(tem_relatorio)
        if self.btn_expandir is not None:
            self.btn_expandir.setEnabled(self._tem_relatorio)

        tem_conv = bool(self._dados.get("tem_convidados"))
        self.chip_ausente.setVisible(tem_conv or not self._tem_relatorio)
        self._atualizar_opcoes_filtro(tem_convidados=tem_conv)
        self._atualizar_kpis()
        self.renderizar()

    def _atualizar_kpis(self) -> None:
        if not self._tem_relatorio:
            self.card_validos.definir_dados("-", f"≥ {self._tempo_min_min} min de permanência", accent="ok")
            self.card_insuf.definir_dados("-", f"< {self._tempo_min_min} min na reunião", accent="warn")
            self.card_comp.definir_dados("-", "Aguardando geração", accent="neutral")
            self.card_retencao.definir_dados("-", "Tempo médio e duração", accent="info")
            self.lbl_eng_camera.setText("Câmera: -")
            self.lbl_eng_mic.setText("Microfone: -")
            self.lbl_eng_maos.setText("Mãos levantadas: -")
            self.lbl_eng_reacoes.setText("Reações: -")
            return

        ind = self._dados.get("indicadores", {})
        parts = self._dados.get("participantes", [])
        tem_conv = bool(self._dados.get("tem_convidados"))

        totais = int(
            ind.get(
                "Participantes totais",
                ind.get("Participantes válidos", sum(1 for p in parts if p.get("status") == "Presente")),
            )
        )
        insuf = int(ind.get("Entradas abaixo do tempo mínimo", sum(1 for p in parts if p.get("status") == "Tempo insuficiente")))
        ausentes = sum(1 for p in parts if p.get("status") == "Ausente")
        nao_conv = int(
            ind.get(
                "Participantes não convidados",
                ind.get(
                    "Participantes não convidados (válidos)",
                    sum(1 for p in parts if p.get("status") == "Presente" and p.get("convidado") == "Não"),
                ),
            )
        )
        conv_presentes = sum(
            1 for p in parts if p.get("status") == "Presente" and p.get("convidado", "Sim") != "Não"
        )

        if tem_conv and nao_conv > 0:
            sub_totais = f"{conv_presentes} conv. • {nao_conv} não conv."
        else:
            sub_totais = f"≥ {self._tempo_min_min} min de permanência"
        self.card_validos.definir_dados(str(totais), sub_totais, accent="ok")
        self.card_insuf.definir_dados(str(insuf), f"entradas < {self._tempo_min_min} min", accent="warn")

        if tem_conv:
            total_pessoas = len(parts)
            taxa_comp = float(
                ind.get(
                    "Taxa de comparecimento",
                    (totais / total_pessoas) if total_pessoas > 0 else 0.0,
                )
            )
            self.card_comp.definir_dados(
                f"{taxa_comp * 100:.1f}%",
                f"{totais} de {total_pessoas} pessoas • {ausentes} ausente(s)",
                accent="info",
            )
        else:
            self.card_comp.definir_dados("Aberta", "Sem lista de convidados", accent="neutral")

        taxa_ret = float(ind.get("Taxa média de retenção", 0.0))
        tm_txt = str(ind.get("Tempo médio de participação", "00:00:00"))
        dur_real = str(ind.get("Duração realizada", "00:00:00"))
        self.card_retencao.definir_dados(
            f"{taxa_ret * 100:.1f}%",
            f"Médio {tm_txt} • Dur. {dur_real}",
            accent="info",
        )

        pct_cam = float(ind.get("Participações com Câmera", 0.0))
        pct_mic = float(ind.get("Participações com Microfone", 0.0))
        maos = int(ind.get("Total de mãos levantadas", 0))
        reacoes = int(ind.get("Total de reações", 0))
        self.lbl_eng_camera.setText(f"Câmera: {pct_cam * 100:.1f}%")
        self.lbl_eng_mic.setText(f"Microfone: {pct_mic * 100:.1f}%")
        self.lbl_eng_maos.setText(f"Mãos levantadas: {maos}")
        self.lbl_eng_reacoes.setText(f"Reações: {reacoes}")

    def obter_estado(self) -> Dict[str, Any]:
        return {
            "busca": self.txt_busca.text(),
            "status_filtro": self.cmb_filtro_status.currentData(),
            "origem_filtro": self.cmb_filtro_origem.currentData(),
            "exibir_email": self.chk_exibir_email.isChecked(),
        }

    def aplicar_estado(self, estado: Dict[str, Any], renderizar_agora: bool = True) -> None:
        self._bloqueando_prefs = True
        try:
            for w in (self.txt_busca, self.cmb_filtro_status, self.cmb_filtro_origem, self.chk_exibir_email):
                w.blockSignals(True)
            self.txt_busca.setText(str(estado.get("busca", "")))
            alvo_status = estado.get("status_filtro", "TODOS")
            idx = self.cmb_filtro_status.findData(alvo_status)
            self.cmb_filtro_status.setCurrentIndex(idx if idx >= 0 else 0)
            alvo_origem = estado.get("origem_filtro", "TODOS")
            idx_orig = self.cmb_filtro_origem.findData(alvo_origem)
            self.cmb_filtro_origem.setCurrentIndex(idx_orig if idx_orig >= 0 else 0)
            self.chk_exibir_email.setChecked(bool(estado.get("exibir_email", True)))
        finally:
            for w in (self.txt_busca, self.cmb_filtro_status, self.cmb_filtro_origem, self.chk_exibir_email):
                w.blockSignals(False)
            self._bloqueando_prefs = False
        if renderizar_agora:
            self.renderizar()

    def _passa_filtro(self, p: Dict[str, Any]) -> bool:
        termo = self.txt_busca.text().strip().lower()
        if termo:
            alvo = f"{p.get('nome', '')} {p.get('uorg', '')} {p.get('email', '')}".lower()
            if termo not in alvo:
                return False
        status_alvo = self.cmb_filtro_status.currentData()
        if status_alvo and status_alvo != "TODOS":
            if str(p.get("status", "")) != str(status_alvo):
                return False
        if self._dados.get("tem_convidados"):
            origem_alvo = self.cmb_filtro_origem.currentData()
            if origem_alvo and origem_alvo != "TODOS":
                if str(p.get("convidado", "")) != str(origem_alvo):
                    return False
        return True

    def renderizar(self) -> None:
        todos: List[Dict[str, Any]] = self._dados.get("participantes", [])
        filtrados = [p for p in todos if self._passa_filtro(p)]
        exibir_email = self.chk_exibir_email.isChecked()
        exibir_convidado = bool(self._dados.get("tem_convidados"))
        colunas = self.COLUNAS_COM_CONVIDADO if exibir_convidado else self.COLUNAS_BASE

        if not self._tem_relatorio or not todos:
            self.lbl_contagem.setText("")
        elif len(filtrados) == len(todos):
            self.lbl_contagem.setText(f"({len(todos)} participante(s))")
        else:
            self.lbl_contagem.setText(f"({len(filtrados)} de {len(todos)} exibidos)")

        self.tabela_participantes.clear()
        self.tabela_participantes.setColumnCount(len(colunas))
        self.tabela_participantes.setHorizontalHeaderLabels(colunas)
        self.tabela_participantes.setRowCount(0)

        fonte_negrito = QFont()
        fonte_negrito.setBold(True)
        fonte_italico = QFont()
        fonte_italico.setBold(True)
        fonte_italico.setItalic(True)

        for p in filtrados:
            row = self.tabela_participantes.rowCount()
            self.tabela_participantes.insertRow(row)

            item_nome = QTableWidgetItem(str(p.get("nome", "")))
            item_nome.setToolTip(str(p.get("nome", "")))
            item_uorg = QTableWidgetItem(str(p.get("uorg", "")))
            item_uorg.setToolTip(str(p.get("uorg", "")))
            item_email = QTableWidgetItem(str(p.get("email", "")))
            item_email.setToolTip(str(p.get("email", "")))

            item_tempo = QTableWidgetItem(str(p.get("tempo", "00:00:00")))
            item_pct = QTableWidgetItem(f"{float(p.get('pct_duracao', 0.0)) * 100:.1f}%")
            status_txt = str(p.get("status", ""))
            item_status = QTableWidgetItem(status_txt)
            item_cam = QTableWidgetItem(str(p.get("camera", "Não")))
            item_mic = QTableWidgetItem(str(p.get("microfone", "Não")))
            item_maos = QTableWidgetItem(str(int(p.get("maos", 0))))
            item_reac = QTableWidgetItem(str(int(p.get("reacoes", 0))))

            centrais = [item_tempo, item_pct, item_status, item_cam, item_mic, item_maos, item_reac]

            if status_txt == "Presente":
                item_status.setForeground(QColor("#168821"))
                item_status.setBackground(QColor("#E8F5E9"))
                item_status.setFont(fonte_negrito)
            elif status_txt == "Tempo insuficiente":
                item_status.setForeground(QColor("#9C6500"))
                item_status.setBackground(QColor("#FEF3C7"))
                item_status.setFont(fonte_italico)
            else:
                item_status.setForeground(QColor("#C62828"))
                item_status.setBackground(QColor("#FFEBEE"))
                item_status.setFont(fonte_negrito)

            valores = [
                item_nome,
                item_uorg,
                item_email,
                item_tempo,
                item_pct,
                item_status,
            ]
            if exibir_convidado:
                conv_txt = str(p.get("convidado", "") or "-")
                item_conv = QTableWidgetItem(conv_txt)
                centrais.append(item_conv)
                if conv_txt == "Não":
                    item_conv.setForeground(QColor("#155EEF"))
                    item_conv.setBackground(QColor("#EFF6FF"))
                    item_conv.setFont(fonte_negrito)
                    item_conv.setToolTip("Participante acessou via link (não estava na lista de convidados)")
                valores.append(item_conv)

            for it in centrais:
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            valores.extend([item_cam, item_mic, item_maos, item_reac])
            for col_idx, it in enumerate(valores):
                self.tabela_participantes.setItem(row, col_idx, it)

        self.tabela_participantes.setColumnHidden(2, not exibir_email)
        larguras_min = (
            {0: 190, 1: 120, 2: 155, 3: 88, 4: 88, 5: 125, 6: 90, 7: 72, 8: 82, 9: 68, 10: 74}
            if exibir_convidado
            else {0: 195, 1: 125, 2: 160, 3: 88, 4: 88, 5: 125, 6: 72, 7: 82, 8: 68, 9: 74}
        )
        ajustar_colunas_tabela(
            self.tabela_participantes,
            larguras_minimas=larguras_min,
            larguras_maximas={0: 255, 1: 220, 2: 210},
            col_expandir=0,
            altura_linha=30,
        )
        self.tabela_participantes.sincronizar_coluna_congelada()


class DialogDesempenhoPalestraExpandido(DialogVisualizacaoExpandida):
    """Janela ampliada para conferência completa dos indicadores e participantes da palestra."""

    def __init__(
        self,
        dados: Dict[str, Any],
        resumo_texto: str,
        tempo_min_min: int,
        tem_relatorio: bool,
        estado_inicial: Dict[str, Any],
        parent=None,
    ):
        painel = PainelDesempenhoPalestra(permitir_expandir=False)
        super().__init__(
            "Desempenho e Participantes da Palestra — ANM",
            resumo_texto,
            painel,
            mostrar_status_extra=False,
            parent=parent,
        )
        self.painel.definir_dados(dados, tempo_min_min=tempo_min_min, tem_relatorio=tem_relatorio)
        self.painel.aplicar_estado(estado_inicial, renderizar_agora=True)

    def atualizar_conteudo(
        self,
        dados: Dict[str, Any],
        resumo_texto: str,
        tempo_min_min: int,
        tem_relatorio: bool,
    ) -> None:
        self.lbl_resumo.setText(resumo_texto)
        self.painel.definir_dados(dados, tempo_min_min=tempo_min_min, tem_relatorio=tem_relatorio)
