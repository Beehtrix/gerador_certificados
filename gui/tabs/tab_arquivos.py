"""
Aba 1: Importação de arquivos de entrada (arrastar-e-soltar) e configuração
individual de Horário de Início e Horário de Fim por lista de presença.
"""

from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.app_paths import obter_pasta_convidados_curso
from core.config import (
    CursoConfig,
    corrigir_horario_automatico,
    corrigir_intervalo_horarios,
    parse_time,
)
from core.cursos_repo import (
    ResumoImportacaoPresencas,
    aplicar_horario_para_todos_encontros,
    atualizar_horario_encontro,
    importar_convidados,
    importar_listas_presenca,
    remover_convidados,
    remover_lista_presenca,
    sincronizar_encontros_e_autopreencher,
)
from core.presenca import segundos_em_formato_hh_mm_ss
from core.validator import listar_arquivos_validos
from gui.widgets.tables import (
    TabelaAutoExpansivel,
    ajustar_altura_tabela_por_linhas,
    ajustar_colunas_tabela,
    criar_botao_acao_tabela,
)
from gui.widgets.drop_zone import DropZoneWidget
from gui.widgets.time_input import CampoHorarioWidget


class TabArquivosWidget(QWidget):
    """Aba 1: Convidados, listas de presença e tabela editável de horários por encontro."""

    curso_atualizado = Signal(object)
    log_solicitado = Signal(str, str)
    avancar_solicitado = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pasta_curso: Optional[Path] = None
        self._cfg: Optional[CursoConfig] = None
        self._preenchendo_tabela = False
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
        layout.setContentsMargins(2, 2, 8, 4)
        layout.setSpacing(10)

        # 1. Áreas de Arrastar e Soltar
        card_entradas = QFrame()
        card_entradas.setProperty("class", "Card")
        ent_layout = QVBoxLayout(card_entradas)
        ent_layout.setContentsMargins(12, 8, 12, 8)
        ent_layout.setSpacing(6)

        self.lbl_tit_entradas = QLabel("Arquivos de Entrada do Curso")
        self.lbl_tit_entradas.setProperty("class", "SectionHeader")
        self.lbl_sub_entradas = QLabel(
            "Arraste os arquivos do Teams para pré-preencher carga horária, datas e horários dos encontros."
        )
        self.lbl_sub_entradas.setProperty("class", "MutedText")
        self.lbl_sub_entradas.setWordWrap(True)
        ent_layout.addWidget(self.lbl_tit_entradas)
        ent_layout.addWidget(self.lbl_sub_entradas)

        drops_row = QHBoxLayout()
        drops_row.setSpacing(10)

        self.drop_convidados = DropZoneWidget(
            titulo="Lista de Convidados (.csv)",
            extensoes=(".csv",),
            dica="Arraste o CSV de convocados do Teams ou clique aqui",
            multiplos=False,
            permitir_limpar=True,
        )
        self.drop_convidados.arquivos_selecionados.connect(self._ao_importar_convidados)
        self.drop_convidados.limpar_solicitado.connect(self._ao_remover_convidados)

        self.drop_presencas = DropZoneWidget(
            titulo="Listas de Presença (.csv / .tsv)",
            extensoes=(".csv", ".tsv", ".txt"),
            dica="Arraste uma ou várias listas de encontros do Teams",
            multiplos=True,
            permitir_limpar=False,
        )
        self.drop_presencas.arquivos_selecionados.connect(self._ao_importar_presencas)

        drops_row.addWidget(self.drop_convidados, 1)
        drops_row.addWidget(self.drop_presencas, 1)
        ent_layout.addLayout(drops_row)
        layout.addWidget(card_entradas)

        # 2. Tabela de encontros e horários individuais
        card_encontros = QFrame()
        card_encontros.setProperty("class", "Card")
        enc_layout = QVBoxLayout(card_encontros)
        enc_layout.setContentsMargins(12, 8, 12, 8)
        enc_layout.setSpacing(6)

        topo_enc = QHBoxLayout()
        self.lbl_tit_encontros = QLabel("Encontros Detectados e Horários Individuais")
        self.lbl_tit_encontros.setProperty("class", "SectionHeader")
        self.btn_recalcular = QPushButton("Recalcular pelos CSVs")
        self.btn_recalcular.clicked.connect(self._ao_recalcular_resumos)
        topo_enc.addWidget(self.lbl_tit_encontros, 1)
        topo_enc.addWidget(self.btn_recalcular)
        enc_layout.addLayout(topo_enc)

        self.widget_lote = QWidget()
        lote_enc = QHBoxLayout(self.widget_lote)
        lote_enc.setContentsMargins(0, 0, 0, 0)
        lote_enc.setSpacing(6)
        lbl_lote = QLabel("Aplicar horário em lote:")
        lbl_lote.setProperty("class", "MutedText")
        lbl_lote_ini = QLabel("Início:")
        lbl_lote_ini.setProperty("class", "MutedText")
        self.txt_todos_ini = CampoHorarioWidget(placeholder="HH:MM (08:00)", alinhamento=Qt.AlignmentFlag.AlignLeft)
        self.txt_todos_ini.setFixedWidth(148)
        self.txt_todos_ini.textChanged.connect(self._atualizar_estado_lote)
        lbl_lote_fim = QLabel("Fim:")
        lbl_lote_fim.setProperty("class", "MutedText")
        self.txt_todos_fim = CampoHorarioWidget(placeholder="HH:MM (12:00)", alinhamento=Qt.AlignmentFlag.AlignLeft)
        self.txt_todos_fim.setFixedWidth(148)
        self.txt_todos_fim.textChanged.connect(self._atualizar_estado_lote)

        self.btn_aplicar_todos = QPushButton("Aplicar a todos")
        self.btn_aplicar_todos.setEnabled(False)
        self.btn_aplicar_todos.clicked.connect(self._ao_aplicar_todos)

        lote_enc.addWidget(lbl_lote)
        lote_enc.addWidget(lbl_lote_ini)
        lote_enc.addWidget(self.txt_todos_ini)
        lote_enc.addSpacing(4)
        lote_enc.addWidget(lbl_lote_fim)
        lote_enc.addWidget(self.txt_todos_fim)
        lote_enc.addWidget(self.btn_aplicar_todos)
        lote_enc.addStretch(1)
        enc_layout.addWidget(self.widget_lote)

        self.lbl_dica_h = QLabel(
            "Os horários vêm pré-preenchidos da Seção 1 (Resumo). "
            "Digite no padrão HH:MM (ex.: 08:30) ou clique nas setas ↑/↓ — intervalos e limites são ajustados automaticamente."
        )
        self.lbl_dica_h.setProperty("class", "MutedText")
        self.lbl_dica_h.setWordWrap(True)
        enc_layout.addWidget(self.lbl_dica_h)

        self.tabela_encontros = TabelaAutoExpansivel(0, 7)
        self.tabela_encontros.setHorizontalHeaderLabels([
            "Encontro",
            "Arquivo",
            "Data",
            "Tempo Médio",
            "Horário Início",
            "Horário Fim",
            "Ação",
        ])
        self.tabela_encontros.setAlternatingRowColors(True)
        self.tabela_encontros.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela_encontros.verticalHeader().setVisible(False)
        self.tabela_encontros.verticalHeader().setDefaultSectionSize(38)
        self.tabela_encontros.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tabela_encontros.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.tabela_encontros.redimensionada.connect(self._ajustar_altura_tabela_encontros)
        self.tabela_encontros.itemChanged.connect(self._ao_editar_celula_horario)

        enc_layout.addWidget(self.tabela_encontros)
        layout.addWidget(card_encontros)
        layout.addStretch(1)

        self.scroll_area.setWidget(conteudo)
        root.addWidget(self.scroll_area, 1)

        # Rodapé de navegação
        rodape = QHBoxLayout()
        rodape.addStretch(1)
        self.btn_avancar = QPushButton("Avançar para Dados e Critérios →")
        self.btn_avancar.setObjectName("PrimaryButton")
        self.btn_avancar.clicked.connect(self.avancar_solicitado.emit)
        rodape.addWidget(self.btn_avancar)
        root.addLayout(rodape)

        self._ajustar_altura_tabela_encontros()

    def _ajustar_altura_tabela_encontros(self) -> None:
        if not shiboken6.isValid(self) or not hasattr(self, "tabela_encontros"):
            return
        tbl = self.tabela_encontros
        if tbl.isVisible() and tbl.viewport().width() > 0 and tbl.columnCount() == 7:
            larg_vp = tbl.viewport().width()
            outras = sum(tbl.columnWidth(c) for c in range(7) if c != 1)
            larg_arq = max(135, larg_vp - outras)
            if tbl.columnWidth(1) != larg_arq:
                tbl.setColumnWidth(1, larg_arq)
        ajustar_altura_tabela_por_linhas(
            tbl,
            altura_linha=38,
            min_linhas_vazias=2,
        )

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._ajustar_altura_tabela_encontros()
        QTimer.singleShot(0, self._ajustar_altura_tabela_encontros)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._ajustar_altura_tabela_encontros()

    def carregar_curso(self, pasta_curso: Path, cfg: CursoConfig) -> None:
        self._pasta_curso = pasta_curso
        self._cfg = cfg
        eh_palestra = bool(cfg.eh_palestra)

        if eh_palestra:
            self.lbl_tit_entradas.setText("Arquivos de Entrada da Palestra")
            self.lbl_sub_entradas.setText(
                "Arraste a lista de presença do Teams (1 arquivo) para pré-preencher a data, duração prevista e horário."
            )
            self.drop_convidados.definir_configuracao(
                titulo="Lista de Convidados / Inscritos (.csv) — Opcional",
                dica="Opcional: lista ausentes e mantém quem acessou via link",
                multiplos=False,
            )
            self.drop_presencas.definir_configuracao(
                titulo="Lista de Presença do Teams (.csv / .tsv) — Obrigatória",
                dica="Arraste 1 arquivo (enviar outro substitui o anterior)",
                multiplos=False,
            )
            self.lbl_tit_encontros.setText("Lista de Presença Carregada e Recorte de Horário")
            self.btn_recalcular.setText("Recalcular pelo CSV")
            self.widget_lote.setVisible(False)
            self.lbl_dica_h.setText(
                "Os horários vêm pré-preenchidos da Seção 1 (Resumo). "
                "Ajuste Horário Início / Fim no padrão HH:MM para descartar tempo de sala aberta antes ou depois da palestra."
            )
            self.tabela_encontros.setHorizontalHeaderLabels([
                "Evento", "Arquivo", "Data", "Tempo Médio", "Horário Início", "Horário Fim", "Ação"
            ])
            self.btn_avancar.setText("Avançar para Configurações →")
        else:
            self.lbl_tit_entradas.setText("Arquivos de Entrada do Curso")
            self.lbl_sub_entradas.setText(
                "Arraste os arquivos do Teams para pré-preencher carga horária, datas e horários dos encontros."
            )
            self.drop_convidados.definir_configuracao(
                titulo="Lista de Convidados (.csv)",
                dica="Arraste o CSV de convocados do Teams ou clique aqui",
                multiplos=False,
            )
            self.drop_presencas.definir_configuracao(
                titulo="Listas de Presença (.csv / .tsv)",
                dica="Arraste uma ou várias listas de encontros do Teams",
                multiplos=True,
            )
            self.lbl_tit_encontros.setText("Encontros Detectados e Horários Individuais")
            self.btn_recalcular.setText("Recalcular pelos CSVs")
            self.widget_lote.setVisible(True)
            self.lbl_dica_h.setText(
                "Os horários vêm pré-preenchidos da Seção 1 (Resumo). "
                "Digite no padrão HH:MM (ex.: 08:30) ou clique nas setas ↑/↓ — intervalos e limites são ajustados automaticamente."
            )
            self.tabela_encontros.setHorizontalHeaderLabels([
                "Encontro", "Arquivo", "Data", "Tempo Médio", "Horário Início", "Horário Fim", "Ação"
            ])
            self.btn_avancar.setText("Avançar para Dados e Critérios →")

        # Estado da lista de convidados
        pasta_conv = obter_pasta_convidados_curso(pasta_curso)
        csvs_conv = listar_arquivos_validos(pasta_conv, (".csv",))
        if csvs_conv:
            nome_exibir = cfg.convidados_nome_original or csvs_conv[0].name
            self.drop_convidados.definir_carregado(f"Importado: {nome_exibir}")
        elif eh_palestra:
            self.drop_convidados.definir_opcional("Opcional — palestra aberta se não informada")
        else:
            self.drop_convidados.definir_pendente()

        # Estado das listas de presença
        qtd = len(cfg.encontros)
        if qtd > 0:
            if eh_palestra:
                self.drop_presencas.definir_carregado(
                    f"Importado: {cfg.encontros[0].arquivo} (arraste outro para substituir)"
                )
            else:
                self.drop_presencas.definir_carregado(f"{qtd} lista(s) de presença carregada(s) (arraste mais para incluir)")
        else:
            self.drop_presencas.definir_pendente()

        self.btn_recalcular.setEnabled(qtd > 0)
        self._atualizar_estado_lote()
        self._preencher_tabela_encontros()

    def _preencher_tabela_encontros(self) -> None:
        self._preenchendo_tabela = True
        try:
            self.tabela_encontros.setRowCount(0)
            if self._cfg is None:
                return

            eh_palestra = bool(self._cfg.eh_palestra)
            for idx, enc in enumerate(self._cfg.encontros):
                row = self.tabela_encontros.rowCount()
                self.tabela_encontros.insertRow(row)

                item_enc = QTableWidgetItem("Palestra" if eh_palestra else f"Encontro {idx + 1}")
                item_arq = QTableWidgetItem(enc.arquivo)
                item_data = QTableWidgetItem(enc.data_detectada or "-")
                tm_txt = segundos_em_formato_hh_mm_ss(enc.tempo_medio_segundos) if enc.tempo_medio_segundos > 0 else "-"
                item_tm = QTableWidgetItem(tm_txt)

                for item in (item_enc, item_arq, item_data, item_tm):
                    item.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
                    if item is not item_arq:
                        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                item_ini = QTableWidgetItem(enc.horario_inicio)
                item_ini.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_ini.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
                item_ini.setForeground(QColor(0, 0, 0, 0))
                item_ini.setData(Qt.ItemDataRole.UserRole, enc.horario_inicio)

                item_fim = QTableWidgetItem(enc.horario_fim)
                item_fim.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                item_fim.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
                item_fim.setForeground(QColor(0, 0, 0, 0))
                item_fim.setData(Qt.ItemDataRole.UserRole, enc.horario_fim)

                self.tabela_encontros.setItem(row, 0, item_enc)
                self.tabela_encontros.setItem(row, 1, item_arq)
                self.tabela_encontros.setItem(row, 2, item_data)
                self.tabela_encontros.setItem(row, 3, item_tm)
                self.tabela_encontros.setItem(row, 4, item_ini)
                self.tabela_encontros.setItem(row, 5, item_fim)

                w_ini = CampoHorarioWidget(placeholder="HH:MM", permitir_vazio=True, compacto=True)
                w_ini.setText(enc.horario_inicio)
                w_ini.editingFinished.connect(
                    lambda arq_n=enc.arquivo: self._ao_editar_widget_horario(arq_n, 4)
                )
                self.tabela_encontros.setCellWidget(row, 4, w_ini)

                w_fim = CampoHorarioWidget(placeholder="HH:MM", permitir_vazio=True, compacto=True)
                w_fim.setText(enc.horario_fim)
                w_fim.editingFinished.connect(
                    lambda arq_n=enc.arquivo: self._ao_editar_widget_horario(arq_n, 5)
                )
                self.tabela_encontros.setCellWidget(row, 5, w_fim)

                btn_wrap = criar_botao_acao_tabela(
                    "Remover",
                    lambda _chk=False, arq_nome=enc.arquivo: self._ao_remover_presenca(arq_nome),
                    object_name="TableDangerHoverButton",
                )
                self.tabela_encontros.setCellWidget(row, 6, btn_wrap)

            ajustar_colunas_tabela(
                self.tabela_encontros,
                larguras_minimas={0: 78, 1: 135, 2: 86, 3: 90, 4: 108, 5: 108, 6: 94},
                larguras_maximas={1: 230, 4: 122, 5: 122, 6: 98},
                col_expandir=1,
                altura_linha=38,
            )
        finally:
            self._preenchendo_tabela = False
            self._ajustar_altura_tabela_encontros()
            QTimer.singleShot(0, self._ajustar_altura_tabela_encontros)

    def _ao_importar_convidados(self, caminhos: List[str]) -> None:
        if self._pasta_curso is None or not caminhos:
            return
        try:
            cfg_novo = importar_convidados(self._pasta_curso, caminhos[0])
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("sucesso", f"Lista de convidados importada: {Path(caminhos[0]).name}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar convidados", str(exc))

    def _ao_remover_convidados(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = remover_convidados(self._pasta_curso)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("info", "Lista de convidados removida.")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao remover convidados", str(exc))

    def _ao_importar_presencas(self, caminhos: List[str]) -> None:
        if self._pasta_curso is None or not caminhos:
            return
        try:
            resumo = ResumoImportacaoPresencas()
            cfg_novo = importar_listas_presenca(self._pasta_curso, caminhos, resumo=resumo)
            if resumo.importadas or cfg_novo != self._cfg:
                self.carregar_curso(self._pasta_curso, cfg_novo)
                self.curso_atualizado.emit(cfg_novo)
            if resumo.repetidas:
                self.log_solicitado.emit(
                    "aviso", "Listas já importadas, ignoradas por conteúdo idêntico: " + ", ".join(resumo.repetidas)
                )
                self.drop_presencas.definir_carregado(
                    f"{len(cfg_novo.encontros)} lista(s) no total. "
                    f"{len(resumo.repetidas)} repetida(s) ignorada(s)."
                )
            if not resumo.importadas:
                return
            if resumo.renomeadas:
                self.log_solicitado.emit("info", "Listas salvas com novo nome: " + ", ".join(resumo.renomeadas))
            if cfg_novo.eh_palestra:
                self.log_solicitado.emit(
                    "sucesso",
                    f"Lista de presença importada: {resumo.importadas[0]}. Dados da palestra pré-preenchidos.",
                )
            else:
                self.log_solicitado.emit(
                    "sucesso",
                    f"{len(resumo.importadas)} lista(s) de presença importada(s). Dados do curso pré-preenchidos.",
                )
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao importar presenças", str(exc))

    def _ao_remover_presenca(self, nome_arquivo: str) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = remover_lista_presenca(self._pasta_curso, nome_arquivo)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("info", f"Lista removida: {nome_arquivo}")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao remover lista", str(exc))

    def _ao_editar_widget_horario(self, nome_arq: str, coluna: int) -> None:
        if self._preenchendo_tabela or self._pasta_curso is None:
            return
        for row in range(self.tabela_encontros.rowCount()):
            arq_item = self.tabela_encontros.item(row, 1)
            if arq_item and arq_item.text().strip() == nome_arq:
                w_ini = self.tabela_encontros.cellWidget(row, 4)
                w_fim = self.tabela_encontros.cellWidget(row, 5)
                if isinstance(w_ini, CampoHorarioWidget) and isinstance(w_fim, CampoHorarioWidget):
                    h_ini_raw = w_ini.corrigir_agora()
                    h_fim_raw = w_fim.corrigir_agora()
                    self._aplicar_horario_linha(row, coluna, h_ini_raw, h_fim_raw)
                return

    def _ao_editar_celula_horario(self, item: QTableWidgetItem) -> None:
        if self._preenchendo_tabela or self._pasta_curso is None or item.column() not in (4, 5):
            return
        row = item.row()
        ini_item = self.tabela_encontros.item(row, 4)
        fim_item = self.tabela_encontros.item(row, 5)
        if not ini_item or not fim_item:
            return
        self._aplicar_horario_linha(row, item.column(), ini_item.text().strip(), fim_item.text().strip())

    def _aplicar_horario_linha(self, row: int, coluna_editada: int, h_ini_raw: str, h_fim_raw: str) -> None:
        arq_item = self.tabela_encontros.item(row, 1)
        ini_item = self.tabela_encontros.item(row, 4)
        fim_item = self.tabela_encontros.item(row, 5)
        if not arq_item or not ini_item or not fim_item:
            return

        nome_arq = arq_item.text().strip()
        ant_ini = str(ini_item.data(Qt.ItemDataRole.UserRole) or "")
        ant_fim = str(fim_item.data(Qt.ItemDataRole.UserRole) or "")

        h_ini = corrigir_horario_automatico(h_ini_raw, fallback=ant_ini) if h_ini_raw else ""
        h_fim = corrigir_horario_automatico(h_fim_raw, fallback=ant_fim) if h_fim_raw else ""

        duracao_min = 60
        if coluna_editada == 4 and ant_ini and ant_fim:
            try:
                t1 = parse_time(ant_ini)
                t2 = parse_time(ant_fim)
                diff = (t2.hour * 60 + t2.minute) - (t1.hour * 60 + t1.minute)
                if diff >= 15:
                    duracao_min = diff
            except Exception:
                pass

        h_ini_corr, h_fim_corr = corrigir_intervalo_horarios(h_ini, h_fim, duracao_padrao_min=duracao_min)
        if h_ini_corr == ant_ini and h_fim_corr == ant_fim:
            # Garante que o widget e o item reflitam o valor normalizado caso tenha mudado visualmente
            self._sincronizar_widgets_linha(row, h_ini_corr, h_fim_corr)
            return

        cfg_novo = atualizar_horario_encontro(self._pasta_curso, nome_arq, h_ini_corr, h_fim_corr)
        self._cfg = cfg_novo
        enc_atual = next((e for e in cfg_novo.encontros if e.arquivo == nome_arq), None)
        if enc_atual is not None:
            self._sincronizar_widgets_linha(row, enc_atual.horario_inicio, enc_atual.horario_fim)
        self.curso_atualizado.emit(cfg_novo)
        self.log_solicitado.emit(
            "info",
            f"Horário atualizado para '{nome_arq}': {h_ini_corr or '-'} às {h_fim_corr or '-'}",
        )

    def _sincronizar_widgets_linha(self, row: int, h_ini: str, h_fim: str) -> None:
        self._preenchendo_tabela = True
        try:
            ini_item = self.tabela_encontros.item(row, 4)
            fim_item = self.tabela_encontros.item(row, 5)
            if ini_item:
                ini_item.setText(h_ini)
                ini_item.setData(Qt.ItemDataRole.UserRole, h_ini)
            if fim_item:
                fim_item.setText(h_fim)
                fim_item.setData(Qt.ItemDataRole.UserRole, h_fim)
            w_ini = self.tabela_encontros.cellWidget(row, 4)
            w_fim = self.tabela_encontros.cellWidget(row, 5)
            if isinstance(w_ini, CampoHorarioWidget) and w_ini.text() != h_ini:
                w_ini.blockSignals(True)
                w_ini.setText(h_ini)
                w_ini.blockSignals(False)
            if isinstance(w_fim, CampoHorarioWidget) and w_fim.text() != h_fim:
                w_fim.blockSignals(True)
                w_fim.setText(h_fim)
                w_fim.blockSignals(False)
        finally:
            self._preenchendo_tabela = False

    def _normalizar_campo_lote(self, campo: CampoHorarioWidget) -> None:
        campo.corrigir_agora()
        self._atualizar_estado_lote()

    def _atualizar_estado_lote(self, *_args) -> None:
        qtd = len(self._cfg.encontros) if self._cfg is not None else 0
        ini_txt = self.txt_todos_ini.text().strip()
        fim_txt = self.txt_todos_fim.text().strip()
        campos_validos = False
        if ini_txt and fim_txt:
            try:
                parse_time(ini_txt)
                parse_time(fim_txt)
                campos_validos = True
            except Exception:
                campos_validos = False

        habilitado = qtd > 0 and campos_validos
        self.btn_aplicar_todos.setEnabled(habilitado)
        if qtd == 0:
            self.btn_aplicar_todos.setToolTip("Importe ao menos uma lista de presença antes de aplicar horários em lote.")
        elif not campos_validos:
            self.btn_aplicar_todos.setToolTip("Preencha Horário Início e Horário Fim válidos para aplicar a todos.")
        else:
            self.btn_aplicar_todos.setToolTip("Aplica este intervalo a todos os encontros carregados.")

    def _ao_aplicar_todos(self) -> None:
        if self._pasta_curso is None:
            return
        h_ini = self.txt_todos_ini.corrigir_agora()
        h_fim = self.txt_todos_fim.corrigir_agora()
        if not h_ini or not h_fim:
            self._atualizar_estado_lote()
            alvo = self.txt_todos_ini if not h_ini else self.txt_todos_fim
            alvo.line_edit.setFocus()
            self.log_solicitado.emit("alerta", "Informe Horário Início e Horário Fim antes de aplicar em lote.")
            return

        h_ini_corr, h_fim_corr = corrigir_intervalo_horarios(h_ini, h_fim, duracao_padrao_min=60)
        if h_ini_corr != h_ini:
            self.txt_todos_ini.setText(h_ini_corr)
        if h_fim_corr != h_fim:
            self.txt_todos_fim.setText(h_fim_corr)

        cfg_novo = aplicar_horario_para_todos_encontros(self._pasta_curso, h_ini_corr, h_fim_corr)
        self.carregar_curso(self._pasta_curso, cfg_novo)
        self.curso_atualizado.emit(cfg_novo)
        self.log_solicitado.emit("sucesso", f"Horário ({h_ini_corr} às {h_fim_corr}) aplicado a todos os encontros.")

    def _ao_recalcular_resumos(self) -> None:
        if self._pasta_curso is None:
            return
        try:
            cfg_novo = sincronizar_encontros_e_autopreencher(self._pasta_curso, forcar_recalculo=True)
            self.carregar_curso(self._pasta_curso, cfg_novo)
            self.curso_atualizado.emit(cfg_novo)
            self.log_solicitado.emit("sucesso", "Datas, carga horária e horários recalculados a partir dos CSVs.")
        except Exception as exc:
            QMessageBox.warning(self, "Erro ao recalcular", str(exc))
