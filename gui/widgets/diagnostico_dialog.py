"""Componentes visuais compartilhados de diagnóstico do ambiente Windows / Office."""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Optional, Sequence

from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)
import shiboken6

from core.diagnostico import (
    RelatorioDiagnosticoAmbiente,
    StatusItemDiagnostico,
    preservar_verificacoes_com,
    verificar_ambiente_completo,
)
from gui.theme import (
    COR_AVISO,
    COR_BORDA,
    COR_ERRO,
    COR_FUNDO_GERAL,
    COR_SUCESSO,
    COR_TEXTO,
    COR_TEXTO_SUAVE,
)
from gui.widgets.controls import repolish_widget
from gui.workers import DaemonTaskWorker

_LABELS_NIVEL = {
    "OK": "OK",
    "AVISO": "ATENÇÃO",
    "ERRO": "BLOQUEIO",
}

_ORDEM_SEVERIDADE = {"OK": 0, "AVISO": 1, "ERRO": 2}


def _rotulo_nivel(nivel: str) -> str:
    return _LABELS_NIVEL.get(nivel, str(nivel or "INFO"))


def _formatar_como_resolver(texto: str) -> str:
    """Formata orientações em linha única ou com quebra após 'Como resolver:'."""
    limpo = str(texto or "").strip()
    if not limpo:
        return ""
    return f"Como resolver:\n{limpo}" if "\n" in limpo else f"Como resolver: {limpo}"


def formatar_relatorio_texto(relatorio: RelatorioDiagnosticoAmbiente) -> str:
    """Formata o relatório de diagnóstico em texto simples para área de transferência/suporte."""
    modo = "Teste ativo (COM / Office)" if relatorio.modo_completo else "Verificação rápida (Registro e processos)"
    linhas = [
        f"Diagnóstico do Ambiente — Gerador de Certificados ANM ({relatorio.executado_em})",
        f"Modo: {modo} | Status geral: {_rotulo_nivel(relatorio.nivel_geral)}",
        "",
    ]
    for item in relatorio.itens:
        linhas.append(f"[{_rotulo_nivel(item.nivel)}] {item.nome}: {item.resumo}")
        if item.orientacao:
            linhas.append(f"  Como resolver: {item.orientacao}")
        if item.detalhes:
            pares = [f"{k}={v}" for k, v in item.detalhes.items() if v not in ("", None, [], {})]
            if pares:
                linhas.append(f"  Detalhes: {', '.join(pares)}")
    return "\n".join(linhas)


def _sugerir_rotulos_banner(
    itens: Sequence[StatusItemDiagnostico],
    rotulo_padrao_ok: str,
) -> tuple[str, bool, str]:
    """Retorna (rotulo_acao, precisa_teste_com, rotulo_detalhes) coerente com o item de maior severidade."""
    if not itens:
        return (rotulo_padrao_ok, True, "Diagnóstico")

    item_topo = max(itens, key=lambda it: _ORDEM_SEVERIDADE.get(it.nivel, 0))
    if item_topo.nivel == "ERRO":
        rotulo_detalhes = "Como Resolver"
    elif item_topo.nivel == "AVISO":
        rotulo_detalhes = "Ver Detalhes"
    else:
        rotulo_detalhes = "Detalhes"

    if item_topo.nivel == "OK":
        return (rotulo_padrao_ok, True, rotulo_detalhes)

    if item_topo.chave in ("outlook", "conta_outlook"):
        return ("Testar Conexão Outlook", True, rotulo_detalhes)
    if item_topo.chave == "powerpoint":
        return ("Testar PowerPoint", True, rotulo_detalhes)
    if item_topo.chave == "recursos":
        det = item_topo.detalhes or {}
        if det.get("temporarios"):
            return ("Reverificar Arquivos", False, rotulo_detalhes)
        return ("Reverificar Ambiente", False, rotulo_detalhes)

    return (rotulo_padrao_ok, True, rotulo_detalhes)


def exibir_bloqueios_se_houver(
    parent: QWidget,
    banner: "BannerDiagnosticoWidget",
    itens: Sequence[StatusItemDiagnostico],
    rotulo_testar: Optional[str] = None,
    titulo_alerta: str = "Pré-requisitos",
    prefixo_alerta: str = "Verifique os itens abaixo:",
    rotulo_padrao_ok: str = "Testar Ambiente",
) -> bool:
    """Atualiza o banner inline e exibe alerta legível se existir algum bloqueio ('ERRO')."""
    banner.atualizar_de_itens(itens, rotulo_testar=rotulo_testar, rotulo_padrao_ok=rotulo_padrao_ok)
    erros = [it for it in itens if it.nivel == "ERRO"]
    if not erros:
        return True

    partes = []
    for it in erros:
        bloco = f"• {it.nome}: {it.resumo}"
        if it.orientacao:
            bloco += f"\n  Como resolver: {it.orientacao}"
        partes.append(bloco)

    QMessageBox.warning(parent, titulo_alerta, f"{prefixo_alerta}\n\n" + "\n\n".join(partes))
    return False


class BannerDiagnosticoWidget(QFrame):
    """Faixa compacta e compartilhada de alerta/status preventivo para as Abas 4 e 5."""

    solicitar_acao = Signal(bool)
    solicitar_teste_com = Signal()
    solicitar_detalhes = Signal()

    def __init__(self, parent: Optional[QWidget] = None, ocultar_quando_ok: bool = False):
        super().__init__(parent)
        self.setObjectName("BannerDiagnostico")
        self.setProperty("nivel", "OK")
        self.nivel_atual = "OK"
        self.itens_atuais: Sequence[StatusItemDiagnostico] = ()
        self._proximo_testar_com = True
        self._ocultar_quando_ok = ocultar_quando_ok

        layout = QHBoxLayout(self)
        self._layout = layout
        layout.setContentsMargins(12, 6, 12, 6)
        layout.setSpacing(10)

        col_txt = QVBoxLayout()
        col_txt.setSpacing(2)

        self.lbl_titulo = QLabel("Ambiente pronto.")
        self.lbl_titulo.setWordWrap(True)
        self.lbl_titulo.setStyleSheet(
            f"font-weight: 500; font-size: 9pt; color: {COR_TEXTO_SUAVE}; border: none; background: transparent;"
        )

        self.lbl_orientacao = QLabel("")
        self.lbl_orientacao.setWordWrap(True)
        self.lbl_orientacao.setStyleSheet(
            f"font-size: 8.5pt; color: {COR_TEXTO}; border: none; background: transparent;"
        )
        self.lbl_orientacao.setVisible(False)

        col_txt.addWidget(self.lbl_titulo)
        col_txt.addWidget(self.lbl_orientacao)

        col_btns = QHBoxLayout()
        col_btns.setSpacing(6)

        self.btn_testar = QPushButton("Testar Ambiente")
        self.btn_testar.setProperty("class", "Secondary")
        self.btn_testar.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_testar.clicked.connect(self._ao_clicar_acao_principal)

        self.btn_detalhes = QPushButton("Detalhes")
        self.btn_detalhes.setProperty("class", "Secondary")
        self.btn_detalhes.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_detalhes.clicked.connect(self.solicitar_detalhes.emit)

        col_btns.addWidget(self.btn_testar)
        col_btns.addWidget(self.btn_detalhes)

        layout.addLayout(col_txt, 1)
        layout.addLayout(col_btns)

        if self._ocultar_quando_ok:
            self.setVisible(False)

    def _ao_clicar_acao_principal(self) -> None:
        self.solicitar_acao.emit(self._proximo_testar_com)
        if self._proximo_testar_com:
            self.solicitar_teste_com.emit()

    def atualizar_de_itens(
        self,
        itens: Sequence[StatusItemDiagnostico],
        rotulo_testar: Optional[str] = None,
        rotulo_padrao_ok: str = "Testar Ambiente",
    ) -> None:
        """Atualiza o banner com base em um ou mais itens de diagnóstico."""
        self.itens_atuais = list(itens)
        rotulo_sug, precisa_com, rotulo_det = _sugerir_rotulos_banner(self.itens_atuais, rotulo_padrao_ok)
        self._proximo_testar_com = precisa_com
        self.btn_testar.setText(rotulo_testar if rotulo_testar else rotulo_sug)
        self.btn_detalhes.setText(rotulo_det)

        if not self.itens_atuais:
            self.nivel_atual = "OK"
            self.setProperty("nivel", "OK")
            self._layout.setContentsMargins(12, 6, 12, 6)
            self.lbl_titulo.setText("Verificação automática em andamento...")
            self.lbl_titulo.setStyleSheet(
                f"font-weight: 500; font-size: 9pt; color: {COR_TEXTO_SUAVE}; border: none; background: transparent;"
            )
            self.lbl_orientacao.setVisible(False)
            self.setVisible(not self._ocultar_quando_ok)
            repolish_widget(self)
            return

        # Prioriza o item de maior severidade
        item_topo = max(self.itens_atuais, key=lambda it: _ORDEM_SEVERIDADE.get(it.nivel, 0))
        self.nivel_atual = item_topo.nivel
        self.setProperty("nivel", item_topo.nivel)

        problemas = [it for it in self.itens_atuais if it.nivel in ("ERRO", "AVISO")]
        if not problemas:
            if self._ocultar_quando_ok:
                self.lbl_orientacao.setVisible(False)
                self.setVisible(False)
                repolish_widget(self)
                return

            self.setVisible(True)
            self._layout.setContentsMargins(12, 6, 12, 6)
            self.lbl_titulo.setStyleSheet(
                f"font-weight: 500; font-size: 9pt; color: {COR_TEXTO_SUAVE}; border: none; background: transparent;"
            )
            resumos = " | ".join(it.resumo for it in self.itens_atuais)
            self.lbl_titulo.setText(resumos)
            self.lbl_orientacao.setVisible(False)
            repolish_widget(self)
            return

        self.setVisible(True)
        self._layout.setContentsMargins(12, 9, 12, 9)
        cor_tit = COR_ERRO if item_topo.nivel == "ERRO" else COR_AVISO
        prefixo = "Bloqueio" if item_topo.nivel == "ERRO" else "Atenção"
        self.lbl_titulo.setStyleSheet(
            f"font-weight: 700; font-size: 9.5pt; color: {cor_tit}; border: none; background: transparent;"
        )

        resumos = " | ".join(f"{it.nome}: {it.resumo}" for it in problemas)
        self.lbl_titulo.setText(f"{prefixo} — {resumos}")
        orientacoes = [it.orientacao for it in problemas if it.orientacao]
        if orientacoes:
            self.lbl_orientacao.setText(_formatar_como_resolver("\n".join(orientacoes)))
            self.lbl_orientacao.setVisible(True)
        else:
            self.lbl_orientacao.setVisible(False)

        repolish_widget(self)


class DialogDiagnosticoAmbiente(QDialog):
    """Janela modal detalhada para verificar PowerPoint, Outlook Clássico, login e permissões."""

    relatorio_atualizado = Signal(object)
    teste_com_iniciado = Signal()
    teste_com_finalizado = Signal()
    verificacao_rapida_concluida = Signal()

    def __init__(
        self,
        relatorio: Optional[RelatorioDiagnosticoAmbiente],
        raiz_dados_getter: Optional[Callable[[], Path]] = None,
        pasta_curso_getter: Optional[Callable[[], Optional[Path]]] = None,
        parent: Optional[QWidget] = None,
        *,
        on_relatorio_concluido: Optional[Callable[[RelatorioDiagnosticoAmbiente], None]] = None,
        on_teste_com_finalizado: Optional[Callable[[], None]] = None,
        worker_owner: Optional[QObject] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Diagnóstico do Ambiente — ANM")
        self.setMinimumSize(700, 560)
        self.resize(760, 650)

        self._raiz_dados_getter = raiz_dados_getter
        self._pasta_curso_getter = pasta_curso_getter
        self._on_relatorio_concluido = on_relatorio_concluido
        self._on_teste_com_finalizado = on_teste_com_finalizado
        self._worker_owner = worker_owner
        self._worker_com: Optional[DaemonTaskWorker] = None
        self._relatorio = relatorio

        self._construir_ui()
        if relatorio is not None:
            self.aplicar_relatorio(relatorio)
        else:
            self.executar_verificacao_rapida()

    def _construir_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(12)

        # Cabeçalho explicativo do diagnóstico
        topo = QFrame()
        topo.setProperty("class", "Card")
        topo_l = QHBoxLayout(topo)
        topo_l.setContentsMargins(14, 10, 14, 10)
        topo_l.setSpacing(10)

        col_info = QVBoxLayout()
        col_info.setSpacing(2)
        self.lbl_resumo_geral = QLabel("Diagnóstico do Ambiente Windows / Office")
        self.lbl_resumo_geral.setStyleSheet(f"font-size: 11.5pt; font-weight: 700; color: {COR_TEXTO}; border: none;")
        self.lbl_sub_geral = QLabel(
            "Verifica Microsoft PowerPoint, Outlook Clássico (vs. Novo Outlook), conta logada e permissões da pasta."
        )
        self.lbl_sub_geral.setWordWrap(True)
        self.lbl_sub_geral.setStyleSheet(f"font-size: 8.5pt; color: {COR_TEXTO_SUAVE}; border: none;")
        col_info.addWidget(self.lbl_resumo_geral)
        col_info.addWidget(self.lbl_sub_geral)

        self.lbl_badge_geral = QLabel("VERIFICANDO")
        self.lbl_badge_geral.setObjectName("DiagBadge")
        self.lbl_badge_geral.setProperty("nivel", "AVISO")
        self.lbl_badge_geral.setAlignment(Qt.AlignmentFlag.AlignCenter)

        topo_l.addLayout(col_info, 1)
        topo_l.addWidget(self.lbl_badge_geral)
        layout.addWidget(topo)

        # Área rolável para cards dos itens
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet(f"QScrollArea {{ border: 1px solid {COR_BORDA}; border-radius: 6px; background: {COR_FUNDO_GERAL}; }}")

        self._container_cards = QWidget()
        self._container_cards.setStyleSheet(f"background-color: {COR_FUNDO_GERAL};")
        self._cards_layout = QVBoxLayout(self._container_cards)
        self._cards_layout.setContentsMargins(10, 10, 10, 10)
        self._cards_layout.setSpacing(10)
        self._cards_layout.addStretch(1)

        scroll.setWidget(self._container_cards)
        layout.addWidget(scroll, 1)

        # Rodapé com ações
        rodape = QHBoxLayout()
        rodape.setSpacing(8)

        self.btn_verificar_rapido = QPushButton("Atualizar Arquivos")
        self.btn_verificar_rapido.setProperty("class", "Secondary")
        self.btn_verificar_rapido.setToolTip(
            "Reverifica imediatamente pastas, permissões e arquivos abertos no Excel ou PowerPoint, sem acionar o Office."
        )
        self.btn_verificar_rapido.clicked.connect(self.executar_verificacao_rapida)

        self.btn_testar_com = QPushButton("Testar PowerPoint e Outlook")
        self.btn_testar_com.setObjectName("PrimaryButton")
        self.btn_testar_com.setToolTip(
            "Testa a comunicação com o Microsoft PowerPoint e valida a conta e conexão do Outlook Clássico em segundo plano."
        )
        self.btn_testar_com.clicked.connect(self.executar_teste_com)

        self.btn_copiar = QPushButton("Copiar Diagnóstico")
        self.btn_copiar.setProperty("class", "Secondary")
        self.btn_copiar.clicked.connect(self.acao_copiar)

        self.btn_fechar = QPushButton("Fechar")
        self.btn_fechar.setProperty("class", "Secondary")
        self.btn_fechar.clicked.connect(self.accept)

        rodape.addWidget(self.btn_verificar_rapido)
        rodape.addWidget(self.btn_testar_com)
        rodape.addStretch(1)
        rodape.addWidget(self.btn_copiar)
        rodape.addWidget(self.btn_fechar)
        layout.addLayout(rodape)

    def _obter_caminhos(self) -> tuple[Optional[Path], Optional[Path]]:
        raiz = self._raiz_dados_getter() if self._raiz_dados_getter else None
        pasta = self._pasta_curso_getter() if self._pasta_curso_getter else None
        return raiz, pasta

    def aplicar_relatorio(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        """Renderiza todos os cards de diagnóstico a partir de RelatorioDiagnosticoAmbiente."""
        self._relatorio = relatorio

        nivel = relatorio.nivel_geral
        self.lbl_badge_geral.setProperty("nivel", nivel)
        self.lbl_badge_geral.setText(_rotulo_nivel(nivel))
        repolish_widget(self.lbl_badge_geral)

        modo_txt = (
            "Verificação completa do Office"
            if relatorio.modo_completo
            else "Verificação rápida (arquivos e programas)"
        )
        if relatorio.qtd_erros > 0:
            resumo_txt = f"{relatorio.qtd_erros} bloqueio(s) encontrado(s) — confira as orientações abaixo"
        elif relatorio.qtd_avisos > 0:
            resumo_txt = f"Ambiente utilizável com {relatorio.qtd_avisos} ponto(s) de atenção"
        else:
            resumo_txt = "Todos os requisitos principais estão prontos para uso"

        self.lbl_resumo_geral.setText(resumo_txt)
        self.lbl_sub_geral.setText(f"{modo_txt}  •  Última verificação: {relatorio.executado_em}")

        # Limpa cards anteriores mantendo o stretch final
        while self._cards_layout.count() > 1:
            child = self._cards_layout.takeAt(0)
            if child.widget() is not None:
                child.widget().deleteLater()

        for idx, item in enumerate(relatorio.itens):
            card = self._criar_card_item(item)
            self._cards_layout.insertWidget(idx, card)

    def _criar_card_item(self, item: StatusItemDiagnostico) -> QFrame:
        card = QFrame()
        card.setObjectName("DiagItemCard")
        card.setProperty("nivel", item.nivel)

        lay = QVBoxLayout(card)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(6)

        hdr = QHBoxLayout()
        hdr.setSpacing(8)
        lbl_nome = QLabel(item.nome)
        lbl_nome.setStyleSheet(f"font-weight: 700; font-size: 10pt; color: {COR_TEXTO}; border: none;")

        lbl_badge = QLabel(_rotulo_nivel(item.nivel))
        lbl_badge.setObjectName("DiagBadge")
        lbl_badge.setProperty("nivel", item.nivel)

        hdr.addWidget(lbl_nome, 1)
        hdr.addWidget(lbl_badge)
        lay.addLayout(hdr)

        lbl_resumo = QLabel(item.resumo)
        lbl_resumo.setWordWrap(True)
        lbl_resumo.setStyleSheet(f"font-size: 9pt; color: {COR_TEXTO}; border: none;")
        lay.addWidget(lbl_resumo)

        if item.orientacao:
            lbl_ori = QLabel(_formatar_como_resolver(item.orientacao))
            lbl_ori.setWordWrap(True)
            lbl_ori.setStyleSheet(
                "font-size: 8.5pt; color: #334155; background-color: #F8FAFC; "
                f"border: 1px solid {COR_BORDA}; border-radius: 4px; padding: 6px 8px;"
            )
            lay.addWidget(lbl_ori)

        detalhe_txt = self._formatar_detalhes_curtos(item)
        if detalhe_txt:
            lbl_det = QLabel(detalhe_txt)
            lbl_det.setWordWrap(True)
            lbl_det.setStyleSheet(f"font-size: 8pt; color: {COR_TEXTO_SUAVE}; border: none;")
            lay.addWidget(lbl_det)

        return card

    def _formatar_detalhes_curtos(self, item: StatusItemDiagnostico) -> str:
        det = item.detalhes or {}
        partes = []
        if det.get("exe_path"):
            partes.append(f"Executável: {det['exe_path']}")
        if det.get("contas"):
            partes.append(f"Conta(s): {', '.join(det['contas'])}")
        elif det.get("perfis"):
            partes.append(f"Perfil(is) MAPI: {', '.join(det['perfis'])}")
        if det.get("temporarios"):
            partes.append(f"Arquivos abertos (~$): {', '.join(det['temporarios'])}")
        return "  |  ".join(partes)

    def executar_verificacao_rapida(self) -> RelatorioDiagnosticoAmbiente:
        """Executa checagem leve imediata (Registro + processos) preservando validações COM ainda válidas."""
        raiz, pasta = self._obter_caminhos()
        relatorio = verificar_ambiente_completo(raiz_dados=raiz, pasta_curso=pasta, testar_com=False)

        if self._relatorio is not None and self._relatorio.modo_completo:
            relatorio = preservar_verificacoes_com(
                self._relatorio,
                relatorio,
                preservar_powerpoint=True,
                preservar_outlook=True,
                manter_modo_completo=True,
            )

        self.aplicar_relatorio(relatorio)
        self.relatorio_atualizado.emit(relatorio)
        self.verificacao_rapida_concluida.emit()
        return relatorio

    def executar_teste_com(self) -> None:
        """Executa teste completo via COM em thread separada sem travar a interface."""
        if self._worker_com is not None and self._worker_com.isRunning():
            return

        raiz, pasta = self._obter_caminhos()
        self.btn_testar_com.setEnabled(False)
        self.btn_verificar_rapido.setEnabled(False)
        self.btn_testar_com.setText("Testando PowerPoint e Outlook...")
        self.lbl_resumo_geral.setText("Executando teste de conexão com Microsoft PowerPoint e Outlook...")

        worker_owner = self._worker_owner
        on_relatorio_concluido = self._on_relatorio_concluido
        on_teste_com_finalizado = self._on_teste_com_finalizado

        def _finalizar(relatorio: Optional[RelatorioDiagnosticoAmbiente], erro: Optional[str]) -> None:
            if shiboken6.isValid(self):
                self._worker_com = None
                self.btn_testar_com.setEnabled(True)
                self.btn_verificar_rapido.setEnabled(True)
                self.btn_testar_com.setText("Testar PowerPoint e Outlook")

                if relatorio is not None:
                    self.aplicar_relatorio(relatorio)
                    self.relatorio_atualizado.emit(relatorio)
                elif erro is not None:
                    self.lbl_resumo_geral.setText(f"Falha ao executar diagnóstico: {erro}")

                self.teste_com_finalizado.emit()
            else:
                if relatorio is not None and on_relatorio_concluido is not None:
                    on_relatorio_concluido(relatorio)
                if on_teste_com_finalizado is not None:
                    on_teste_com_finalizado()

        worker = DaemonTaskWorker(
            verificar_ambiente_completo,
            kwargs={"raiz_dados": raiz, "pasta_curso": pasta, "testar_com": True},
            usar_com=True,
            on_finished=_finalizar,
            bridge_parent=worker_owner or self,
            name="diag-modal-com",
        )
        self._worker_com = worker
        self.teste_com_iniciado.emit()
        worker.start()

    def acao_copiar(self) -> None:
        if self._relatorio is None:
            return
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(formatar_relatorio_texto(self._relatorio))
            self.btn_copiar.setText("Diagnóstico Copiado!")

    def closeEvent(self, event) -> None:
        super().closeEvent(event)
