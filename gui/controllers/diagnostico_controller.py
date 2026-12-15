"""Controlador responsável pelo ciclo de diagnóstico do ambiente (PowerPoint, Outlook COM e recursos)."""

import threading
from typing import Any, Callable, Dict, Optional

from PySide6.QtCore import QObject, QTimer, Signal
from PySide6.QtWidgets import QPushButton, QWidget
import shiboken6

from core.diagnostico import RelatorioDiagnosticoAmbiente
from gui.widgets.controls import repolish_widget
from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente
from gui.workers import BaseTaskWorker


class _DiagnosticoComBridge(QObject):
    """Ponte thread-safe para entregar o resultado da checagem COM silenciosa à thread da GUI."""

    concluido = Signal(object)


class DiagnosticoController(QObject):
    """Gerencia verificações síncronas, em segundo plano (COM) e diálogo detalhado de ambiente."""

    def __init__(
        self,
        parent_window: QWidget,
        btn_status_ambiente: QPushButton,
        raiz_dados_getter: Callable[[], Any],
        pasta_curso_getter: Callable[[], Any],
        on_relatorio_aplicado: Callable[[RelatorioDiagnosticoAmbiente], None],
        on_log: Callable[[str, str], None],
        verificar_completo_fn: Callable[..., RelatorioDiagnosticoAmbiente],
        verificar_recursos_fn: Callable[..., Any],
        auto_verificar_com: bool = False,
    ):
        super().__init__(parent_window)
        self._parent_window = parent_window
        self._btn_status_ambiente = btn_status_ambiente
        self._raiz_dados_getter = raiz_dados_getter
        self._pasta_curso_getter = pasta_curso_getter
        self._on_relatorio_aplicado = on_relatorio_aplicado
        self._on_log = on_log
        self._verificar_completo_fn = verificar_completo_fn
        self._verificar_recursos_fn = verificar_recursos_fn
        self._auto_verificar_com = bool(auto_verificar_com)

        self.relatorio_ambiente: Optional[RelatorioDiagnosticoAmbiente] = None
        self._worker_diagnostico: Optional[BaseTaskWorker] = None
        self._diag_stop_event = threading.Event()
        self._diag_bridge = _DiagnosticoComBridge(self)
        self._diag_bridge.concluido.connect(self._ao_diagnostico_silencioso_concluido)

        self._timer_diagnostico = QTimer(self)
        self._timer_diagnostico.setSingleShot(True)
        self._timer_diagnostico.timeout.connect(self._iniciar_diagnostico_inicial)

    def agendar_diagnostico_inicial(self, atraso_ms: int = 250) -> None:
        """Agenda a checagem inicial leve logo após a abertura da janela."""
        self._timer_diagnostico.start(atraso_ms)

    def aplicar_relatorio(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        """Sincroniza o indicador do Header e notifica a janela principal."""
        if self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        self.relatorio_ambiente = relatorio
        nivel = relatorio.nivel_geral

        if relatorio.qtd_erros > 0:
            texto_btn = f"Ambiente: {relatorio.qtd_erros} bloqueio(s)"
        elif relatorio.qtd_avisos > 0:
            texto_btn = f"Ambiente: {relatorio.qtd_avisos} alerta(s)"
        else:
            texto_btn = "Ambiente: OK"

        self._btn_status_ambiente.setText(texto_btn)
        self._btn_status_ambiente.setProperty("nivel", nivel)
        repolish_widget(self._btn_status_ambiente)

        linhas_tip = [f"• {it.nome} [{it.nivel}]: {it.resumo}" for it in relatorio.itens]
        linhas_tip.append("Clique para abrir o Diagnóstico do Ambiente.")
        self._btn_status_ambiente.setToolTip("\n".join(linhas_tip))

        self._on_relatorio_aplicado(relatorio)

    def _iniciar_diagnostico_inicial(self) -> None:
        """Executa checagem leve na abertura e, se habilitado, valida COM em thread silenciosa."""
        self.executar(testar_com=False, assincrono=False)
        if self._auto_verificar_com:
            self._iniciar_diagnostico_com_silencioso()

    def _iniciar_diagnostico_com_silencioso(self) -> None:
        """Testa o Outlook em segundo plano sem iniciar o PowerPoint."""
        raiz = self._raiz_dados_getter()
        pasta = self._pasta_curso_getter()
        stop_ev = self._diag_stop_event
        bridge = self._diag_bridge
        verificar_fn = self._verificar_completo_fn

        def _tarefa_bg() -> None:
            pythoncom_mod = None
            com_init = False
            try:
                import pythoncom

                pythoncom_mod = pythoncom
                pythoncom_mod.CoInitialize()
                com_init = True
            except Exception:
                pass

            try:
                if stop_ev.is_set():
                    return
                rel = verificar_fn(
                    raiz_dados=raiz,
                    pasta_curso=pasta,
                    testar_com=True,
                    iniciar_powerpoint=False,
                )
                if not stop_ev.is_set() and shiboken6.isValid(bridge):
                    bridge.concluido.emit(rel)
            except Exception:
                pass
            finally:
                if com_init and pythoncom_mod is not None:
                    try:
                        pythoncom_mod.CoUninitialize()
                    except Exception:
                        pass

        threading.Thread(target=_tarefa_bg, daemon=True, name="diag-ambiente-com").start()

    def _ao_diagnostico_silencioso_concluido(self, relatorio: RelatorioDiagnosticoAmbiente) -> None:
        if self._diag_stop_event.is_set() or not shiboken6.isValid(self._parent_window):
            return
        self.aplicar_relatorio(relatorio)

    def executar(
        self,
        testar_com: bool = False,
        assincrono: bool = False,
    ) -> Optional[RelatorioDiagnosticoAmbiente]:
        """Executa diagnóstico leve ou completo (COM) e atualiza a interface."""
        raiz = self._raiz_dados_getter()
        pasta = self._pasta_curso_getter()

        if not assincrono:
            if (
                not testar_com
                and self.relatorio_ambiente is not None
                and self.relatorio_ambiente.modo_completo
            ):
                rec_atual = self._verificar_recursos_fn(
                    raiz_dados=raiz,
                    pasta_curso=pasta,
                )
                itens_atualizados = [
                    (rec_atual if it.chave == "recursos" else it)
                    for it in self.relatorio_ambiente.itens
                ]
                relatorio = RelatorioDiagnosticoAmbiente(
                    itens=itens_atualizados,
                    executado_em=self.relatorio_ambiente.executado_em,
                    modo_completo=True,
                )
            else:
                relatorio = self._verificar_completo_fn(
                    raiz_dados=raiz,
                    pasta_curso=pasta,
                    testar_com=testar_com,
                )
            self.aplicar_relatorio(relatorio)
            return relatorio

        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            return None

        self._btn_status_ambiente.setText("Ambiente: testando Office...")
        self._btn_status_ambiente.setProperty("nivel", "CARREGANDO")
        repolish_widget(self._btn_status_ambiente)

        worker = BaseTaskWorker(
            self._verificar_completo_fn,
            kwargs={
                "raiz_dados": raiz,
                "pasta_curso": pasta,
                "testar_com": testar_com,
            },
            usar_com=True,
            suporta_cancelamento=False,
            suporta_progresso=False,
            suporta_log=False,
            suporta_item_status=False,
            parent=self._parent_window,
        )
        self._worker_diagnostico = worker
        estado: Dict[str, Any] = {"relatorio": None, "erro": None}
        worker.concluido.connect(lambda res: estado.__setitem__("relatorio", res))
        worker.erro_ocorrido.connect(lambda msg: estado.__setitem__("erro", msg))

        def _finalizar_diag() -> None:
            if worker.isRunning():
                worker.wait(1000)
            self._worker_diagnostico = None
            if estado["relatorio"] is not None:
                self.aplicar_relatorio(estado["relatorio"])
            else:
                self._btn_status_ambiente.setText("Ambiente: falha ao verificar")
                self._btn_status_ambiente.setProperty("nivel", "AVISO")
                repolish_widget(self._btn_status_ambiente)
                if estado["erro"]:
                    self._on_log("aviso", f"Falha no diagnóstico do ambiente: {estado['erro']}")
            worker.deleteLater()

        worker.finished.connect(_finalizar_diag)
        worker.start()
        return None

    def abrir_dialog(self) -> None:
        """Abre a janela modal detalhada com instruções passo a passo e teste COM."""
        if self.relatorio_ambiente is None:
            self.executar(testar_com=False, assincrono=False)
        dlg = DialogDiagnosticoAmbiente(
            self.relatorio_ambiente,
            raiz_dados_getter=self._raiz_dados_getter,
            pasta_curso_getter=self._pasta_curso_getter,
            parent=self._parent_window,
        )
        dlg.relatorio_atualizado.connect(self.aplicar_relatorio)
        dlg.exec()

    def encerrar(self) -> None:
        """Sinaliza parada e aguarda eventual worker de diagnóstico durante fechamento da janela."""
        self._diag_stop_event.set()
        if self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            self._worker_diagnostico.wait(3000)
