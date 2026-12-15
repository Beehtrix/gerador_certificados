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

    concluido = Signal(int, object)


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
        intervalo_monitor_ms: int = 3000,
        pausar_monitor_fn: Optional[Callable[[], bool]] = None,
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
        self._intervalo_monitor_ms = max(20, int(intervalo_monitor_ms))
        self._pausar_monitor_fn = pausar_monitor_fn

        self.relatorio_ambiente: Optional[RelatorioDiagnosticoAmbiente] = None
        self._worker_diagnostico: Optional[BaseTaskWorker] = None
        self._thread_bg: Optional[threading.Thread] = None
        self._bg_em_execucao = False
        self._geracao_diagnostico = 0
        self._diag_stop_event = threading.Event()
        self._diag_bridge = _DiagnosticoComBridge(self)
        self._diag_bridge.concluido.connect(self._ao_diagnostico_silencioso_concluido)
        self._dlg_ativo: Optional[DialogDiagnosticoAmbiente] = None

        self._timer_diagnostico = QTimer(self)
        self._timer_diagnostico.setSingleShot(True)
        self._timer_diagnostico.timeout.connect(self._iniciar_diagnostico_inicial)

        self._timer_monitor = QTimer(self)
        self._timer_monitor.setSingleShot(True)
        self._timer_monitor.timeout.connect(self._disparar_monitor_outlook)

    def agendar_diagnostico_inicial(self, atraso_ms: int = 250) -> None:
        """Agenda a checagem inicial leve logo após a abertura da janela."""
        self._timer_diagnostico.start(atraso_ms)

    def _preservar_powerpoint_verificado(
        self, relatorio: RelatorioDiagnosticoAmbiente
    ) -> RelatorioDiagnosticoAmbiente:
        """Mantém resultado de teste manual COM do PowerPoint quando o monitor só verifica o Outlook."""
        if self.relatorio_ambiente is None:
            return relatorio
        ppt_ant = self.relatorio_ambiente.obter("powerpoint")
        ppt_novo = relatorio.obter("powerpoint")
        if (
            ppt_ant is not None
            and ppt_novo is not None
            and ppt_ant.nivel == "OK"
            and ppt_ant.detalhes.get("versao")
            and ppt_novo.nivel == "OK"
            and ppt_novo.detalhes.get("progid_ok")
            and not ppt_novo.detalhes.get("versao")
        ):
            itens = [(ppt_ant if it.chave == "powerpoint" else it) for it in relatorio.itens]
            return RelatorioDiagnosticoAmbiente(
                itens=itens,
                executado_em=relatorio.executado_em,
                modo_completo=relatorio.modo_completo,
            )
        return relatorio

    def aplicar_relatorio(
        self,
        relatorio: RelatorioDiagnosticoAmbiente,
        *,
        _preservar_geracao: bool = False,
    ) -> None:
        """Sincroniza o indicador do Header e notifica a janela principal."""
        if self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        if not _preservar_geracao:
            self._geracao_diagnostico += 1

        nivel_anterior = self._btn_status_ambiente.property("nivel")
        itens_anteriores = (
            [(it.chave, it.nivel, it.resumo, it.orientacao) for it in self.relatorio_ambiente.itens]
            if self.relatorio_ambiente is not None
            else None
        )
        itens_novos = [(it.chave, it.nivel, it.resumo, it.orientacao) for it in relatorio.itens]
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
        if nivel != nivel_anterior:
            repolish_widget(self._btn_status_ambiente)

        linhas_tip = [f"• {it.nome} [{it.nivel}]: {it.resumo}" for it in relatorio.itens]
        linhas_tip.append("Clique para abrir o Diagnóstico do Ambiente.")
        self._btn_status_ambiente.setToolTip("\n".join(linhas_tip))

        self._on_relatorio_aplicado(relatorio)
        if (
            itens_novos != itens_anteriores
            and self._dlg_ativo is not None
            and shiboken6.isValid(self._dlg_ativo)
            and self._dlg_ativo._worker_com is None
        ):
            self._dlg_ativo.aplicar_relatorio(relatorio)

    def _agendar_proximo_monitor(self) -> None:
        if (
            self._auto_verificar_com
            and not self._diag_stop_event.is_set()
            and not self._bg_em_execucao
            and not (self._worker_diagnostico is not None and self._worker_diagnostico.isRunning())
        ):
            self._timer_monitor.start(self._intervalo_monitor_ms)

    def _iniciar_diagnostico_inicial(self) -> None:
        """Executa checagem leve na abertura e, se habilitado, valida COM em thread silenciosa."""
        if self._diag_stop_event.is_set():
            return
        self.executar(testar_com=False, assincrono=False)
        if self._auto_verificar_com:
            self._iniciar_diagnostico_com_silencioso()

    def _disparar_monitor_outlook(self) -> None:
        """Revalida em segundo plano se o Outlook Clássico abriu, respondeu ou fechou."""
        if self._diag_stop_event.is_set() or not self._auto_verificar_com:
            return
        if self._bg_em_execucao or (
            self._worker_diagnostico is not None and self._worker_diagnostico.isRunning()
        ):
            return
        if (
            self._dlg_ativo is not None
            and shiboken6.isValid(self._dlg_ativo)
            and self._dlg_ativo._worker_com is not None
            and self._dlg_ativo._worker_com.isRunning()
        ):
            self._timer_monitor.start(self._intervalo_monitor_ms)
            return
        if self._pausar_monitor_fn is not None and self._pausar_monitor_fn():
            self._timer_monitor.start(self._intervalo_monitor_ms)
            return
        self._iniciar_diagnostico_com_silencioso()

    def _iniciar_diagnostico_com_silencioso(self) -> None:
        """Testa o Outlook em segundo plano sem iniciar o PowerPoint nem o Outlook."""
        if self._diag_stop_event.is_set() or self._bg_em_execucao:
            return
        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            return

        if self._timer_monitor.isActive():
            self._timer_monitor.stop()

        self._bg_em_execucao = True
        self._geracao_diagnostico += 1
        geracao_atual = self._geracao_diagnostico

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

            rel: Optional[RelatorioDiagnosticoAmbiente] = None
            try:
                if stop_ev.is_set():
                    return
                rel = verificar_fn(
                    raiz_dados=raiz,
                    pasta_curso=pasta,
                    testar_com=True,
                    iniciar_powerpoint=False,
                    iniciar_outlook=False,
                )
            except Exception:
                rel = None
            finally:
                if com_init and pythoncom_mod is not None:
                    try:
                        pythoncom_mod.CoUninitialize()
                    except Exception:
                        pass
                if not stop_ev.is_set() and shiboken6.isValid(bridge):
                    bridge.concluido.emit(geracao_atual, rel)

        th = threading.Thread(target=_tarefa_bg, daemon=True, name="diag-ambiente-com")
        self._thread_bg = th
        th.start()

    def _ao_diagnostico_silencioso_concluido(
        self,
        geracao: int,
        relatorio: Optional[RelatorioDiagnosticoAmbiente],
    ) -> None:
        self._bg_em_execucao = False
        if self._diag_stop_event.is_set() or not shiboken6.isValid(self._parent_window):
            return
        worker_ativo = self._worker_diagnostico is not None and self._worker_diagnostico.isRunning()
        if relatorio is not None and geracao == self._geracao_diagnostico and not worker_ativo:
            relatorio_final = self._preservar_powerpoint_verificado(relatorio)
            self.aplicar_relatorio(relatorio_final, _preservar_geracao=True)
        self._agendar_proximo_monitor()

    def executar(
        self,
        testar_com: bool = False,
        assincrono: bool = False,
    ) -> Optional[RelatorioDiagnosticoAmbiente]:
        """Executa diagnóstico leve ou completo (COM) e atualiza a interface."""
        raiz = self._raiz_dados_getter()
        pasta = self._pasta_curso_getter()

        if not assincrono:
            preservar_gen = not testar_com and self._bg_em_execucao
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
            self.aplicar_relatorio(relatorio, _preservar_geracao=preservar_gen)
            return relatorio

        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            return None

        if self._timer_monitor.isActive():
            self._timer_monitor.stop()
        self._geracao_diagnostico += 1
        geracao_worker = self._geracao_diagnostico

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
                if geracao_worker == self._geracao_diagnostico:
                    self.aplicar_relatorio(estado["relatorio"])
            else:
                self._btn_status_ambiente.setText("Ambiente: falha ao verificar")
                self._btn_status_ambiente.setProperty("nivel", "AVISO")
                repolish_widget(self._btn_status_ambiente)
                if estado["erro"]:
                    self._on_log("aviso", f"Falha no diagnóstico do ambiente: {estado['erro']}")
            worker.deleteLater()
            self._agendar_proximo_monitor()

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
        self._dlg_ativo = dlg
        try:
            dlg.exec()
        finally:
            self._dlg_ativo = None

    def encerrar(self) -> None:
        """Sinaliza parada e aguarda eventual worker de diagnóstico durante fechamento da janela."""
        self._diag_stop_event.set()
        if self._timer_diagnostico.isActive():
            self._timer_diagnostico.stop()
        if self._timer_monitor.isActive():
            self._timer_monitor.stop()
        if self._worker_diagnostico is not None and self._worker_diagnostico.isRunning():
            self._worker_diagnostico.wait(3000)
        if self._thread_bg is not None and self._thread_bg.is_alive():
            self._thread_bg.join(timeout=0.5)
