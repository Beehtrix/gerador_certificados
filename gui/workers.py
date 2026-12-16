"""
Workers assíncronos em QThread com inicialização segura de COM (pythoncom.CoInitialize)
para automação de Microsoft PowerPoint e Outlook sem travar a interface gráfica.
"""

import threading
from typing import Any, Callable, Dict, Optional

from PySide6.QtCore import QObject, QThread, Signal
import shiboken6

_DAEMON_WORKERS_ATIVOS: set = set()


class _DaemonTaskBridge(QObject):
    """Ponte thread-safe para entregar resultado de daemon thread à thread da GUI."""

    concluido = Signal(object, object)


class DaemonTaskWorker:
    """Worker leve em threading.Thread(daemon=True) sem risco de QThread destruída ao fechar janela."""

    def __init__(
        self,
        funcao: Callable[..., Any],
        kwargs: Optional[Dict[str, Any]] = None,
        *,
        usar_com: bool = True,
        on_finished: Optional[Callable[[Any, Optional[str]], None]] = None,
        bridge_parent: Optional[QObject] = None,
        name: str = "daemon-task-worker",
    ):
        self._funcao = funcao
        self._kwargs = dict(kwargs or {})
        self._usar_com = bool(usar_com)
        self._on_finished = on_finished
        self._name = name
        self._stop_event = threading.Event()
        self._bridge = _DaemonTaskBridge(bridge_parent)
        self._bridge.concluido.connect(self._entregar_resultado)
        self._thread: Optional[threading.Thread] = None
        self._rodando = False

    def isRunning(self) -> bool:
        return self._rodando or (self._thread is not None and self._thread.is_alive())

    def wait(self, msecs: int = 3000) -> bool:
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=max(0.0, float(msecs) / 1000.0))
        return not self.isRunning()

    def cancelar_entrega(self) -> None:
        """Descarta callbacks tardios durante encerramento da janela."""
        self._stop_event.set()

    def _entregar_resultado(self, resultado: Any, erro: Optional[str]) -> None:
        self._rodando = False
        _DAEMON_WORKERS_ATIVOS.discard(self)
        if not self._stop_event.is_set() and self._on_finished is not None:
            self._on_finished(resultado, erro)

    def start(self) -> None:
        if self.isRunning():
            return
        self._rodando = True
        _DAEMON_WORKERS_ATIVOS.add(self)
        stop_ev = self._stop_event
        bridge = self._bridge
        funcao = self._funcao
        call_kwargs = dict(self._kwargs)
        usar_com = self._usar_com

        def _executar() -> None:
            pythoncom_mod = None
            com_inicializado = False
            if usar_com:
                try:
                    import pythoncom

                    pythoncom_mod = pythoncom
                    pythoncom_mod.CoInitialize()
                    com_inicializado = True
                except Exception:
                    pass

            res: Any = None
            erro: Optional[str] = None
            try:
                if not stop_ev.is_set():
                    res = funcao(**call_kwargs)
            except Exception as exc:
                erro = str(exc)
            finally:
                if com_inicializado and pythoncom_mod is not None:
                    try:
                        pythoncom_mod.CoUninitialize()
                    except Exception:
                        pass

                emitido = False
                if not stop_ev.is_set() and shiboken6.isValid(bridge):
                    try:
                        bridge.concluido.emit(res, erro)
                        emitido = True
                    except RuntimeError:
                        pass
                if not emitido:
                    self._rodando = False
                    _DAEMON_WORKERS_ATIVOS.discard(self)

        th = threading.Thread(target=_executar, daemon=True, name=self._name)
        self._thread = th
        th.start()


class BaseTaskWorker(QThread):
    """
    Thread genérica de execução em segundo plano com suporte a:
    - Inicialização e limpeza COM por thread (pythoncom)
    - Sinais thread-safe para logs, progresso, status por item, sucesso e erro
    - Cancelamento cooperativo via threading.Event
    """

    log_emitido = Signal(str, str)
    progresso_atualizado = Signal(int, int, str)
    item_status_emitido = Signal(dict)
    concluido = Signal(object)
    erro_ocorrido = Signal(str)

    def __init__(
        self,
        funcao: Callable[..., Any],
        kwargs: Dict[str, Any] = None,
        usar_com: bool = True,
        suporta_cancelamento: bool = True,
        suporta_progresso: bool = True,
        suporta_log: bool = True,
        suporta_item_status: bool = False,
        parent=None,
    ):
        super().__init__(parent)
        self._funcao = funcao
        self._kwargs = dict(kwargs or {})
        self._usar_com = usar_com
        self._suporta_cancelamento = suporta_cancelamento
        self._suporta_progresso = suporta_progresso
        self._suporta_log = suporta_log
        self._suporta_item_status = suporta_item_status
        self.cancel_event = threading.Event()

    def solicitar_cancelamento(self) -> None:
        self.cancel_event.set()

    def run(self) -> None:
        pythoncom_mod = None
        com_inicializado = False
        if self._usar_com:
            try:
                import pythoncom

                pythoncom_mod = pythoncom
                pythoncom_mod.CoInitialize()
                com_inicializado = True
            except Exception:
                pass

        try:
            call_kwargs = dict(self._kwargs)
            if self._suporta_log:
                call_kwargs["on_log"] = lambda nivel, msg: self.log_emitido.emit(nivel, str(msg))
            if self._suporta_progresso:
                call_kwargs["on_progress"] = lambda a, t, d: self.progresso_atualizado.emit(int(a), int(t), str(d))
            if self._suporta_cancelamento:
                call_kwargs["cancel_event"] = self.cancel_event
            if self._suporta_item_status:
                call_kwargs["on_item_status"] = lambda reg: self.item_status_emitido.emit(dict(reg))

            resultado = self._funcao(**call_kwargs)
            self.concluido.emit(resultado)
        except Exception as exc:
            self.erro_ocorrido.emit(str(exc))
        finally:
            if com_inicializado and pythoncom_mod is not None:
                try:
                    pythoncom_mod.CoUninitialize()
                except Exception:
                    pass
