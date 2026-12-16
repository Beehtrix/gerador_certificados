"""
Modelos e constantes de diagnóstico do ambiente Windows/Office.
"""

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List, Optional


OL_CONNECTION_OFFLINE = 100
OL_CONNECTION_DISCONNECTED = 200
_OL_CONNECTION_OFFLINE = OL_CONNECTION_OFFLINE
_OL_CONNECTION_DISCONNECTED = OL_CONNECTION_DISCONNECTED
_VERSOES_OFFICE = ("16.0", "15.0", "14.0")

ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO = (
    "1ª opção (recomendada): Abra o 'Outlook (clássico)' pelo Menu Iniciar e faça login "
    "— geralmente isso já basta, sem precisar desativar o Novo Outlook.\n"
    "2ª opção: Caso prefira, desligue a chave 'Novo Outlook' no canto superior direito."
)


@dataclass
class StatusItemDiagnostico:
    """Resultado individual de uma verificação de pré-requisito."""

    chave: str
    nome: str
    nivel: str  # "OK" | "AVISO" | "ERRO"
    resumo: str
    orientacao: str = ""
    detalhes: Dict[str, Any] = field(default_factory=dict)


@dataclass
class RelatorioDiagnosticoAmbiente:
    """Relatório consolidado do ambiente operacional e recursos do aplicativo."""

    itens: List[StatusItemDiagnostico]
    executado_em: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    modo_completo: bool = False

    @property
    def qtd_erros(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "ERRO")

    @property
    def qtd_avisos(self) -> int:
        return sum(1 for item in self.itens if item.nivel == "AVISO")

    @property
    def nivel_geral(self) -> str:
        if self.qtd_erros > 0:
            return "ERRO"
        if self.qtd_avisos > 0:
            return "AVISO"
        return "OK"

    def obter(self, chave: str) -> Optional[StatusItemDiagnostico]:
        for item in self.itens:
            if item.chave == chave:
                return item
        return None


def _extrair_conta_principal(conta_item: StatusItemDiagnostico) -> str:
    """Extrai o identificador principal da conta verificada para compor resumo idempotente."""
    det = conta_item.detalhes or {}
    contas = det.get("contas")
    if isinstance(contas, (list, tuple)) and contas:
        principal = str(contas[0] or "").strip()
        if principal:
            return principal

    texto = str(conta_item.resumo or "").strip()
    if not texto:
        return ""

    low = texto.lower()
    for prefixo in ("conectado e logado como:", "conta verificada:"):
        if low.startswith(prefixo):
            texto = texto[len(prefixo):].strip()
            break

    sufixo = "(outlook fechado no momento)"
    if texto.lower().endswith(f"{sufixo}."):
        texto = texto[: -(len(sufixo) + 1)].strip()
    elif texto.lower().endswith(sufixo):
        texto = texto[: -len(sufixo)].strip()

    return texto.rstrip(".").strip()


def _construir_conta_outlook_preservada(
    conta_ant: StatusItemDiagnostico,
    out_novo: StatusItemDiagnostico,
) -> StatusItemDiagnostico:
    """Preserva status OK da conta após verificação bem-sucedida quando o Outlook fecha ou reinicia."""
    det_out = out_novo.detalhes or {}
    proc_classic = bool(det_out.get("proc_classic", False))
    iniciando = bool(det_out.get("iniciando", False))
    if proc_classic and not iniciando:
        return conta_ant

    detalhes = dict(conta_ant.detalhes or {})
    detalhes["conta_verificada"] = True
    detalhes["proc_classic"] = proc_classic

    principal = _extrair_conta_principal(conta_ant)
    if proc_classic:
        resumo = f"Conta verificada: {principal}" if principal else conta_ant.resumo
    elif principal:
        resumo = f"Conta verificada: {principal} (Outlook fechado no momento)."
    elif "fechado no momento" in str(conta_ant.resumo or "").lower():
        resumo = conta_ant.resumo
    else:
        resumo = f"{str(conta_ant.resumo or '').rstrip('.')} (Outlook fechado no momento)."

    return StatusItemDiagnostico(
        chave=conta_ant.chave,
        nome=conta_ant.nome,
        nivel="OK",
        resumo=resumo,
        orientacao="",
        detalhes=detalhes,
    )


def _construir_app_outlook_preservado(out_novo: StatusItemDiagnostico) -> StatusItemDiagnostico:
    """Mantém texto uniforme do card do Outlook quando já foi validado nesta sessão e está fechado."""
    det_out = dict(out_novo.detalhes or {})
    if bool(det_out.get("proc_classic", False)):
        return out_novo
    det_out["proc_classic"] = False
    det_out["verificado_com"] = True
    return StatusItemDiagnostico(
        chave=out_novo.chave,
        nome=out_novo.nome,
        nivel="OK",
        resumo="Outlook Clássico respondendo normalmente (fechado no momento).",
        orientacao="",
        detalhes=det_out,
    )


def preservar_verificacoes_com(
    anterior: Optional[RelatorioDiagnosticoAmbiente],
    novo: RelatorioDiagnosticoAmbiente,
    *,
    preservar_powerpoint: bool = True,
    preservar_outlook: bool = True,
    manter_modo_completo: bool = False,
) -> RelatorioDiagnosticoAmbiente:
    """Preserva resultados COM válidos diante de checagens leves ou fechamento posterior do Outlook."""
    if anterior is None:
        return novo

    substituicoes: Dict[str, StatusItemDiagnostico] = {}

    if preservar_powerpoint:
        ppt_ant = anterior.obter("powerpoint")
        ppt_novo = novo.obter("powerpoint")
        if (
            ppt_ant is not None
            and ppt_novo is not None
            and ppt_ant.nivel == "OK"
            and ppt_ant.detalhes.get("versao")
            and ppt_novo.nivel == "OK"
            and ppt_novo.detalhes.get("progid_ok")
            and not ppt_novo.detalhes.get("versao")
        ):
            substituicoes["powerpoint"] = ppt_ant

    if preservar_outlook:
        out_ant = anterior.obter("outlook")
        out_novo = novo.obter("outlook")
        conta_ant = anterior.obter("conta_outlook")
        conta_novo = novo.obter("conta_outlook")
        conta_novo_sem_com = (
            conta_novo is not None
            and (
                conta_novo.nivel == "AVISO"
                or conta_novo.detalhes.get("conta_verificada") is False
            )
        )
        if (
            out_novo is not None
            and out_novo.nivel == "OK"
            and conta_ant is not None
            and conta_ant.detalhes.get("conta_verificada") is not False
            and conta_novo_sem_com
            and not out_novo.detalhes.get("aberto_local", False)
        ):
            if not novo.modo_completo and out_ant is not None and out_novo.detalhes.get("proc_classic"):
                substituicoes["outlook"] = out_ant
                substituicoes["conta_outlook"] = conta_ant
            elif conta_ant.nivel == "OK":
                substituicoes["conta_outlook"] = _construir_conta_outlook_preservada(conta_ant, out_novo)
                if not (out_novo.detalhes or {}).get("proc_classic", False):
                    substituicoes["outlook"] = _construir_app_outlook_preservado(out_novo)

    if not substituicoes:
        return novo

    itens = [substituicoes.get(it.chave, it) for it in novo.itens]
    return RelatorioDiagnosticoAmbiente(
        itens=itens,
        executado_em=novo.executado_em,
        modo_completo=novo.modo_completo or (manter_modo_completo and anterior.modo_completo),
    )
