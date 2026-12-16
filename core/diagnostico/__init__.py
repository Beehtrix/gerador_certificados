"""
Pacote de diagnóstico preventivo do ambiente Windows/Office para o Gerador de Certificados ANM.
Reexporta todos os símbolos públicos (e aliases legados) preservando compatibilidade integral.
"""

from pathlib import Path
from typing import Optional

from core.diagnostico.models import (
    OL_CONNECTION_DISCONNECTED,
    OL_CONNECTION_OFFLINE,
    ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
    RelatorioDiagnosticoAmbiente,
    StatusItemDiagnostico,
    _OL_CONNECTION_DISCONNECTED,
    _OL_CONNECTION_OFFLINE,
    _VERSOES_OFFICE,
    preservar_verificacoes_com,
)
from core.diagnostico.outlook import (
    _TIMEOUT_SONDA_OUTLOOK_S,
    _esperar_outlook,
    _inspecionar_sessao_outlook,
    _sondar_outlook_com_silencioso,
    inspecionar_sessao_outlook,
    limpar_sonda_outlook_pendente,
    traduzir_erro_outlook,
    verificar_outlook_classic,
)
from core.diagnostico.powerpoint import (
    traduzir_erro_powerpoint,
    verificar_powerpoint,
)
from core.diagnostico.recursos import (
    _descrever_temporarios_office,
    verificar_recursos_sistema,
)
from core.diagnostico.windows_utils import (
    _PROCESSENTRY32W,
    _abrir_executavel_office,
    _encerrar_pids,
    _extrair_hresult_texto,
    _finalizar_com_seguro,
    _inicializar_com_se_preciso,
    _ler_valor_registro,
    _listar_contas_perfil_mapi_outlook,
    _listar_perfis_mapi_outlook,
    _listar_pids_processo,
    _listar_processos_em_execucao,
    _listar_subchaves_registro,
    _localizar_executavel_office,
    _novo_outlook_ativado_registro,
    _progid_registrado,
    listar_processos_em_execucao,
    novo_outlook_ativado_registro,
    pythoncom,
    win32,
    winreg,
)


def verificar_ambiente_completo(
    raiz_dados: Optional[Path] = None,
    pasta_curso: Optional[Path] = None,
    testar_com: bool = False,
    *,
    iniciar_powerpoint: bool = True,
    iniciar_outlook: bool = True,
) -> RelatorioDiagnosticoAmbiente:
    """Permite testar a conta do Outlook sem iniciar o PowerPoint ou o Outlook na abertura."""
    ppt_item = verificar_powerpoint(testar_com=testar_com and iniciar_powerpoint)
    if iniciar_outlook:
        out_app, out_conta = verificar_outlook_classic(testar_com=testar_com)
    else:
        out_app, out_conta = verificar_outlook_classic(testar_com=testar_com, iniciar_outlook=False)
    rec_item = verificar_recursos_sistema(raiz_dados=raiz_dados, pasta_curso=pasta_curso)
    return RelatorioDiagnosticoAmbiente(
        itens=[ppt_item, out_app, out_conta, rec_item],
        modo_completo=testar_com,
    )


__all__ = [
    "OL_CONNECTION_DISCONNECTED",
    "OL_CONNECTION_OFFLINE",
    "ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO",
    "RelatorioDiagnosticoAmbiente",
    "StatusItemDiagnostico",
    "_OL_CONNECTION_DISCONNECTED",
    "_OL_CONNECTION_OFFLINE",
    "_PROCESSENTRY32W",
    "_TIMEOUT_SONDA_OUTLOOK_S",
    "_VERSOES_OFFICE",
    "_abrir_executavel_office",
    "_descrever_temporarios_office",
    "_encerrar_pids",
    "_esperar_outlook",
    "_extrair_hresult_texto",
    "_finalizar_com_seguro",
    "_inicializar_com_se_preciso",
    "_inspecionar_sessao_outlook",
    "_ler_valor_registro",
    "_listar_contas_perfil_mapi_outlook",
    "_listar_perfis_mapi_outlook",
    "_listar_pids_processo",
    "_listar_processos_em_execucao",
    "_listar_subchaves_registro",
    "_localizar_executavel_office",
    "_novo_outlook_ativado_registro",
    "_progid_registrado",
    "_sondar_outlook_com_silencioso",
    "inspecionar_sessao_outlook",
    "limpar_sonda_outlook_pendente",
    "listar_processos_em_execucao",
    "novo_outlook_ativado_registro",
    "preservar_verificacoes_com",
    "pythoncom",
    "traduzir_erro_outlook",
    "traduzir_erro_powerpoint",
    "verificar_ambiente_completo",
    "verificar_outlook_classic",
    "verificar_powerpoint",
    "verificar_recursos_sistema",
    "win32",
    "winreg",
]
