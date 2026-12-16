"""
Diagnóstico e inspeção de sessão MAPI do Microsoft Outlook Clássico.
"""

import threading
import time
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from core.diagnostico.models import (
    OL_CONNECTION_DISCONNECTED,
    OL_CONNECTION_OFFLINE,
    ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
    StatusItemDiagnostico,
)
from core.diagnostico.windows_utils import (
    _abrir_executavel_office,
    _encerrar_pids,
    _extrair_hresult_texto,
    _finalizar_com_seguro,
    _inicializar_com_se_preciso,
    _listar_contas_perfil_mapi_outlook,
    _listar_perfis_mapi_outlook,
    _listar_pids_processo,
    _localizar_executavel_office,
    _progid_registrado,
    _resolver_hook,
    listar_processos_em_execucao,
    novo_outlook_ativado_registro,
    win32,
)

_esperar_outlook = time.sleep
_TIMEOUT_SONDA_OUTLOOK_S = 12.0
_SONDA_LOCK = threading.Lock()
_SONDA_PIDS_ANTES: Optional[Set[int]] = None


def traduzir_erro_outlook(exc: Exception) -> str:
    """Converte exceções técnicas COM do Microsoft Outlook em orientação objetiva."""
    info = _extrair_hresult_texto(exc)
    if "-2147221005" in info or "cadeia de classe inválida" in info or "invalid class string" in info:
        return (
            "Microsoft Outlook Clássico não está instalado ou apenas o 'Novo Outlook' está ativo.\n"
            f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
            "• Caso não esteja instalado, solicite o Microsoft Outlook Clássico (Microsoft 365 / Office Desktop)."
        )
    if "-2147221164" in info or "classe não registrada" in info or "class not registered" in info:
        return (
            "A integração automática (COM) do Outlook Clássico não está registrada no Windows.\n"
            f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
            "• Se já estiver no Outlook Clássico, execute o 'Reparo Rápido' do Microsoft Office."
        )
    if "-2146959355" in info or "-2147467259" in info or "servidor de execução" in info or "server execution failed" in info:
        return (
            "Não foi possível conectar ao Outlook Clássico (conflito de sessão ou Outlook travado em janela inicial).\n"
            "• Abra o 'Outlook (clássico)' manualmente, aguarde sua caixa de entrada carregar por completo e tente novamente."
        )
    if "não há nenhuma conta" in info or "sem conta" in info:
        return str(exc)
    return (
        "Não foi possível se conectar ao Microsoft Outlook Clássico.\n"
        f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
        "• Confirme também que sua conta institucional está conectada e online.\n"
        f"Detalhe técnico: {exc}"
    )


def inspecionar_sessao_outlook(outlook: Any) -> Dict[str, Any]:
    """Lê namespace MAPI, contas logadas, usuário atual e estado Offline."""
    ns = outlook.GetNamespace("MAPI")
    contas: List[str] = []
    contas_inspecionadas = False
    try:
        accounts = ns.Accounts
        qtd_raw = getattr(accounts, "Count", None)
        if isinstance(qtd_raw, int) and not isinstance(qtd_raw, bool):
            contas_inspecionadas = True
            for idx in range(1, max(0, qtd_raw) + 1):
                acc = accounts.Item(idx)
                smtp = str(getattr(acc, "SmtpAddress", "") or "").strip()
                disp = str(getattr(acc, "DisplayName", "") or "").strip()
                ident = smtp or disp
                if ident and ident not in contas:
                    contas.append(ident)
    except Exception:
        pass

    current_user = ""
    try:
        cu = ns.CurrentUser
        if cu is not None:
            addr = getattr(cu, "Address", None)
            name = getattr(cu, "Name", None)
            val = addr if isinstance(addr, str) and addr.strip() else name
            if isinstance(val, str):
                current_user = val.strip()
    except Exception:
        pass

    offline = False
    try:
        raw_off = getattr(ns, "Offline", None)
        if isinstance(raw_off, bool):
            offline = raw_off
        elif isinstance(raw_off, int):
            offline = bool(raw_off)
    except Exception:
        pass

    conn_mode = None
    try:
        raw_mode = getattr(ns, "ExchangeConnectionMode", None)
        if isinstance(raw_mode, int) and not isinstance(raw_mode, bool):
            conn_mode = raw_mode
    except Exception:
        pass

    return {
        "contas": contas,
        "qtd_contas": len(contas),
        "contas_inspecionadas": contas_inspecionadas,
        "current_user": current_user,
        "offline": offline,
        "exchange_connection_mode": conn_mode,
    }


_inspecionar_sessao_outlook = inspecionar_sessao_outlook


def _resultado_outlook_aguardando(
    *,
    exe_path: Any,
    proc_classic: bool,
    novo_outlook_ativo: bool,
    perfis_mapi: List[str],
    iniciando: bool = False,
    aberto_local: bool = False,
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """Monta o par (app, conta) quando o Outlook Clássico está instalado mas não verificado via COM."""
    if aberto_local:
        resumo_app = "Outlook Clássico aberto (aguardando conclusão do login/2FA)."
        resumo_conta = "Outlook Clássico iniciado; conclua eventual confirmação em duas etapas (2FA)."
        ori_conta = (
            "Se a janela de confirmação em duas etapas abrir no Outlook, conclua o acesso por lá. "
            "O Gerador atualizará o status automaticamente em seguida."
        )
    elif iniciando:
        resumo_app = "Outlook Clássico iniciando (aguardando sessão COM responder)."
        resumo_conta = "Aguardando o Outlook Clássico concluir a inicialização para verificar a conta."
        ori_conta = "Conclua eventual abertura ou login no Outlook Clássico; a conta será revalidada automaticamente."
    elif proc_classic:
        resumo_app = "Microsoft Outlook Clássico em execução."
        resumo_conta = "Aguardando o Outlook Clássico para verificar a conta."
        ori_conta = "A conta será verificada automaticamente em segundo plano assim que a sessão responder."
    else:
        resumo_app = "Microsoft Outlook Clássico instalado (fechado no momento)."
        resumo_conta = "Aguardando o Outlook Clássico para verificar a conta."
        ori_conta = (
            "Abra o 'Outlook (clássico)' pelo Menu Iniciar ou clique em 'Testar Conexão Outlook' "
            "para verificar a conta (e concluir eventual 2FA se solicitado)."
        )

    detalhes_app: Dict[str, Any] = {
        "progid_ok": True,
        "exe_path": str(exe_path or ""),
        "proc_classic": proc_classic,
        "novo_outlook": novo_outlook_ativo,
    }
    if iniciando or aberto_local:
        detalhes_app["iniciando"] = True
    if aberto_local:
        detalhes_app["aberto_local"] = True

    app_item = StatusItemDiagnostico(
        chave="outlook",
        nome="Microsoft Outlook Clássico",
        nivel="OK",
        resumo=resumo_app,
        detalhes=detalhes_app,
    )
    conta_item = StatusItemDiagnostico(
        chave="conta_outlook",
        nome="Conta / Login do Outlook",
        nivel="AVISO",
        resumo=resumo_conta,
        orientacao=ori_conta,
        detalhes={"perfis": perfis_mapi, "proc_classic": proc_classic, "conta_verificada": False},
    )
    return app_item, conta_item


def _resultado_outlook_conta_registro(
    *,
    exe_path: Any,
    contas_reg: List[str],
    perfis_mapi: List[str],
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """Monta par OK a partir da conta configurada no perfil MAPI do Registro quando o Outlook está fechado."""
    principal = contas_reg[0]
    app_item = StatusItemDiagnostico(
        chave="outlook",
        nome="Microsoft Outlook Clássico",
        nivel="OK",
        resumo="Microsoft Outlook Clássico instalado (fechado no momento).",
        detalhes={
            "progid_ok": True,
            "exe_path": str(exe_path or ""),
            "proc_classic": False,
            "novo_outlook": False,
        },
    )
    conta_item = StatusItemDiagnostico(
        chave="conta_outlook",
        nome="Conta / Login do Outlook",
        nivel="OK",
        resumo=f"Conta configurada no Outlook Clássico: {principal} (Outlook fechado no momento).",
        orientacao="",
        detalhes={
            "contas": list(contas_reg),
            "qtd_contas": len(contas_reg),
            "perfis": list(perfis_mapi),
            "proc_classic": False,
            "conta_verificada": False,
            "origem": "registro_mapi",
        },
    )
    return app_item, conta_item


def _avaliar_sessao_outlook_itens(
    sessao: Dict[str, Any],
    *,
    exe_path: Any,
    novo_outlook_ativo: bool,
    fechado_apos_sonda: bool = False,
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """Converte a inspeção MAPI em itens de aplicativo e conta."""
    resumo_app = (
        "Outlook Clássico respondendo normalmente (fechado no momento)."
        if fechado_apos_sonda
        else "Outlook Clássico ativo e respondendo."
    )
    proc_classic_val = not fechado_apos_sonda
    app_item = StatusItemDiagnostico(
        chave="outlook",
        nome="Microsoft Outlook Clássico",
        nivel="OK",
        resumo=resumo_app,
        detalhes={
            "progid_ok": True,
            "exe_path": str(exe_path or ""),
            "proc_classic": proc_classic_val,
            "novo_outlook": novo_outlook_ativo,
            "verificado_com": True,
        },
    )

    detalhes_conta = dict(sessao)
    detalhes_conta["conta_verificada"] = True
    detalhes_conta["origem"] = "com_mapi"
    detalhes_conta["proc_classic"] = proc_classic_val

    contas = sessao["contas"]
    if sessao["qtd_contas"] == 0:
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo="Nenhuma conta de e-mail conectada no Outlook Clássico.",
            orientacao="No Outlook Clássico, entre com sua conta institucional e aguarde a sincronização.",
            detalhes=detalhes_conta,
        )
        return app_item, conta_item

    principal = contas[0]
    if sessao["offline"] or sessao["exchange_connection_mode"] in (OL_CONNECTION_OFFLINE, OL_CONNECTION_DISCONNECTED):
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo=f"Conta '{principal}' está em modo Offline / Desconectado.",
            orientacao=(
                "No Outlook Clássico, acesse a aba 'Enviar/Receber' e desative 'Trabalhar Offline' "
                "(e verifique se não há pedido de senha/MFA pendente)."
            ),
            detalhes=detalhes_conta,
        )
        return app_item, conta_item

    resumo_conta = (
        f"Conta verificada: {principal} (Outlook fechado no momento)."
        if fechado_apos_sonda
        else f"Conectado e logado como: {principal}"
    )
    conta_item = StatusItemDiagnostico(
        chave="conta_outlook",
        nome="Conta / Login do Outlook",
        nivel="OK",
        resumo=resumo_conta,
        detalhes=detalhes_conta,
    )
    return app_item, conta_item


def _inspecionar_rot_com_estado(
    win32_mod: Any,
    fn_insp: Callable[[Any], Dict[str, Any]],
) -> Tuple[Optional[Dict[str, Any]], bool]:
    """Consulta GetActiveObject uma única vez e informa (sessao, rot_sem_janela)."""
    outlook = None
    try:
        outlook = win32_mod.GetActiveObject("Outlook.Application")
        exp = getattr(outlook, "Explorers", None)
        cnt = getattr(exp, "Count", None) if exp is not None else None
        if isinstance(cnt, int) and not isinstance(cnt, bool) and cnt == 0:
            return None, True
        sessao = fn_insp(outlook)
        if not sessao.get("contas_inspecionadas", True):
            return None, False
        return sessao, False
    except Exception:
        return None, False
    finally:
        outlook = None


def _tentar_inspecionar_rot(
    win32_mod: Any,
    fn_insp: Callable[[Any], Dict[str, Any]],
) -> Optional[Dict[str, Any]]:
    """Consulta sessão existente via GetActiveObject quando a janela principal já está pronta."""
    return _inspecionar_rot_com_estado(win32_mod, fn_insp)[0]


def limpar_sonda_outlook_pendente() -> None:
    """Encerra apenas processos de sonda COM criados pelo Gerador se o app fechar antes do término."""
    with _SONDA_LOCK:
        pids_antes = None if _SONDA_PIDS_ANTES is None else set(_SONDA_PIDS_ANTES)
    if pids_antes is None:
        return
    fn_pids = _resolver_hook("_listar_pids_processo", _listar_pids_processo)
    fn_encerrar = _resolver_hook("_encerrar_pids", _encerrar_pids)
    pids_novos = fn_pids("outlook.exe") - pids_antes
    if pids_novos:
        fn_encerrar(pids_novos)


def _aguardar_encerramento_pids_sonda(
    pids_antes: Set[int],
    fn_pids: Callable[[str], Set[int]],
    fn_encerrar_pids: Callable[[Set[int]], None],
    fn_sleep: Callable[[float], None],
    *,
    max_tentativas: int = 15,
    intervalo_s: float = 0.2,
) -> None:
    """Aguarda a saída limpa do processo da sonda após Quit() e limpa sobras se travar."""
    for _ in range(max_tentativas):
        if not (fn_pids("outlook.exe") - pids_antes):
            return
        fn_sleep(intervalo_s)
    restantes = fn_pids("outlook.exe") - pids_antes
    if restantes:
        fn_encerrar_pids(restantes)


def _sondar_outlook_com_silencioso(
    win32_mod: Any,
    fn_insp: Callable[[Any], Dict[str, Any]],
    fn_init_com: Callable[[], bool],
    fn_fin_com: Callable[[bool], None],
    *,
    timeout_s: float = _TIMEOUT_SONDA_OUTLOOK_S,
    usar_get_active: bool = False,
    encerrar_sem_janela: bool = True,
) -> Dict[str, Any]:
    """Executa sonda COM silenciosa com limite de tempo para evitar travamento em 2FA."""
    concluido = threading.Event()
    resultado: Dict[str, Any] = {
        "status": "timeout",
        "sessao": None,
        "erro": None,
        "fechou_local": False,
    }

    def _executar() -> None:
        com_local = fn_init_com()
        outlook = None
        try:
            if usar_get_active:
                outlook = win32_mod.GetActiveObject("Outlook.Application")
            else:
                outlook = win32_mod.Dispatch("Outlook.Application")
            sessao = fn_insp(outlook)
            if not sessao.get("contas_inspecionadas", True):
                resultado["status"] = "sem_inspecao"
            else:
                resultado["status"] = "ok"
                resultado["sessao"] = sessao
        except Exception as exc:
            resultado["status"] = "erro"
            resultado["erro"] = exc
        finally:
            if outlook is not None:
                if encerrar_sem_janela:
                    try:
                        exp = getattr(outlook, "Explorers", None)
                        cnt = getattr(exp, "Count", None) if exp is not None else None
                        if isinstance(cnt, int) and not isinstance(cnt, bool) and cnt == 0:
                            outlook.Quit()
                            resultado["fechou_local"] = True
                    except Exception:
                        pass
                outlook = None
            fn_fin_com(com_local)
            concluido.set()

    th = threading.Thread(target=_executar, daemon=True, name="sonda-outlook-com")
    th.start()
    if not concluido.wait(timeout=timeout_s):
        return {
            "status": "timeout",
            "sessao": None,
            "erro": None,
            "fechou_local": False,
        }
    return resultado


def verificar_outlook_classic(
    testar_com: bool = False,
    *,
    iniciar_outlook: bool = True,
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """
    Verifica instalação do Microsoft Outlook Clássico e estado de login/conta.
    - testar_com=False: checagem leve (Registro e processos) sem consultas COM/MAPI.
    - testar_com=True, iniciar_outlook=False: diagnóstico automático; consulta apenas sessão
      existente via GetActiveObject (ou perfil MAPI no Registro se fechado), sem nunca
      iniciar o Outlook ou chamar Dispatch/Quit.
    - testar_com=True, iniciar_outlook=True: teste manual; quando o Outlook está fechado,
      executa sonda COM silenciosa (sem abrir janela se autenticado) e só abre o Outlook
      interativamente quando precisa de conexão de conta ou 2FA.
    Retorna tupla (item_aplicativo, item_conta_login).
    """
    global _SONDA_PIDS_ANTES
    fn_progid = _resolver_hook("_progid_registrado", _progid_registrado)
    fn_exe = _resolver_hook("_localizar_executavel_office", _localizar_executavel_office)
    fn_abrir_exe = _resolver_hook("_abrir_executavel_office", _abrir_executavel_office)
    fn_pids = _resolver_hook("_listar_pids_processo", _listar_pids_processo)
    fn_encerrar_pids = _resolver_hook("_encerrar_pids", _encerrar_pids)
    fn_sleep = _resolver_hook("_esperar_outlook", _esperar_outlook)
    fn_novo_reg = _resolver_hook(
        "novo_outlook_ativado_registro",
        novo_outlook_ativado_registro,
        "_novo_outlook_ativado_registro",
    )
    fn_procs = _resolver_hook(
        "listar_processos_em_execucao",
        listar_processos_em_execucao,
        "_listar_processos_em_execucao",
    )
    fn_perfis = _resolver_hook("_listar_perfis_mapi_outlook", _listar_perfis_mapi_outlook)
    fn_contas_reg = _resolver_hook("_listar_contas_perfil_mapi_outlook", _listar_contas_perfil_mapi_outlook)
    fn_init_com = _resolver_hook("_inicializar_com_se_preciso", _inicializar_com_se_preciso)
    fn_fin_com = _resolver_hook("_finalizar_com_seguro", _finalizar_com_seguro)
    fn_insp = _resolver_hook(
        "inspecionar_sessao_outlook",
        inspecionar_sessao_outlook,
        "_inspecionar_sessao_outlook",
    )
    fn_sondar = _resolver_hook("_sondar_outlook_com_silencioso", _sondar_outlook_com_silencioso)
    timeout_sonda = _resolver_hook("_TIMEOUT_SONDA_OUTLOOK_S", _TIMEOUT_SONDA_OUTLOOK_S)
    win32_mod = _resolver_hook("win32", win32)

    progid_ok = fn_progid("Outlook.Application")
    exe_path = fn_exe("OUTLOOK.EXE")
    novo_outlook_reg = fn_novo_reg()
    processos = fn_procs()
    proc_classic = "outlook.exe" in processos
    proc_novo = "olk.exe" in processos
    novo_outlook_ativo = bool(novo_outlook_reg or proc_novo)
    perfis_mapi = fn_perfis()

    # 1. Outlook Clássico não encontrado no computador
    if not progid_ok and exe_path is None:
        if novo_outlook_ativo:
            resumo_app = "Apenas o 'Novo Outlook' foi detectado (Outlook Clássico não encontrado)."
            ori_app = ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO
        else:
            resumo_app = "Outlook Clássico (OUTLOOK.EXE) não encontrado neste computador."
            ori_app = "Instale o Microsoft Outlook Clássico (Office/Microsoft 365 Desktop) antes de enviar e-mails."
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="ERRO",
            resumo=resumo_app,
            orientacao=ori_app,
            detalhes={"progid_ok": False, "exe_path": "", "novo_outlook": novo_outlook_ativo},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="AVISO",
            resumo="Aguardando instalação do Outlook Clássico.",
            orientacao="",
            detalhes={},
        )
        return app_item, conta_item

    # 2. COM ausente mesmo com OUTLOOK.EXE presente
    if not progid_ok and exe_path is not None:
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="ERRO",
            resumo="Outlook Clássico localizado, mas registro COM está ausente.",
            orientacao="Execute o 'Reparo Rápido' do Microsoft Office ou abra o Outlook Clássico manualmente.",
            detalhes={"progid_ok": False, "exe_path": str(exe_path)},
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="AVISO",
            resumo="Aguardando reparo do Outlook Clássico.",
            detalhes={},
        )
        return app_item, conta_item

    # 3. Checagem leve (sem COM/MAPI) ou diagnóstico automático com Clássico fechado:
    #    não inicia o Outlook; se houver conta configurada no perfil MAPI (sem Novo Outlook ativo),
    #    reconhece como configurada sem obrigar abertura manual nem teste COM.
    if not testar_com or (not iniciar_outlook and not proc_classic):
        if not proc_classic and not novo_outlook_ativo:
            contas_reg = fn_contas_reg()
            if contas_reg:
                return _resultado_outlook_conta_registro(
                    exe_path=exe_path,
                    contas_reg=contas_reg,
                    perfis_mapi=perfis_mapi,
                )
        return _resultado_outlook_aguardando(
            exe_path=exe_path,
            proc_classic=proc_classic,
            novo_outlook_ativo=novo_outlook_ativo,
            perfis_mapi=perfis_mapi,
            iniciando=False,
        )

    # 3b. Teste manual com Outlook Clássico fechado: sonda COM silenciosa primeiro;
    #     só abre o Outlook se não houver conta conectada ou se a sonda travar (2FA).
    if not proc_classic:
        if novo_outlook_ativo:
            return (
                StatusItemDiagnostico(
                    chave="outlook",
                    nome="Microsoft Outlook Clássico",
                    nivel="ERRO",
                    resumo="O 'Novo Outlook' impediu a abertura automática do Outlook Clássico.",
                    orientacao=ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
                    detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "novo_outlook": True},
                ),
                StatusItemDiagnostico(
                    chave="conta_outlook",
                    nome="Conta / Login do Outlook",
                    nivel="AVISO",
                    resumo="Aguardando abertura do Outlook Clássico para verificar a conta.",
                    detalhes={"perfis": perfis_mapi, "proc_classic": False, "conta_verificada": False},
                ),
            )
        if win32_mod is None:
            return (
                StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "ERRO", "pywin32 indisponível."),
                StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "AVISO", "Não verificado."),
            )

        pids_antes = fn_pids("outlook.exe")
        with _SONDA_LOCK:
            _SONDA_PIDS_ANTES = set(pids_antes)
        try:
            sonda = fn_sondar(
                win32_mod,
                fn_insp,
                fn_init_com,
                fn_fin_com,
                timeout_s=timeout_sonda,
            )
            status_sonda = sonda.get("status")
            if status_sonda == "ok" and sonda.get("sessao") is not None:
                sessao_sonda = sonda["sessao"]
                if bool(sonda.get("fechou_local")):
                    _aguardar_encerramento_pids_sonda(
                        pids_antes, fn_pids, fn_encerrar_pids, fn_sleep
                    )
                if sessao_sonda["qtd_contas"] == 0:
                    if exe_path is not None:
                        fn_abrir_exe(exe_path, minimizado=False)
                    return _avaliar_sessao_outlook_itens(
                        sessao_sonda,
                        exe_path=exe_path,
                        novo_outlook_ativo=novo_outlook_ativo,
                        fechado_apos_sonda=False,
                    )
                return _avaliar_sessao_outlook_itens(
                    sessao_sonda,
                    exe_path=exe_path,
                    novo_outlook_ativo=novo_outlook_ativo,
                    fechado_apos_sonda=bool(sonda.get("fechou_local")),
                )

            if status_sonda in ("timeout", "sem_inspecao"):
                pids_novos = fn_pids("outlook.exe") - pids_antes
                if pids_novos:
                    fn_encerrar_pids(pids_novos)
                    fn_sleep(0.5)
                if exe_path is not None and fn_abrir_exe(exe_path, minimizado=False):
                    return _resultado_outlook_aguardando(
                        exe_path=exe_path,
                        proc_classic=True,
                        novo_outlook_ativo=novo_outlook_ativo,
                        perfis_mapi=perfis_mapi,
                        iniciando=True,
                        aberto_local=True,
                    )
                return _resultado_outlook_aguardando(
                    exe_path=exe_path,
                    proc_classic=False,
                    novo_outlook_ativo=novo_outlook_ativo,
                    perfis_mapi=perfis_mapi,
                    iniciando=False,
                )

            exc_sonda = sonda.get("erro")
            return (
                StatusItemDiagnostico(
                    chave="outlook",
                    nome="Microsoft Outlook Clássico",
                    nivel="ERRO",
                    resumo="Falha ao conectar ao Outlook Clássico.",
                    orientacao=traduzir_erro_outlook(exc_sonda if isinstance(exc_sonda, Exception) else Exception(exc_sonda)),
                    detalhes={"progid_ok": True, "exe_path": str(exe_path or "")},
                ),
                StatusItemDiagnostico(
                    chave="conta_outlook",
                    nome="Conta / Login do Outlook",
                    nivel="AVISO",
                    resumo="Não foi possível validar a conta devido à falha de conexão.",
                    detalhes={"perfis": perfis_mapi, "proc_classic": False, "conta_verificada": False},
                ),
            )
        finally:
            with _SONDA_LOCK:
                _SONDA_PIDS_ANTES = None

    # 4. Inspeção de sessão COM/MAPI já em execução via GetActiveObject (nunca Dispatch/Quit)
    if win32_mod is None:
        return (
            StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "ERRO", "pywin32 indisponível."),
            StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "AVISO", "Não verificado."),
        )

    com_local = fn_init_com()
    try:
        tentativas = 1 if not iniciar_outlook else 38
        sessao: Optional[Dict[str, Any]] = None
        processo_ainda_ativo = True
        sonda_sem_janela_tentada = False
        for idx in range(tentativas):
            sessao, rot_sem_janela = _inspecionar_rot_com_estado(win32_mod, fn_insp)
            if sessao is not None:
                break
            if iniciar_outlook and rot_sem_janela and not sonda_sem_janela_tentada:
                sonda_sem_janela_tentada = True
                sonda_rot = fn_sondar(
                    win32_mod,
                    fn_insp,
                    fn_init_com,
                    fn_fin_com,
                    timeout_s=min(float(timeout_sonda), 8.0),
                    usar_get_active=True,
                    encerrar_sem_janela=False,
                )
                if sonda_rot.get("status") == "ok" and sonda_rot.get("sessao") is not None:
                    return _avaliar_sessao_outlook_itens(
                        sonda_rot["sessao"],
                        exe_path=exe_path,
                        novo_outlook_ativo=novo_outlook_ativo,
                        fechado_apos_sonda=True,
                    )
                if sonda_rot.get("status") == "timeout":
                    break
            if idx + 1 < tentativas:
                fn_sleep(0.4)
                if "outlook.exe" not in fn_procs():
                    processo_ainda_ativo = False
                    break

        if sessao is None:
            return _resultado_outlook_aguardando(
                exe_path=exe_path,
                proc_classic=processo_ainda_ativo,
                novo_outlook_ativo=novo_outlook_ativo,
                perfis_mapi=perfis_mapi,
                iniciando=processo_ainda_ativo,
                aberto_local=False,
            )

        return _avaliar_sessao_outlook_itens(
            sessao,
            exe_path=exe_path,
            novo_outlook_ativo=novo_outlook_ativo,
        )
    finally:
        fn_fin_com(com_local)
