"""
Diagnóstico e inspeção de sessão MAPI do Microsoft Outlook Clássico.
"""

from typing import Any, Dict, List, Tuple

from core.diagnostico.models import (
    OL_CONNECTION_DISCONNECTED,
    OL_CONNECTION_OFFLINE,
    ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
    StatusItemDiagnostico,
)
from core.diagnostico.windows_utils import (
    _abrir_executavel_office,
    _extrair_hresult_texto,
    _finalizar_com_seguro,
    _inicializar_com_se_preciso,
    _listar_perfis_mapi_outlook,
    _localizar_executavel_office,
    _progid_registrado,
    _resolver_hook,
    listar_processos_em_execucao,
    novo_outlook_ativado_registro,
    win32,
)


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
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """Monta o par (app, conta) quando o Outlook Clássico está instalado mas não verificado via COM."""
    if iniciando:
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
            "para iniciar o Outlook e concluir eventual confirmação em duas etapas (2FA)."
        )

    detalhes_app: Dict[str, Any] = {
        "progid_ok": True,
        "exe_path": str(exe_path or ""),
        "proc_classic": proc_classic,
        "novo_outlook": novo_outlook_ativo,
    }
    if iniciando:
        detalhes_app["iniciando"] = True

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


def _avaliar_sessao_outlook_itens(
    sessao: Dict[str, Any],
    *,
    exe_path: Any,
    novo_outlook_ativo: bool,
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """Converte a inspeção MAPI em itens de aplicativo e conta."""
    app_item = StatusItemDiagnostico(
        chave="outlook",
        nome="Microsoft Outlook Clássico",
        nivel="OK",
        resumo="Outlook Clássico ativo e respondendo.",
        detalhes={
            "progid_ok": True,
            "exe_path": str(exe_path or ""),
            "proc_classic": True,
            "novo_outlook": novo_outlook_ativo,
        },
    )

    contas = sessao["contas"]
    if sessao["qtd_contas"] == 0:
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="ERRO",
            resumo="Nenhuma conta de e-mail conectada no Outlook Clássico.",
            orientacao="No Outlook Clássico, entre com sua conta institucional e aguarde a sincronização.",
            detalhes=sessao,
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
            detalhes=sessao,
        )
        return app_item, conta_item

    conta_item = StatusItemDiagnostico(
        chave="conta_outlook",
        nome="Conta / Login do Outlook",
        nivel="OK",
        resumo=f"Conectado e logado como: {principal}",
        detalhes=sessao,
    )
    return app_item, conta_item


def verificar_outlook_classic(
    testar_com: bool = False,
    *,
    iniciar_outlook: bool = True,
) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """
    Verifica instalação do Microsoft Outlook Clássico e estado de login/conta.
    - testar_com=False: checagem leve (Registro e processos) sem consultas COM/MAPI.
    - testar_com=True, iniciar_outlook=False: diagnóstico automático; consulta apenas sessão
      existente via GetActiveObject, sem nunca iniciar o Outlook.
    - testar_com=True, iniciar_outlook=True: teste manual; se estiver fechado e sem Novo Outlook
      bloqueando, abre o executável normalmente (sem -Embedding) para permitir login/2FA sem travar.
    Retorna tupla (item_aplicativo, item_conta_login).
    """
    fn_progid = _resolver_hook("_progid_registrado", _progid_registrado)
    fn_exe = _resolver_hook("_localizar_executavel_office", _localizar_executavel_office)
    fn_abrir_exe = _resolver_hook("_abrir_executavel_office", _abrir_executavel_office)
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
    fn_init_com = _resolver_hook("_inicializar_com_se_preciso", _inicializar_com_se_preciso)
    fn_fin_com = _resolver_hook("_finalizar_com_seguro", _finalizar_com_seguro)
    fn_insp = _resolver_hook(
        "inspecionar_sessao_outlook",
        inspecionar_sessao_outlook,
        "_inspecionar_sessao_outlook",
    )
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
    #    não inicia o Outlook nem presume conta verificada.
    if not testar_com or (not iniciar_outlook and not proc_classic):
        return _resultado_outlook_aguardando(
            exe_path=exe_path,
            proc_classic=proc_classic,
            novo_outlook_ativo=novo_outlook_ativo,
            perfis_mapi=perfis_mapi,
            iniciando=False,
        )

    # 3b. Teste manual com Outlook Clássico fechado:
    #     abre o processo normal (sem -Embedding/Dispatch) para permitir login/2FA sem travamentos.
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
        if exe_path is not None and fn_abrir_exe(exe_path):
            return (
                StatusItemDiagnostico(
                    chave="outlook",
                    nome="Microsoft Outlook Clássico",
                    nivel="OK",
                    resumo="Outlook Clássico aberto (aguardando inicialização e login).",
                    detalhes={
                        "progid_ok": True,
                        "exe_path": str(exe_path),
                        "proc_classic": False,
                        "iniciando": True,
                        "aberto_local": True,
                        "novo_outlook": False,
                    },
                ),
                StatusItemDiagnostico(
                    chave="conta_outlook",
                    nome="Conta / Login do Outlook",
                    nivel="AVISO",
                    resumo="Outlook Clássico iniciado; conclua eventual confirmação em duas etapas (2FA).",
                    orientacao=(
                        "Se a janela de confirmação em duas etapas abrir no Outlook, conclua o acesso por lá. "
                        "O Gerador atualizará o status automaticamente em seguida."
                    ),
                    detalhes={"perfis": perfis_mapi, "proc_classic": False, "conta_verificada": False},
                ),
            )
        return _resultado_outlook_aguardando(
            exe_path=exe_path,
            proc_classic=False,
            novo_outlook_ativo=novo_outlook_ativo,
            perfis_mapi=perfis_mapi,
            iniciando=False,
        )

    # 4. Inspeção de sessão COM/MAPI existente apenas via GetActiveObject (nunca Dispatch/Quit)
    if win32_mod is None:
        return (
            StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "ERRO", "pywin32 indisponível."),
            StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "AVISO", "Não verificado."),
        )

    com_local = fn_init_com()
    outlook = None
    try:
        try:
            outlook = win32_mod.GetActiveObject("Outlook.Application")
        except Exception:
            return _resultado_outlook_aguardando(
                exe_path=exe_path,
                proc_classic=proc_classic,
                novo_outlook_ativo=novo_outlook_ativo,
                perfis_mapi=perfis_mapi,
                iniciando=True,
            )

        # Se o processo ainda não abriu nenhuma janela principal (Explorers == 0),
        # evita consultar MAPI durante inicialização ou confirmação 2FA em curso.
        exp = getattr(outlook, "Explorers", None)
        cnt = getattr(exp, "Count", None) if exp is not None else None
        if isinstance(cnt, int) and not isinstance(cnt, bool) and cnt == 0:
            return _resultado_outlook_aguardando(
                exe_path=exe_path,
                proc_classic=proc_classic,
                novo_outlook_ativo=novo_outlook_ativo,
                perfis_mapi=perfis_mapi,
                iniciando=True,
            )

        sessao = fn_insp(outlook)
        if not sessao.get("contas_inspecionadas", True):
            return _resultado_outlook_aguardando(
                exe_path=exe_path,
                proc_classic=proc_classic,
                novo_outlook_ativo=novo_outlook_ativo,
                perfis_mapi=perfis_mapi,
                iniciando=True,
            )

        return _avaliar_sessao_outlook_itens(
            sessao,
            exe_path=exe_path,
            novo_outlook_ativo=novo_outlook_ativo,
        )
    except Exception:
        return _resultado_outlook_aguardando(
            exe_path=exe_path,
            proc_classic=proc_classic,
            novo_outlook_ativo=novo_outlook_ativo,
            perfis_mapi=perfis_mapi,
            iniciando=True,
        )
    finally:
        outlook = None
        fn_fin_com(com_local)
