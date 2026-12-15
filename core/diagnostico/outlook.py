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


def verificar_outlook_classic(testar_com: bool = False) -> Tuple[StatusItemDiagnostico, StatusItemDiagnostico]:
    """
    Verifica instalação do Microsoft Outlook Clássico e estado de login/conta.
    - testar_com=False: checagem leve (Registro + processos + GetActiveObject se já estiver aberto),
      sem obrigar o usuário a abrir o Outlook manualmente quando está fechado.
    - testar_com=True: tenta conectar automaticamente via COM (GetActiveObject ou Dispatch) e valida conta/online.
    Retorna tupla (item_aplicativo, item_conta_login).
    """
    fn_progid = _resolver_hook("_progid_registrado", _progid_registrado)
    fn_exe = _resolver_hook("_localizar_executavel_office", _localizar_executavel_office)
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
    perfis_mapi = fn_perfis()

    # 1. Outlook Clássico não encontrado no computador
    if not progid_ok and exe_path is None:
        if novo_outlook_reg or proc_novo:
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
            detalhes={"progid_ok": False, "exe_path": "", "novo_outlook": bool(novo_outlook_reg or proc_novo)},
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

    # 3. Outlook Clássico instalado e fechado no momento:
    #    não obriga abrir manualmente; a conexão automática via COM ocorre sob demanda.
    if not proc_classic and not testar_com:
        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="OK",
            resumo="Microsoft Outlook Clássico instalado e pronto.",
            detalhes={
                "progid_ok": True,
                "exe_path": str(exe_path or ""),
                "proc_classic": False,
                "novo_outlook": bool(novo_outlook_reg or proc_novo),
            },
        )
        conta_item = StatusItemDiagnostico(
            chave="conta_outlook",
            nome="Conta / Login do Outlook",
            nivel="OK",
            resumo="Pronta para conexão automática via Outlook Clássico.",
            detalhes={"perfis": perfis_mapi, "proc_classic": False},
        )
        return app_item, conta_item

    # 4. Sessão ativa (proc_classic já rodando ou testar_com=True -> conecta automaticamente via Dispatch)
    if win32_mod is None:
        return (
            StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "ERRO", "pywin32 indisponível."),
            StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "AVISO", "Não verificado."),
        )

    com_local = fn_init_com()
    outlook = None
    criado_local = False
    try:
        try:
            outlook = win32_mod.GetActiveObject("Outlook.Application")
        except Exception:
            if not testar_com:
                return (
                    StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook Clássico ativo."),
                    StatusItemDiagnostico(
                        "conta_outlook",
                        "Conta / Login do Outlook",
                        "OK",
                        "Pronta para conexão automática via Outlook Clássico.",
                    ),
                )
            outlook = win32_mod.Dispatch("Outlook.Application")
            criado_local = True

        app_item = StatusItemDiagnostico(
            chave="outlook",
            nome="Microsoft Outlook Clássico",
            nivel="OK",
            resumo="Outlook Clássico ativo e respondendo.",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "proc_classic": True},
        )

        sessao = fn_insp(outlook)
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
    except Exception as exc:
        if (novo_outlook_reg or proc_novo) and not proc_classic:
            resumo_err = "O 'Novo Outlook' impediu a conexão automática com o Outlook Clássico."
            ori_err = ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO
        else:
            resumo_err = "Falha ao conectar ao Outlook Clássico."
            ori_err = traduzir_erro_outlook(exc)
        return (
            StatusItemDiagnostico(
                chave="outlook",
                nome="Microsoft Outlook Clássico",
                nivel="ERRO",
                resumo=resumo_err,
                orientacao=ori_err,
            ),
            StatusItemDiagnostico(
                chave="conta_outlook",
                nome="Conta / Login do Outlook",
                nivel="AVISO",
                resumo="Não foi possível validar a conta devido à falha de conexão.",
            ),
        )
    finally:
        if criado_local and outlook is not None:
            try:
                exp = getattr(outlook, "Explorers", None)
                cnt = getattr(exp, "Count", None) if exp is not None else None
                if isinstance(cnt, int) and not isinstance(cnt, bool) and cnt == 0:
                    outlook.Quit()
            except Exception:
                pass
            outlook = None
        fn_fin_com(com_local)
