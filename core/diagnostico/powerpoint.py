"""
Diagnóstico e tradução de erros COM do Microsoft PowerPoint Desktop.
"""

from core.diagnostico.models import StatusItemDiagnostico
from core.diagnostico.windows_utils import (
    _extrair_hresult_texto,
    _finalizar_com_seguro,
    _inicializar_com_se_preciso,
    _localizar_executavel_office,
    _progid_registrado,
    _resolver_hook,
    listar_processos_em_execucao,
    win32,
)


def traduzir_erro_powerpoint(exc: Exception, *, contexto: str = "com") -> str:
    """Converte exceções técnicas COM do Microsoft PowerPoint em mensagem clara.

    contexto="com" (padrão): falha ao criar/conectar a instância COM
    (Dispatch/CoCreateInstance), normalmente ligada a DCOM, política, EDR ou sessão.
    contexto="arquivo": falha ao salvar ou abrir arquivo no PowerPoint.
    """
    info = _extrair_hresult_texto(exc)
    if "-2147221005" in info or "cadeia de classe inválida" in info or "invalid class string" in info:
        return (
            "Microsoft PowerPoint Desktop não está instalado ou registrado neste computador.\n"
            "• O aplicativo precisa do Microsoft PowerPoint instalado localmente (versões Web ou LibreOffice não funcionam)."
        )
    if "-2147221164" in info or "classe não registrada" in info or "class not registered" in info:
        return (
            "A integração automática (COM) do Microsoft PowerPoint está desabilitada ou corrompida.\n"
            "• Abra o PowerPoint manualmente para concluir a ativação ou execute o 'Reparo Rápido' do Microsoft Office."
        )
    if "-2147417846" in info or "-2147418111" in info or "rejeitada pelo receptor" in info or "ocupado" in info:
        return (
            "O Microsoft PowerPoint está aguardando resposta de uma janela aberta (ex.: aviso de licença, ativação ou arquivo protegido).\n"
            "• Feche janelas/alertas pendentes no PowerPoint e tente novamente."
        )
    if "acesso negado" in info or "permission" in info or "-2147024891" in info:
        if contexto == "arquivo":
            return (
                "Sem permissão para salvar ou abrir arquivos no PowerPoint.\n"
                "• Verifique se o modelo ou algum certificado PDF já está aberto e tente novamente."
            )
        return (
            "Sem permissão para iniciar a automação COM do Microsoft PowerPoint.\n"
            "• Verifique bloqueios de DCOM, política corporativa, EDR ou execução em sessão sem permissão de automação COM.\n"
            "• Abra o PowerPoint manualmente uma vez e tente novamente."
        )
    return (
        "Não foi possível usar o Microsoft PowerPoint para gerar os certificados.\n"
        "• Verifique se o PowerPoint Desktop está instalado, ativado e sem janelas de alerta abertas.\n"
        f"Detalhe técnico: {exc}"
    )


def verificar_powerpoint(testar_com: bool = False) -> StatusItemDiagnostico:
    """
    Verifica disponibilidade do Microsoft PowerPoint Desktop.
    - testar_com=False: checa Registro (ProgID + POWERPNT.EXE) e processo já em execução.
    - testar_com=True: valida abertura/resposta COM real em thread segura.
    """
    fn_progid = _resolver_hook("_progid_registrado", _progid_registrado)
    fn_exe = _resolver_hook("_localizar_executavel_office", _localizar_executavel_office)
    fn_procs = _resolver_hook(
        "listar_processos_em_execucao",
        listar_processos_em_execucao,
        "_listar_processos_em_execucao",
    )
    fn_init_com = _resolver_hook("_inicializar_com_se_preciso", _inicializar_com_se_preciso)
    fn_fin_com = _resolver_hook("_finalizar_com_seguro", _finalizar_com_seguro)
    win32_mod = _resolver_hook("win32", win32)

    progid_ok = fn_progid("PowerPoint.Application")
    exe_path = fn_exe("POWERPNT.EXE")
    processos = fn_procs()
    em_execucao = "powerpnt.exe" in processos

    if not progid_ok and exe_path is None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Microsoft PowerPoint Desktop não encontrado neste computador.",
            orientacao=(
                "Instale o Microsoft PowerPoint Desktop (Microsoft 365 / Office). "
                "Sem ele não é possível gerar os certificados em PPTX e PDF."
            ),
            detalhes={"progid_ok": False, "exe_path": "", "em_execucao": False},
        )

    if not progid_ok and exe_path is not None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="PowerPoint localizado, mas sem registro de automação (COM) ativo.",
            orientacao=(
                "Abra o PowerPoint manualmente uma vez para concluir a ativação ou "
                "execute o 'Reparo Rápido' do Microsoft Office em Aplicativos do Windows."
            ),
            detalhes={"progid_ok": False, "exe_path": str(exe_path), "em_execucao": em_execucao},
        )

    # Na abertura do Gerador o PowerPoint pode estar inicializando. Nem mesmo
    # GetActiveObject deve disputar a sessão do usuário nesse momento.
    if not testar_com:
        estado = "em execução" if em_execucao else "instalado"
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="OK",
            resumo=f"Microsoft PowerPoint Desktop {estado}. Conexão COM ainda não testada.",
            orientacao="",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "em_execucao": em_execucao},
        )

    if win32_mod is None:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Biblioteca pywin32 indisponível no ambiente Python.",
            orientacao="Reinstale o aplicativo ou o pacote pywin32.",
            detalhes={"progid_ok": progid_ok, "exe_path": str(exe_path or "")},
        )

    com_local = fn_init_com()
    ppt = None
    try:
        try:
            ppt = win32_mod.GetActiveObject("PowerPoint.Application")
        except Exception:
            ppt = win32_mod.DispatchEx("PowerPoint.Application")

        versao = str(getattr(ppt, "Version", "") or "")
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="OK",
            resumo=f"PowerPoint respondendo normalmente{f' (versão {versao})' if versao else ''}.",
            detalhes={"progid_ok": True, "exe_path": str(exe_path or ""), "versao": versao, "em_execucao": True},
        )
    except Exception as exc:
        return StatusItemDiagnostico(
            chave="powerpoint",
            nome="Microsoft PowerPoint",
            nivel="ERRO",
            resumo="Falha ao testar a comunicação com o Microsoft PowerPoint.",
            orientacao=traduzir_erro_powerpoint(exc, contexto="com"),
            detalhes={"progid_ok": progid_ok, "exe_path": str(exe_path or "")},
        )
    finally:
        # DispatchEx pode compartilhar a sessão que o usuário está abrindo.
        # Libera apenas a referência do diagnóstico antes de finalizar o COM.
        ppt = None
        fn_fin_com(com_local)
