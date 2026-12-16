"""
Módulo para envio de e-mails com certificados via Microsoft Outlook.
"""

from datetime import datetime
from pathlib import Path
import re
import time
from typing import Any, Callable, Dict, List, Optional, Tuple
import pandas as pd
import win32com.client as win32

from core.caminhos import (
    LIMITE_CARACTERES_CAMINHO_FINAL,
    caminho_estendido,
    existe_com_fallback,
    garantir_diretorio,
    obter_mensagem_orientacao_caminho_profundo,
)
from core.certificados import (
    formatar_carga_horaria,
    nome_seguro_arquivo,
    periodo_por_extenso,
)
from core.config.models import DEFAULT_ASSUNTO_EMAIL
from core.eventos import cancelado, emitir_log, emitir_progresso


MARCADORES_EMAIL: Tuple[str, ...] = (
    "{nome_participante}",
    "{nome_curso}",
    "{carga_horaria}",
    "{periodo}",
)

MARCADORES_EMAIL_META: Tuple[Tuple[str, str, str], ...] = (
    (
        "{nome_participante}",
        "+ Nome do Participante",
        "Insere {nome_participante} (ex.: Maria da Silva)",
    ),
    (
        "{nome_curso}",
        "+ Nome do Curso",
        "Insere {nome_curso} (ex.: Segurança de Barragens)",
    ),
    (
        "{carga_horaria}",
        "+ Carga Horária",
        "Insere {carga_horaria} (ex.: 20 horas)",
    ),
    (
        "{periodo}",
        "+ Período",
        "Insere {periodo} (ex.: 14 a 18 de setembro de 2026)",
    ),
)

_REGEX_MARCADOR = re.compile(r"\{[^{}\r\n]+\}")


def conectar_outlook(on_log: Optional[Callable[[str, str], None]] = None):
    """Conecta à instância do Microsoft Outlook Clássico aberta ou inicia uma nova, validando sessão MAPI."""
    from core.diagnostico import (
        OL_CONNECTION_DISCONNECTED,
        OL_CONNECTION_OFFLINE,
        ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
        inspecionar_sessao_outlook,
        listar_processos_em_execucao,
        novo_outlook_ativado_registro,
        traduzir_erro_outlook,
    )

    outlook = None
    origem_msg = "Conectado ao Microsoft Outlook Clássico em execução."
    try:
        outlook = win32.GetActiveObject("Outlook.Application")
    except Exception as exc_active:
        processos = listar_processos_em_execucao()
        if "outlook.exe" in processos:
            raise RuntimeError(
                "O Microsoft Outlook Clássico está iniciando ou aguardando confirmação de login (2FA).\n"
                "Conclua a abertura da sua caixa de entrada no Outlook Clássico e tente novamente."
            ) from exc_active
        try:
            outlook = win32.Dispatch("Outlook.Application")
            origem_msg = "Iniciado novo processo do Microsoft Outlook Clássico."
        except Exception as e:
            if novo_outlook_ativado_registro() or ("olk.exe" in processos and "outlook.exe" not in processos):
                raise RuntimeError(
                    "Não foi possível conectar automaticamente ao Outlook Clássico porque o 'Novo Outlook' está ativo.\n"
                    f"{ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO}\n"
                    "Depois, tente enviar novamente."
                ) from e
            raise RuntimeError(traduzir_erro_outlook(e)) from e

    sessao = inspecionar_sessao_outlook(outlook)
    if sessao["contas_inspecionadas"] and sessao["qtd_contas"] == 0:
        raise RuntimeError(
            "Nenhuma conta de e-mail está logada ou configurada no Microsoft Outlook Clássico.\n"
            "Abra o Outlook Clássico, entre com sua conta institucional e aguarde a sincronização antes de enviar."
        )
    if sessao["offline"] or sessao["exchange_connection_mode"] in (OL_CONNECTION_OFFLINE, OL_CONNECTION_DISCONNECTED):
        raise RuntimeError(
            "O Microsoft Outlook Clássico está em modo 'Trabalhar Offline' ou desconectado da rede.\n"
            "No Outlook Clássico, acesse a aba 'Enviar/Receber' e desative 'Trabalhar Offline' antes de enviar os e-mails."
        )

    conta_txt = f" ({sessao['contas'][0]})" if sessao["contas"] else ""
    emitir_log(on_log, "sucesso", f"{origem_msg}{conta_txt}")
    return outlook


def encontrar_marcadores_desconhecidos(*textos: str) -> List[str]:
    """Retorna marcadores entre chaves não reconhecidos, preservando a ordem de aparição."""
    desconhecidos: List[str] = []
    vistos = set()
    validos = set(MARCADORES_EMAIL)
    for texto in textos:
        if not texto:
            continue
        for token in _REGEX_MARCADOR.findall(str(texto)):
            if token not in validos and token not in vistos:
                vistos.add(token)
                desconhecidos.append(token)
    return desconhecidos


def _formatar_carga_horaria_contexto(valor: Any) -> str:
    if valor in (None, ""):
        return ""
    val_str = str(valor).strip()
    if not val_str:
        return ""
    try:
        if float(val_str.replace(",", ".")) <= 0:
            return ""
    except (ValueError, TypeError):
        pass
    return formatar_carga_horaria(valor)


def montar_contexto_email(
    nome: Optional[str] = "",
    nome_curso: str = "",
    carga_horaria: Any = "",
    data_inicio: str = "",
    data_fim: str = "",
    config: Optional[Dict[str, Any]] = None,
) -> Dict[str, str]:
    """Monta o dicionário de substituição dos marcadores dinâmicos de e-mail."""
    cfg = config or {}
    curso_val = str(nome_curso or "").strip() or str(cfg.get("NOME_DO_CURSO", cfg.get("nome_do_curso", "")) or "").strip()
    carga_val = carga_horaria
    if carga_val in (None, ""):
        carga_val = cfg.get("CARGA_HORARIA", cfg.get("carga_horaria", ""))
    dt_ini = str(data_inicio or "").strip() or str(cfg.get("DATA_INICIO", cfg.get("data_inicio", "")) or "").strip()
    dt_fim = str(data_fim or "").strip() or str(cfg.get("DATA_FIM", cfg.get("data_fim", "")) or "").strip()

    periodo_fmt = periodo_por_extenso(dt_ini, dt_fim)[1] if (dt_ini or dt_fim) else ""
    contexto: Dict[str, str] = {
        "{nome_curso}": curso_val,
        "{carga_horaria}": _formatar_carga_horaria_contexto(carga_val),
        "{periodo}": periodo_fmt,
    }
    if nome is not None:
        contexto["{nome_participante}"] = str(nome).strip()
    return contexto


def renderizar_texto_email(
    template: str,
    contexto: Dict[str, str],
    remover_cabecalho_comentado: bool = False,
) -> str:
    """Renderiza os marcadores de contexto em um template de assunto ou corpo de e-mail."""
    texto = str(template or "")
    if remover_cabecalho_comentado:
        linhas = texto.splitlines()
        while linhas and linhas[0].strip().startswith("#"):
            linhas.pop(0)
        texto = "\n".join(linhas)
    if not contexto:
        return texto
    return _REGEX_MARCADOR.sub(lambda m: contexto.get(m.group(0), m.group(0)), texto)


def renderizar_assunto_email(
    assunto_template: str,
    nome: Optional[str] = "",
    nome_curso: str = "",
    carga_horaria: Any = "",
    data_inicio: str = "",
    data_fim: str = "",
    config: Optional[Dict[str, Any]] = None,
) -> str:
    """Preenche os marcadores dinâmicos no assunto do e-mail."""
    contexto = montar_contexto_email(
        nome=nome,
        nome_curso=nome_curso,
        carga_horaria=carga_horaria,
        data_inicio=data_inicio,
        data_fim=data_fim,
        config=config,
    )
    return renderizar_texto_email(assunto_template, contexto, remover_cabecalho_comentado=False)


def criar_corpo_email(
    nome: str,
    template_corpo: str,
    nome_curso: str = "",
    carga_horaria: Any = "",
    data_inicio: str = "",
    data_fim: str = "",
    config: Optional[Dict[str, Any]] = None,
) -> str:
    """Preenche os marcadores dinâmicos no texto do e-mail."""
    contexto = montar_contexto_email(
        nome=nome,
        nome_curso=nome_curso,
        carga_horaria=carga_horaria,
        data_inicio=data_inicio,
        data_fim=data_fim,
        config=config,
    )
    return renderizar_texto_email(template_corpo, contexto, remover_cabecalho_comentado=True)


def criar_mensagem_outlook(
    outlook,
    nome: str,
    email: str,
    caminho_pdf: Path,
    assunto_template: str,
    corpo_template: str,
    nome_curso: str = "",
    carga_horaria: Any = "",
    data_inicio: str = "",
    data_fim: str = "",
    config: Optional[Dict[str, Any]] = None,
):
    """Cria e configura o item de e-mail no Outlook."""
    assunto = renderizar_assunto_email(
        assunto_template=assunto_template,
        nome=nome,
        nome_curso=nome_curso,
        carga_horaria=carga_horaria,
        data_inicio=data_inicio,
        data_fim=data_fim,
        config=config,
    )
    corpo = criar_corpo_email(
        nome=nome,
        template_corpo=corpo_template,
        nome_curso=nome_curso,
        carga_horaria=carga_horaria,
        data_inicio=data_inicio,
        data_fim=data_fim,
        config=config,
    )

    mail = outlook.CreateItem(0)  # 0 = olMailItem
    mail.To = email
    mail.Subject = assunto
    mail.Body = corpo

    caminho_pdf_resolvido = Path(caminho_pdf).resolve()
    if not existe_com_fallback(caminho_pdf_resolvido):
        raise FileNotFoundError(f"Arquivo PDF do certificado não encontrado para anexar: {caminho_pdf_resolvido}")

    caminho_str = str(caminho_pdf_resolvido)
    if len(caminho_str) > LIMITE_CARACTERES_CAMINHO_FINAL:
        raise ValueError(
            obter_mensagem_orientacao_caminho_profundo(
                caminho_str,
                detalhe=f"Não foi possível anexar o certificado de '{nome}' pois o caminho ultrapassa {LIMITE_CARACTERES_CAMINHO_FINAL} caracteres.",
                limite=LIMITE_CARACTERES_CAMINHO_FINAL,
            )
        )

    try:
        mail.Attachments.Add(caminho_str)
    except Exception as e:
        raise RuntimeError(
            f"Erro ao anexar arquivo no Microsoft Outlook ({caminho_pdf_resolvido.name}): {e}\n"
            "Verifique se o arquivo não está bloqueado e se a pasta do curso não está muito profunda."
        )

    return mail


def localizar_certificado_pdf(pasta_pdf: Path, nome: str) -> Path:
    """Retorna o caminho esperado do certificado PDF do participante no padrão 'CERT_NOME.pdf'."""
    nome_limpo = nome_seguro_arquivo(nome)
    return Path(pasta_pdf) / f"CERT_{nome_limpo}.pdf"


def enviar_email_teste(
    caminho_pdf: Path,
    nome: str,
    email_destinatario: str,
    config: Dict[str, Any],
    abrir_no_outlook: bool = True,
    on_log: Optional[Callable[[str, str], None]] = None,
):
    """Gera um único e-mail de teste para validação do usuário."""
    outlook = conectar_outlook(on_log=on_log)
    nome_curso = config.get("NOME_DO_CURSO", "")
    assunto = config.get("ASSUNTO_EMAIL", DEFAULT_ASSUNTO_EMAIL)
    corpo = config.get("CORPO_EMAIL", "")

    if not email_destinatario or not email_destinatario.strip():
        raise ValueError(f"O participante '{nome}' não possui e-mail cadastrado para teste.")

    msg = criar_mensagem_outlook(
        outlook=outlook,
        nome=nome,
        email=email_destinatario,
        caminho_pdf=caminho_pdf,
        assunto_template=assunto,
        corpo_template=corpo,
        nome_curso=nome_curso,
        carga_horaria=config.get("CARGA_HORARIA", ""),
        data_inicio=config.get("DATA_INICIO", ""),
        data_fim=config.get("DATA_FIM", ""),
        config=config,
    )

    if abrir_no_outlook:
        emitir_log(on_log, "info", f"Abrindo rascunho de conferência no Outlook para {nome} ({email_destinatario})...")
        msg.Display()
        emitir_log(on_log, "sucesso", "Mensagem exibida na tela do Outlook para conferência.")
    else:
        msg.Send()
        emitir_log(on_log, "sucesso", f"E-mail de teste enviado para: {email_destinatario}")


def enviar_todos_emails(
    df_aptos: pd.DataFrame,
    pasta_pdf: Path,
    pasta_logs: Path,
    config: Dict[str, Any],
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
    on_item_status: Optional[Callable[[Dict[str, Any]], None]] = None,
    cancel_event: Optional[Any] = None,
    intervalo_segundos: float = 1.0,
) -> pd.DataFrame:
    """
    Dispara os e-mails para todos os participantes aptos que possuem certificado PDF.
    Suporta callbacks de progresso, status por item e cancelamento cooperativo.
    """
    outlook = conectar_outlook(on_log=on_log)
    nome_curso = config.get("NOME_DO_CURSO", "")
    assunto = config.get("ASSUNTO_EMAIL", DEFAULT_ASSUNTO_EMAIL)
    corpo = config.get("CORPO_EMAIL", "")

    total = len(df_aptos)
    resultados = []

    emitir_log(on_log, "info", f"Iniciando envio de e-mails via Outlook ({total} participante(s) apto(s))...")

    for i, (_, linha) in enumerate(df_aptos.iterrows(), start=1):
        if cancelado(cancel_event):
            emitir_log(on_log, "aviso", "Envio de e-mails cancelado pelo usuário.")
            break

        nome = str(linha["Nome"]).strip()
        email = str(linha.get("Email", "")).strip() if pd.notna(linha.get("Email")) else ""
        caminho_pdf = localizar_certificado_pdf(pasta_pdf, nome)

        emitir_progresso(on_progress, i, total, f"Enviando ({i}/{total}): {nome}")
        emitir_log(on_log, "info", f"[{i}/{total}] Destinatário: {nome} ({email or 'sem e-mail'})")

        if not email:
            registro = {
                "Nome": nome,
                "Email": "",
                "PDF": str(caminho_pdf) if existe_com_fallback(caminho_pdf) else "",
                "Status": "SEM_EMAIL",
                "Data": datetime.now(),
                "Erro": "Participante sem e-mail cadastrado",
            }
            resultados.append(registro)
            if on_item_status is not None:
                on_item_status(registro)
            emitir_log(on_log, "erro", f"{nome}: participante sem e-mail cadastrado.")
            continue

        if not existe_com_fallback(caminho_pdf):
            registro = {
                "Nome": nome,
                "Email": email,
                "PDF": "",
                "Status": "SEM_PDF",
                "Data": datetime.now(),
                "Erro": f"PDF não encontrado: {caminho_pdf.name}",
            }
            resultados.append(registro)
            if on_item_status is not None:
                on_item_status(registro)
            emitir_log(on_log, "erro", f"{nome}: certificado PDF não encontrado ({caminho_pdf.name}).")
            continue

        try:
            msg = criar_mensagem_outlook(
                outlook=outlook,
                nome=nome,
                email=email,
                caminho_pdf=caminho_pdf,
                assunto_template=assunto,
                corpo_template=corpo,
                nome_curso=nome_curso,
                carga_horaria=config.get("CARGA_HORARIA", ""),
                data_inicio=config.get("DATA_INICIO", ""),
                data_fim=config.get("DATA_FIM", ""),
                config=config,
            )
            msg.Send()
            registro = {
                "Nome": nome,
                "Email": email,
                "PDF": str(caminho_pdf),
                "Status": "ENVIADO",
                "Data": datetime.now(),
                "Erro": "",
            }
            resultados.append(registro)
            if on_item_status is not None:
                on_item_status(registro)
            emitir_log(on_log, "sucesso", f"E-mail enviado com sucesso para {nome} ({email}).")

            if intervalo_segundos > 0:
                if cancel_event is not None and callable(getattr(cancel_event, "wait", None)):
                    if cancel_event.wait(intervalo_segundos):
                        emitir_log(on_log, "aviso", "Envio de e-mails cancelado pelo usuário.")
                        break
                else:
                    time.sleep(intervalo_segundos)

        except Exception as erro:
            registro = {
                "Nome": nome,
                "Email": email,
                "PDF": str(caminho_pdf),
                "Status": "ERRO",
                "Data": datetime.now(),
                "Erro": str(erro),
            }
            resultados.append(registro)
            if on_item_status is not None:
                on_item_status(registro)
            emitir_log(on_log, "erro", f"Falha no envio para {nome}: {erro}")

    df_envio = pd.DataFrame(resultados)

    garantir_diretorio(pasta_logs)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arq_log = pasta_logs / f"log_envio_{timestamp}.xlsx"
    try:
        df_envio.to_excel(arq_log, index=False)
    except (FileNotFoundError, OSError):
        df_envio.to_excel(caminho_estendido(arq_log), index=False)
    emitir_log(on_log, "info", f"Log de auditoria salvo em: {arq_log.name}")

    return df_envio
