"""
Módulo para geração de certificados individuais em PPT/PDF via Microsoft PowerPoint
e consolidação em um único PDF (junção de certificados).
Extraído e adaptado diretamente de certificados.ipynb.
"""

from contextlib import contextmanager, suppress
from pathlib import Path
from datetime import datetime
import re
import pandas as pd
from typing import Dict, Any, List, Tuple, Optional, Callable, Iterator
from pypdf import PdfWriter
import win32com.client as win32
from core.caminhos import (
    caminho_estendido,
    garantir_diretorio,
    abrir_arquivo,
    existe_com_fallback,
    listar_diretorio_com_fallback,
    ler_excel_com_fallback,
    sanitizar_nome_arquivo,
    LIMITE_CARACTERES_CAMINHO_FINAL,
    obter_mensagem_orientacao_caminho_profundo,
    esvaziar_pasta,
)
from core.diagnostico import listar_processos_em_execucao
from core.eventos import cancelado, emitir_log, emitir_progresso


MESES = {
    1: "janeiro",
    2: "fevereiro",
    3: "março",
    4: "abril",
    5: "maio",
    6: "junho",
    7: "julho",
    8: "agosto",
    9: "setembro",
    10: "outubro",
    11: "novembro",
    12: "dezembro",
}


def converter_data(data_val: Any) -> Optional[datetime]:
    """Converte string DD/MM/AAAA ou Timestamp em objeto datetime."""
    if pd.isna(data_val) or not data_val:
        return None
    if isinstance(data_val, (datetime, pd.Timestamp)):
        return pd.to_datetime(data_val).to_pydatetime()
    texto = str(data_val).strip()
    try:
        return datetime.strptime(texto, "%d/%m/%Y")
    except ValueError:
        try:
            return pd.to_datetime(texto).to_pydatetime()
        except Exception:
            return None


def data_por_extenso(dt: datetime, mes_maiusculo: bool = True) -> str:
    """Formata data no padrão oficial: '14 de setembro de 2026'."""
    mes = MESES.get(dt.month, "")
    if mes_maiusculo and mes:
        mes = mes.capitalize()
    return f"{dt.day} de {mes} de {dt.year}"


def periodo_por_extenso(data_inicio_str: str, data_fim_str: str) -> Tuple[str, str]:
    """
    Retorna ('no dia', '14 de setembro de 2026') para 1 dia
    ou ('no período de', '14 a 18 de setembro de 2026') para múltiplos dias.
    """
    inicio = converter_data(data_inicio_str)
    fim = converter_data(data_fim_str) if data_fim_str else None

    if inicio is None and fim is None:
        return "no período de", ""

    if fim is None or (inicio and fim and inicio.date() == fim.date()):
        dt = inicio if inicio else fim
        return "dia", f"{dt.day} de {MESES[dt.month]} de {dt.year}"

    if inicio and fim and inicio.year == fim.year and inicio.month == fim.month:
        periodo = f"{inicio.day} a {fim.day} de {MESES[inicio.month]} de {inicio.year}"
        return "período", periodo

    if inicio and fim and inicio.year == fim.year:
        periodo = f"{inicio.day} de {MESES[inicio.month]} a {fim.day} de {MESES[fim.month]} de {fim.year}"
        return "período", periodo

    periodo = f"{inicio.day} de {MESES[inicio.month]} de {inicio.year} a {fim.day} de {MESES[fim.month]} de {fim.year}"
    return "período", periodo


def formatar_carga_horaria(valor: Any) -> str:
    """Formata a carga horária no padrão institucional ('20 horas', '1 hora')."""
    if valor is None:
        return ""
    val_str = str(valor).strip()
    if not val_str:
        return ""
    try:
        num = float(val_str.replace(",", "."))
        if num.is_integer():
            inteiro = int(num)
            return "1 hora" if inteiro == 1 else f"{inteiro} horas"
        return f"{num} horas"
    except (ValueError, TypeError):
        if "hora" in val_str.lower():
            return val_str
        return f"{val_str} horas"


def nome_seguro_arquivo(nome: str) -> str:
    """Higieniza o nome para ser usado como nome de arquivo válido no Windows."""
    nome = re.sub(r'[\\/*?:"<>|\x00-\x1f\x7f]', "", str(nome))
    nome = re.sub(r"\s+", "_", nome.strip(" ."))
    return nome.upper()


def carregar_relatorio_presenca(caminho_relatorio: Path) -> pd.DataFrame:
    """Lê a aba 'Certificação' (ou 'Relatório Geral') da planilha de presenças."""
    if not existe_com_fallback(caminho_relatorio):
        raise FileNotFoundError(f"Arquivo de relatório de presença não encontrado: {caminho_relatorio}")

    try:
        try:
            df = ler_excel_com_fallback(caminho_relatorio, sheet_name="Certificação")
        except (ValueError, KeyError):
            try:
                df = ler_excel_com_fallback(caminho_relatorio, sheet_name="Relatório Geral")
            except (ValueError, KeyError):
                # Se não houver a aba nomeada, lê a primeira aba
                df = ler_excel_com_fallback(caminho_relatorio)
    except PermissionError:
        raise PermissionError(
            f"Permissão negada ao abrir '{Path(caminho_relatorio).name}'. "
            f"O arquivo pode estar aberto no Microsoft Excel. Feche o Excel e tente novamente."
        )

    colunas_necessarias = ["Nome", "Apto por CH"]
    faltantes = [c for c in colunas_necessarias if c not in df.columns]
    if faltantes:
        raise ValueError(f"O relatório não possui as colunas necessárias: {', '.join(faltantes)}")

    # Fallback caso a coluna 'Apto por CH' tenha valores não calculados (NaN ou texto de fórmula '=...')
    if df["Apto por CH"].isna().all() or df["Apto por CH"].astype(str).str.startswith("=").any():
        if "% da CH Total" in df.columns and not df["% da CH Total"].isna().all():
            try:
                pct_ch = pd.to_numeric(
                    df["% da CH Total"].astype(str).str.replace("%", "").str.replace(",", "."),
                    errors="coerce",
                )
                pct_ch = pct_ch.apply(lambda x: x / 100.0 if x > 1.0 else x)
                df["Apto por CH"] = (pct_ch >= 0.75).map({True: "APTO", False: "NÃO APTO"})
            except Exception:
                pass
        elif "CH Total" in df.columns:
            from core.presenca import tempo_em_segundos
            df["Apto por CH"] = df["CH Total"].apply(
                lambda t: "APTO" if tempo_em_segundos(t) > 0 else "NÃO APTO"
            )

    return df


def filtrar_aptos(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Separa participantes aptos e não aptos com base na coluna 'Apto por CH'."""
    condicao_apto = df["Apto por CH"].astype(str).str.strip().str.upper().eq("APTO")
    aptos = df[condicao_apto].copy()
    nao_aptos = df[~condicao_apto].copy()
    return aptos, nao_aptos


def criar_substituicoes(linha: pd.Series, config: Dict[str, Any]) -> Dict[str, str]:
    """Cria dicionário de marcadores do PowerPoint para o participante."""
    nome = str(linha["Nome"]).strip()
    dia_ou_periodo, periodo = periodo_por_extenso(
        config.get("DATA_INICIO", ""),
        config.get("DATA_FIM", "")
    )

    data_emissao_dt = converter_data(config.get("DATA_EMISSAO"))
    data_emissao_ext = data_por_extenso(data_emissao_dt, mes_maiusculo=True) if data_emissao_dt else ""

    return {
        "<<NOME>>": nome,
        "<<CURSO>>": str(config.get("NOME_DO_CURSO", "")).strip(),
        "<<DIA_OU_PERIODO>>": dia_ou_periodo,
        "<<PERIODO>>": periodo,
        "<<CARGA_HORARIA>>": str(config.get("CARGA_HORARIA", "")).strip(),
        "<<LOCAL_EMISSAO>>": str(config.get("LOCAL_EMISSAO", "")).strip(),
        "<<DATA_EMISSAO>>": data_emissao_ext,
    }


def substituir_texto_preservando_formatacao(text_range, substituicoes: Dict[str, str]):
    """
    Substitui marcadores caractere a caractere preservando fontes,
    tamanhos e estilos na caixa de texto do PowerPoint.
    """
    for marcador, valor in substituicoes.items():
        valor = str(valor)
        inicio_busca = 1
        while True:
            texto_atual = text_range.Text
            posicao = texto_atual.find(marcador, inicio_busca - 1)
            if posicao == -1:
                break

            inicio = posicao + 1
            tamanho = len(marcador)
            caracteres = text_range.Characters(inicio, tamanho)
            caracteres.Text = valor
            inicio_busca = inicio + len(valor)

            if valor == marcador:
                break


def substituir_textos_slide(slide, substituicoes: Dict[str, str]):
    """Varre caixas de texto, tabelas e formas agrupadas de um slide específico substituindo os marcadores."""
    for shape in slide.Shapes:
        try:
            if shape.HasTextFrame:
                if shape.TextFrame.HasText:
                    substituir_texto_preservando_formatacao(shape.TextFrame.TextRange, substituicoes)

            if shape.HasTable:
                tabela = shape.Table
                for linha in range(1, tabela.Rows.Count + 1):
                    for coluna in range(1, tabela.Columns.Count + 1):
                        celula = tabela.Cell(linha, coluna)
                        substituir_texto_preservando_formatacao(celula.Shape.TextFrame.TextRange, substituicoes)

            # Tratamento para formas agrupadas (msoGroup = 6)
            if getattr(shape, "Type", None) == 6:
                for item in shape.GroupItems:
                    if item.HasTextFrame and item.TextFrame.HasText:
                        substituir_texto_preservando_formatacao(item.TextFrame.TextRange, substituicoes)
        except Exception:
            pass


def substituir_textos_powerpoint(apresentacao, substituicoes: Dict[str, str]):
    """Varre todos os slides da apresentação substituindo os marcadores."""
    for slide in apresentacao.Slides:
        substituir_textos_slide(slide, substituicoes)


def _iniciar_powerpoint_com():
    """Conecta ao PowerPoint, que pode reutilizar uma instância já aberta."""
    try:
        return win32.Dispatch("PowerPoint.Application")
    except Exception as e:
        from core.diagnostico import traduzir_erro_powerpoint
        raise RuntimeError(traduzir_erro_powerpoint(e, contexto="com")) from e


def _powerpoint_ocioso(ppt: Any) -> bool:
    """Só considera a sessão livre quando o COM confirma que está oculta e vazia."""
    try:
        return ppt.Visible == 0 and ppt.Presentations.Count == 0
    except Exception:
        return False


@contextmanager
def _sessao_powerpoint(powerpoint: Optional[Any] = None) -> Iterator[Any]:
    """Preserva sessões fornecidas pelo chamador ou já em uso antes da geração."""
    if powerpoint is not None:
        yield powerpoint
        return

    processos = listar_processos_em_execucao()
    ppt = _iniciar_powerpoint_com()
    if not processos or "powerpnt.exe" in processos or not _powerpoint_ocioso(ppt):
        yield ppt
        return

    alertas = None
    try:
        with suppress(Exception):
            alertas = ppt.DisplayAlerts
            ppt.DisplayAlerts = 1  # ppAlertsNone
        yield ppt
    finally:
        if alertas is not None:
            with suppress(Exception):
                ppt.DisplayAlerts = alertas
        # O usuário pode ter aberto uma apresentação durante a geração.
        if _powerpoint_ocioso(ppt):
            with suppress(Exception):
                ppt.Quit()


@contextmanager
def _abrir_copia_modelo(modelo: Path, powerpoint: Optional[Any]) -> Iterator[Any]:
    """Fecha apenas a cópia de trabalho, inclusive se a exportação falhar."""
    with _sessao_powerpoint(powerpoint) as ppt:
        copia = ppt.Presentations.Open(
            str(modelo.resolve()), ReadOnly=True, Untitled=True, WithWindow=False,
        )
        try:
            yield copia
        finally:
            with suppress(Exception):
                copia.Close()


def gerar_pdf_pessoa(
    linha: pd.Series,
    modelo_powerpoint: Path,
    pasta_ppt: Optional[Path],
    pasta_pdf: Path,
    config: Dict[str, Any],
    pasta_staging: Optional[Path] = None,
    modelo_staging: Optional[Path] = None,
    powerpoint: Optional[Any] = None,
    salvar_ppt: bool = False,
) -> Path:
    """
    Abre o modelo no PowerPoint via COM, substitui tags e exporta para PDF.
    Gera diretamente nas pastas finais (sem arquivos temporários em %TEMP%),
    evitando bloqueios comportamentais de antivírus/EDR como Trend Micro Vision One.
    Reutiliza a instância ativa do PowerPoint quando fornecida, garantindo estabilidade total.
    Por padrão não salva PPT individual (salvar_ppt=False), poupando I/O em disco.
    """
    nome = str(linha["Nome"]).strip()
    nome_arq = nome_seguro_arquivo(nome)

    extensao_origem = modelo_powerpoint.suffix.lower()
    caminho_pdf_final = pasta_pdf / f"CERT_{nome_arq}.pdf"
    garantir_diretorio(pasta_pdf)
    str_pdf_final = str(caminho_pdf_final.resolve())

    caminho_ppt_final = None
    str_ppt_final = ""
    formato_ppt = 25 if extensao_origem == ".pptm" else 24
    if salvar_ppt and pasta_ppt:
        caminho_ppt_final = pasta_ppt / f"CERT_{nome_arq}{extensao_origem}"
        garantir_diretorio(pasta_ppt)
        str_ppt_final = str(caminho_ppt_final.resolve())

    # Se o caminho for excessivamente longo para o PowerPoint COM, orienta o usuário
    caminho_checar = str_ppt_final if (salvar_ppt and len(str_ppt_final) > LIMITE_CARACTERES_CAMINHO_FINAL) else str_pdf_final
    if len(caminho_checar) > LIMITE_CARACTERES_CAMINHO_FINAL:
        msg_erro = obter_mensagem_orientacao_caminho_profundo(
            caminho_checar,
            detalhe=f"O caminho do certificado para '{nome}' ultrapassa {LIMITE_CARACTERES_CAMINHO_FINAL} caracteres.",
            limite=LIMITE_CARACTERES_CAMINHO_FINAL,
        )
        raise ValueError(msg_erro)

    with _abrir_copia_modelo(modelo_powerpoint, powerpoint) as apresentacao:
        substituicoes = criar_substituicoes(linha, config)
        substituir_textos_powerpoint(apresentacao, substituicoes)

        # Salva PPT individual apenas se explicitamente solicitado
        if salvar_ppt and caminho_ppt_final:
            apresentacao.SaveAs(str_ppt_final, formato_ppt)

        # Uma exportação interrompida pode deixar um anexo incompleto na pasta.
        novo_pdf = not existe_com_fallback(caminho_pdf_final)
        try:
            apresentacao.SaveAs(str_pdf_final, 32)
        except Exception:
            if novo_pdf:
                with suppress(OSError):
                    caminho_pdf_final.unlink(missing_ok=True)
            raise

    if not existe_com_fallback(caminho_pdf_final):
        raise FileNotFoundError(f"Falha ao gerar arquivo PDF para {nome}.")
    return caminho_pdf_final


def gerar_powerpoint_consolidado(
    df_aptos: pd.DataFrame,
    modelo_powerpoint: Path,
    caminho_ppt_junto: Path,
    config: Dict[str, Any],
    powerpoint: Optional[Any] = None,
) -> Path:
    """
    Cria uma apresentação única no Microsoft PowerPoint contendo todos os certificados
    dos participantes aptos em sequência direta.
    Suporta modelos com 1 ou múltiplos slides (ex: frente e verso), duplicando
    os slides de forma 100% nativa sem uso da área de transferência (clipboard).
    """
    if df_aptos.empty:
        raise ValueError("Nenhum participante apto para gerar a apresentação consolidada.")

    caminho_ppt_junto = Path(caminho_ppt_junto)
    garantir_diretorio(caminho_ppt_junto.parent)

    extensao_origem = modelo_powerpoint.suffix.lower()
    formato_ppt = 25 if extensao_origem == ".pptm" else 24

    str_ppt_junto = str(caminho_ppt_junto.resolve())
    if len(str_ppt_junto) > LIMITE_CARACTERES_CAMINHO_FINAL:
        msg_erro = obter_mensagem_orientacao_caminho_profundo(
            str_ppt_junto,
            detalhe=f"O caminho do PowerPoint consolidado ultrapassa {LIMITE_CARACTERES_CAMINHO_FINAL} caracteres.",
            limite=LIMITE_CARACTERES_CAMINHO_FINAL,
        )
        raise ValueError(msg_erro)

    with _abrir_copia_modelo(modelo_powerpoint, powerpoint) as apresentacao:
        num_slides_modelo = apresentacao.Slides.Count

        for _, linha in df_aptos.iterrows():
            substituicoes = criar_substituicoes(linha, config)
            for k in range(1, num_slides_modelo + 1):
                orig_slide = apresentacao.Slides(k)
                dup = orig_slide.Duplicate()
                novo_slide = dup.Item(1)
                novo_slide.MoveTo(apresentacao.Slides.Count)
                substituir_textos_slide(novo_slide, substituicoes)

        # Remove os slides originais de modelo
        for _ in range(num_slides_modelo):
            apresentacao.Slides(1).Delete()

        apresentacao.SaveAs(str_ppt_junto, formato_ppt)

    if not existe_com_fallback(caminho_ppt_junto):
        raise FileNotFoundError(f"Falha ao gerar PowerPoint consolidado: {caminho_ppt_junto}")
    return caminho_ppt_junto


def gerar_todos_certificados(
    df_aptos: pd.DataFrame,
    modelo_powerpoint: Path,
    pasta_ppt: Optional[Path],
    pasta_pdf: Path,
    pasta_logs: Path,
    config: Dict[str, Any],
    caminho_ppt_junto: Optional[Path] = None,
    salvar_ppt_individual: bool = False,
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
    cancel_event: Optional[Any] = None,
) -> pd.DataFrame:
    """
    Gera certificados para todos os participantes aptos diretamente para as pastas de destino.
    Gera PDFs individuais e, opcionalmente, um arquivo PowerPoint único com todos os certificados.
    Suporta callbacks estruturados e cancelamento cooperativo.
    """
    if salvar_ppt_individual and pasta_ppt:
        garantir_diretorio(pasta_ppt)
    garantir_diretorio(pasta_pdf)
    garantir_diretorio(pasta_logs)

    # Limpeza preventiva: remove certificados anteriores para garantir que
    # participantes removidos do relatório não permaneçam nas pastas de saída
    removidos_pdf = esvaziar_pasta(pasta_pdf, (".pdf",))
    removidos_ppt = 0
    if pasta_ppt and existe_com_fallback(pasta_ppt):
        removidos_ppt = esvaziar_pasta(pasta_ppt, (".pptx", ".pptm"))
    if removidos_pdf > 0 or removidos_ppt > 0:
        emitir_log(
            on_log,
            "info",
            f"Limpeza prévia: {removidos_pdf} PDF(s) e {removidos_ppt} PPT(s) anteriores removidos.",
        )

    total = len(df_aptos)
    total_etapas = total + (1 if (caminho_ppt_junto and total > 0) else 0)
    resultados = []

    # Validação antecipada de caminhos para evitar falhas no PowerPoint
    caminhos_excessivos = []
    ext_origem = modelo_powerpoint.suffix.lower()
    for _, linha in df_aptos.iterrows():
        nome = str(linha["Nome"]).strip()
        nome_arq = nome_seguro_arquivo(nome)
        c_pdf = pasta_pdf / f"CERT_{nome_arq}.pdf"
        str_pdf = str(c_pdf.resolve())
        if len(str_pdf) > LIMITE_CARACTERES_CAMINHO_FINAL:
            caminhos_excessivos.append(str_pdf)
        if salvar_ppt_individual and pasta_ppt:
            c_ppt = pasta_ppt / f"CERT_{nome_arq}{ext_origem}"
            str_ppt = str(c_ppt.resolve())
            if len(str_ppt) > LIMITE_CARACTERES_CAMINHO_FINAL:
                caminhos_excessivos.append(str_ppt)

    if caminho_ppt_junto:
        str_ppt_junto = str(Path(caminho_ppt_junto).resolve())
        if len(str_ppt_junto) > LIMITE_CARACTERES_CAMINHO_FINAL:
            caminhos_excessivos.append(str_ppt_junto)

    if caminhos_excessivos:
        msg_orientacao = obter_mensagem_orientacao_caminho_profundo(
            caminhos_excessivos[0],
            detalhe=f"{len(caminhos_excessivos)} certificado(s) ultrapassam o limite seguro de {LIMITE_CARACTERES_CAMINHO_FINAL} caracteres.",
            limite=LIMITE_CARACTERES_CAMINHO_FINAL,
        )
        raise ValueError(msg_orientacao)

    emitir_log(on_log, "info", f"Iniciando geração de certificados ({total} participante(s) apto(s))...")

    foi_cancelado = False
    with _sessao_powerpoint() as powerpoint:
        for i, (_, linha) in enumerate(df_aptos.iterrows(), start=1):
            if cancelado(cancel_event):
                foi_cancelado = True
                emitir_log(on_log, "aviso", "Geração de certificados cancelada pelo usuário.")
                break

            nome = str(linha["Nome"]).strip()
            email = str(linha.get("Email", "")).strip() if pd.notna(linha.get("Email")) else ""
            emitir_progresso(on_progress, i, total_etapas, f"Gerando certificado ({i}/{total}): {nome}")
            emitir_log(on_log, "info", f"[{i}/{total}] Gerando certificado para: {nome}")

            try:
                caminho_pdf = gerar_pdf_pessoa(
                    linha=linha,
                    modelo_powerpoint=modelo_powerpoint,
                    pasta_ppt=pasta_ppt,
                    pasta_pdf=pasta_pdf,
                    config=config,
                    powerpoint=powerpoint,
                    salvar_ppt=salvar_ppt_individual,
                )
                resultados.append({
                    "Nome": nome,
                    "Email": email,
                    "PDF": str(caminho_pdf),
                    "Status": "OK",
                    "Erro": "",
                })
                emitir_log(on_log, "sucesso", f"Gerado: {caminho_pdf.name}")
            except Exception as e:
                emitir_log(on_log, "erro", f"Falha para {nome}: {e}")
                resultados.append({
                    "Nome": nome,
                    "Email": email,
                    "PDF": "",
                    "Status": "ERRO",
                    "Erro": str(e),
                })

        # Geração do PowerPoint único consolidado com todos os participantes
        sem_falhas = all(r["Status"] == "OK" for r in resultados)
        if sem_falhas and not foi_cancelado and not cancelado(cancel_event) and caminho_ppt_junto and len(df_aptos) > 0:
            emitir_progresso(on_progress, total_etapas, total_etapas, "Consolidando PowerPoint único...")
            emitir_log(on_log, "info", "Consolidando todos os certificados em um único arquivo PowerPoint...")
            try:
                gerar_powerpoint_consolidado(
                    df_aptos=df_aptos,
                    modelo_powerpoint=modelo_powerpoint,
                    caminho_ppt_junto=caminho_ppt_junto,
                    config=config,
                    powerpoint=powerpoint,
                )
                emitir_log(on_log, "sucesso", f"PPT consolidado gerado: {Path(caminho_ppt_junto).name}")
            except Exception as e:
                emitir_log(on_log, "erro", f"Falha ao gerar PPT consolidado: {e}")
                raise
        elif cancelado(cancel_event) and not foi_cancelado:
            foi_cancelado = True
            emitir_log(on_log, "aviso", "Geração interrompida antes da consolidação do PowerPoint.")

    df_resultados = pd.DataFrame(resultados)

    # Salva log de geração com fallback para caminho estendido
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arq_log = pasta_logs / f"log_certificados_{timestamp}.xlsx"
    try:
        df_resultados.to_excel(arq_log, index=False)
    except (FileNotFoundError, OSError):
        df_resultados.to_excel(caminho_estendido(arq_log), index=False)
    emitir_log(on_log, "info", f"Log de auditoria salvo em: {arq_log.name}")

    return df_resultados


def juntar_certificados_pdf(
    pasta_pdf: Path,
    caminho_saida_junto: Path,
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
    cancel_event: Optional[Any] = None,
) -> Path:
    """
    Junta todos os certificados PDF encontrados em pasta_pdf em um único arquivo PDF.
    """
    caminho_saida_junto = Path(caminho_saida_junto)
    nome_seguro = sanitizar_nome_arquivo(caminho_saida_junto.stem) + caminho_saida_junto.suffix
    caminho_saida_junto = caminho_saida_junto.parent / nome_seguro
    garantir_diretorio(caminho_saida_junto.parent)

    arquivos_pdf = sorted([
        f for f in listar_diretorio_com_fallback(pasta_pdf)
        if f.is_file() and f.suffix.lower() == ".pdf" and not f.name.startswith("~$")
    ])

    if not arquivos_pdf:
        raise FileNotFoundError(f"Nenhum arquivo PDF encontrado na pasta '{pasta_pdf}'.")

    total = len(arquivos_pdf)
    emitir_log(on_log, "info", f"Iniciando junção de {total} certificado(s) em PDF único...")

    writer = PdfWriter()
    for idx, arq in enumerate(arquivos_pdf, start=1):
        if cancelado(cancel_event):
            emitir_log(on_log, "aviso", "Junção de PDFs cancelada pelo usuário.")
            raise InterruptedError("Junção de PDFs cancelada pelo usuário.")
        emitir_progresso(on_progress, idx, total, f"Unificando PDF ({idx}/{total}): {arq.name}")
        emitir_log(on_log, "info", f"Incluindo: {arq.name}")
        with abrir_arquivo(arq, "rb") as f_in:
            writer.append(f_in)

    with abrir_arquivo(caminho_saida_junto, "wb") as f_out:
        writer.write(f_out)

    emitir_log(on_log, "sucesso", f"PDF consolidado gerado com sucesso: {caminho_saida_junto.name}")
    return caminho_saida_junto
