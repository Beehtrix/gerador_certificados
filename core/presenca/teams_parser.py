"""Leitura das Seções 1 (Resumo) e 3 (Atividades) dos relatórios do Microsoft Teams e recorte de horário."""

import csv
import io
import re
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd

from core.caminhos import abrir_arquivo
from core.config import format_time_str, parse_time
from core.presenca.tempo_texto import (
    normalizar_email,
    normalizar_texto,
    segundos_em_formato_hh_mm_ss,
    segundos_em_tempo,
    tempo_em_segundos,
)


def extrair_datetime_resumo(texto: Any) -> Optional[datetime]:
    """
    Extrai objeto datetime a partir de strings como '9/14/26,8:01:54 AM', '14/09/2026' ou '2026-09-14'.
    """
    if pd.isna(texto) or not texto:
        return None
    texto_str = str(texto).strip().strip('"\'')
    if not texto_str:
        return None

    texto_str = re.sub(r"\ba\s*\.\s*m\s*\.?", "AM", texto_str, flags=re.IGNORECASE)
    texto_str = re.sub(r"\bp\s*\.\s*m\s*\.?", "PM", texto_str, flags=re.IGNORECASE)

    formatos = [
        "%m/%d/%y,%I:%M:%S %p",
        "%m/%d/%y, %I:%M:%S %p",
        "%m/%d/%Y,%I:%M:%S %p",
        "%m/%d/%Y, %I:%M:%S %p",
        "%d/%m/%Y,%H:%M:%S",
        "%d/%m/%Y, %H:%M:%S",
        "%d/%m/%y,%H:%M:%S",
        "%d/%m/%y, %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
        "%m/%d/%y",
        "%m/%d/%Y",
        "%d/%m/%Y",
        "%d/%m/%y",
        "%Y-%m-%d",
    ]
    for fmt in formatos:
        try:
            return datetime.strptime(texto_str, fmt)
        except ValueError:
            pass

    m = re.match(
        r"^(\d{1,2})/(\d{1,2})/(\d{2,4})(?:[,\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*(AM|PM)?)?",
        texto_str,
        re.IGNORECASE,
    )
    if m:
        p1, p2, p3 = int(m.group(1)), int(m.group(2)), int(m.group(3))
        ano = p3 if p3 > 99 else 2000 + p3
        h = int(m.group(4)) if m.group(4) else 0
        mi = int(m.group(5)) if m.group(5) else 0
        s = int(m.group(6)) if m.group(6) else 0
        ampm = m.group(7)
        if ampm:
            if ampm.upper() == "PM" and h < 12:
                h += 12
            elif ampm.upper() == "AM" and h == 12:
                h = 0

        if p1 > 12:
            dia, mes = p1, p2
        elif p2 > 12:
            mes, dia = p1, p2
        else:
            if ampm:
                mes, dia = p1, p2
            else:
                dia, mes = p1, p2
        try:
            return datetime(ano, mes, dia, h, mi, s)
        except ValueError:
            pass

    return None


def extrair_data_resumo(texto: Any) -> str:
    """
    Extrai e padroniza a data a partir de strings como '9/14/26,8:01:54 AM' para 'DD/MM/AAAA'.
    """
    dt = extrair_datetime_resumo(texto)
    if dt:
        return dt.strftime("%d/%m/%Y")
    if pd.isna(texto) or not texto:
        return ""
    texto_str = str(texto).strip().strip('"\'')
    return texto_str.split(",")[0].strip() if texto_str else ""


def _normalizar_horario(valor: Any) -> Optional[time]:
    """Converte datetime, time ou string ('HH:MM', 'HH:MM:SS', 'AM/PM') em datetime.time."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.time()
    if isinstance(valor, time):
        return valor
    texto = str(valor).strip()
    if not texto or texto.lower() == "nan":
        return None
    return parse_time(texto)


def parse_datetime_atividade(texto: Any) -> Optional[datetime]:
    """
    Converte data/hora da seção '3. Atividades em Reunião' no formato
    MM/DD/AA, HH:MM:SS AM/PM (ex.: '8/02/26, 8:01:06 AM' -> 02/08/2026 08:01:06),
    tratando mês/dia/hora sem zero à esquerda e 12h AM/PM (12:xx AM = 00:xx, 12:xx PM = 12:xx).
    """
    if texto is None or pd.isna(texto):
        return None
    if isinstance(texto, datetime):
        return texto
    if isinstance(texto, pd.Timestamp):
        return texto.to_pydatetime()

    texto_str = str(texto).strip().strip('"\'')
    if not texto_str or texto_str.lower() == "nan":
        return None

    texto_norm = re.sub(r"\ba\s*\.\s*m\s*\.?", "AM", texto_str, flags=re.IGNORECASE)
    texto_norm = re.sub(r"\bp\s*\.\s*m\s*\.?", "PM", texto_norm, flags=re.IGNORECASE)

    m = re.match(
        r"^(\d{1,2})/(\d{1,2})/(\d{2,4})[,\s]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\s*(AM|PM))?$",
        texto_norm,
        re.IGNORECASE,
    )
    if m:
        p1, p2, p3 = int(m.group(1)), int(m.group(2)), int(m.group(3))
        ano = p3 if p3 > 99 else 2000 + p3
        h = int(m.group(4))
        mi = int(m.group(5))
        s = int(m.group(6)) if m.group(6) is not None else 0
        ampm = m.group(7)

        if ampm:
            if not (1 <= h <= 12):
                return None
            ampm_u = ampm.upper()
            if ampm_u == "AM" and h == 12:
                h = 0
            elif ampm_u == "PM" and h < 12:
                h += 12
        elif not (0 <= h <= 23):
            return None

        if not (0 <= mi <= 59) or not (0 <= s <= 59):
            return None

        # Prioriza MM/DD/AA (fallback DD/MM/AA somente se p1 > 12)
        if 1 <= p1 <= 12:
            mes, dia = p1, p2
        elif p1 > 12 and 1 <= p2 <= 12:
            dia, mes = p1, p2
        else:
            return None

        try:
            return datetime(ano, mes, dia, h, mi, s)
        except ValueError:
            return None

    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(texto_norm, fmt)
        except ValueError:
            pass

    return None


def _eh_marcador_secao3(linha: str) -> bool:
    """Verifica se a linha representa o cabeçalho da seção '3. Atividades em Reunião'."""
    limpa = linha.strip().strip('"\'')
    if not limpa:
        return False
    primeira_celula = re.split(r"[\t,;]", limpa, maxsplit=1)[0].strip().strip('"\'')
    norm = normalizar_texto(primeira_celula)
    return (
        norm.startswith("3. ATIVIDADES")
        or norm.startswith("3 ATIVIDADES")
        or "ATIVIDADES EM REUNI" in norm
        or norm.startswith("3. IN-MEETING")
        or "IN-MEETING ACTIVITIES" in norm
    )


def _identificar_colunas_atividades(colunas: Any) -> Dict[str, Any]:
    """Identifica as colunas da seção '3. Atividades em Reunião' tolerando variações de acento/caixa."""
    mapa: Dict[str, Any] = {
        "nome": None,
        "entrada": None,
        "saida": None,
        "duracao": None,
        "email": None,
        "funcao": None,
    }
    norm_list = [(col, normalizar_texto(str(col))) for col in colunas]

    # 1. Prioriza correspondências exatas
    for col, c_norm in norm_list:
        if mapa["nome"] is None and c_norm in ("NOME", "NAME"):
            mapa["nome"] = col
        elif mapa["entrada"] is None and c_norm in ("HORARIO DE ENTRADA", "HORA DE ENTRADA", "JOIN TIME"):
            mapa["entrada"] = col
        elif mapa["saida"] is None and c_norm in ("HORARIO DE SAIDA", "HORA DE SAIDA", "LEAVE TIME"):
            mapa["saida"] = col
        elif mapa["duracao"] is None and c_norm in ("DURACAO", "DURACAO NA REUNIAO", "DURACAO DA REUNIAO", "DURATION"):
            mapa["duracao"] = col
        elif mapa["email"] is None and c_norm in ("EMAIL", "E-MAIL", "CORREIO", "EMAIL ADDRESS", "E-MAIL ADDRESS"):
            mapa["email"] = col
        elif mapa["funcao"] is None and c_norm in ("FUNCAO", "PAPEL", "ROLE"):
            mapa["funcao"] = col

    # 2. Fallbacks parciais
    for col, c_norm in norm_list:
        if mapa["nome"] is None and (c_norm.startswith("NOME ") or "NOME" in c_norm):
            mapa["nome"] = col
        elif mapa["entrada"] is None and ("ENTRADA" in c_norm or "JOIN" in c_norm):
            mapa["entrada"] = col
        elif mapa["saida"] is None and ("SAIDA" in c_norm or "LEAVE" in c_norm):
            mapa["saida"] = col
        elif mapa["duracao"] is None and ("DURA" in c_norm or "DURATION" in c_norm):
            mapa["duracao"] = col
        elif mapa["email"] is None and (("EMAIL" in c_norm and "ID" not in c_norm) or "CORREIO" in c_norm):
            mapa["email"] = col
        elif mapa["funcao"] is None and ("FUNCAO" in c_norm or "ROLE" in c_norm):
            mapa["funcao"] = col

    return mapa


def ler_atividades_reuniao(caminho: Path) -> Optional[pd.DataFrame]:
    """
    Lê a seção '3. Atividades em Reunião' da lista de presença do Teams.
    Retorna DataFrame com colunas padronizadas ['Nome', 'Horário de entrada',
    'Horário de Saída', 'Duração', 'Email', 'Função'] ou None se a seção/tabela
    não existir no arquivo.
    """
    encodings = ["utf-16", "utf-8-sig", "utf-8", "latin1"]

    for enc in encodings:
        try:
            err_mode = "replace" if enc == "latin1" else "strict"
            with abrir_arquivo(caminho, mode="r", encoding=enc, errors=err_mode) as f:
                linhas_arquivo = f.readlines()
        except Exception:
            continue

        idx_secao3 = None
        for idx, linha in enumerate(linhas_arquivo):
            if _eh_marcador_secao3(linha):
                idx_secao3 = idx
                break

        if idx_secao3 is None:
            continue

        proximo = idx_secao3 + 1
        while proximo < len(linhas_arquivo) and not linhas_arquivo[proximo].strip():
            proximo += 1

        if proximo >= len(linhas_arquivo):
            return None

        linhas_secao: List[str] = []
        for linha in linhas_arquivo[proximo:]:
            limpa = linha.strip().strip('"\'')
            primeira_cel = re.split(r"[\t,;]", limpa, maxsplit=1)[0].strip().strip('"\'') if limpa else ""
            if re.match(r"^[4-9]\.\s+\S", primeira_cel):
                break
            linhas_secao.append(linha)

        conteudo_secao = "".join(linhas_secao)
        if not conteudo_secao.strip():
            return None

        for sep in ["\t", ",", ";"]:
            try:
                candidato = pd.read_csv(io.StringIO(conteudo_secao), sep=sep, dtype=str)
            except Exception:
                continue

            mapa = _identificar_colunas_atividades(candidato.columns)
            if mapa["nome"] is not None and mapa["entrada"] is not None and mapa["saida"] is not None:
                df_padrao = pd.DataFrame({
                    "Nome": candidato[mapa["nome"]],
                    "Horário de entrada": candidato[mapa["entrada"]],
                    "Horário de Saída": candidato[mapa["saida"]],
                    "Duração": candidato[mapa["duracao"]] if mapa["duracao"] is not None else "",
                    "Email": candidato[mapa["email"]] if mapa["email"] is not None else "",
                    "Função": candidato[mapa["funcao"]] if mapa["funcao"] is not None else "",
                })
                mascara_valida = (
                    df_padrao["Nome"].fillna("").astype(str).str.strip().ne("")
                    | df_padrao["Email"].fillna("").astype(str).str.strip().ne("")
                )
                return df_padrao[mascara_valida].copy().reset_index(drop=True)

        # Encontrou o marcador da Seção 3, mas não há tabela de atividades válida
        return None

    return None


def resolver_data_encontro_consistente(
    resumo: Dict[str, Any],
    df_atividades: Optional[pd.DataFrame],
) -> Optional[date]:
    """
    Retorna a data da Seção 1 (Resumo) quando ela coincide com alguma data presente
    na Seção 3 (Atividades em Reunião). Caso contrário, retorna None para usar a data
    de cada linha da Seção 3.
    """
    dt_res = resumo.get("datetime") if resumo else None
    if df_atividades is None or df_atividades.empty or "Horário de entrada" not in df_atividades.columns:
        return dt_res.date() if isinstance(dt_res, datetime) else None

    datas_s3: Set[date] = set()
    for val in df_atividades["Horário de entrada"]:
        dt = parse_datetime_atividade(val)
        if dt is not None:
            datas_s3.add(dt.date())

    if isinstance(dt_res, datetime) and datas_s3 and dt_res.date() in datas_s3:
        return dt_res.date()

    return None


def calcular_duracao_recortada_segundos(
    dt_entrada: Optional[datetime],
    dt_saida: Optional[datetime],
    horario_inicio: Optional[Any] = None,
    horario_fim: Optional[Any] = None,
    data_referencia: Optional[date] = None,
) -> int:
    """
    Calcula a duração válida (em segundos) da interseção entre [dt_entrada, dt_saida]
    e a janela [horario_inicio, horario_fim].
    Se nenhum horário limite estiver configurado, retorna a duração total da linha.
    """
    if dt_entrada is None or dt_saida is None or dt_saida <= dt_entrada:
        return 0

    tm_inicio = _normalizar_horario(horario_inicio)
    tm_fim = _normalizar_horario(horario_fim)

    if tm_inicio is None and tm_fim is None:
        return int((dt_saida - dt_entrada).total_seconds())

    def _intersecao_para_data(ref_date: date) -> int:
        janela_inicio = datetime.combine(ref_date, tm_inicio) if tm_inicio is not None else None
        janela_fim = datetime.combine(ref_date, tm_fim) if tm_fim is not None else None
        if janela_inicio is not None and janela_fim is not None and janela_fim <= janela_inicio:
            return 0
        inicio_efetivo = max(dt_entrada, janela_inicio) if janela_inicio is not None else dt_entrada
        fim_efetivo = min(dt_saida, janela_fim) if janela_fim is not None else dt_saida
        if fim_efetivo <= inicio_efetivo:
            return 0
        return int((fim_efetivo - inicio_efetivo).total_seconds())

    if data_referencia is not None:
        return _intersecao_para_data(data_referencia)

    dias_span = (dt_saida.date() - dt_entrada.date()).days
    if dias_span == 0 or dias_span > 31:
        return _intersecao_para_data(dt_entrada.date())

    total = 0
    for desloc in range(dias_span + 1):
        total += _intersecao_para_data(dt_entrada.date() + timedelta(days=desloc))
    return total


def processar_atividades_reuniao(
    df_atividades: pd.DataFrame,
    horario_inicio: Optional[Any] = None,
    horario_fim: Optional[Any] = None,
    data_referencia: Optional[date] = None,
) -> pd.DataFrame:
    """
    Processa a tabela da seção '3. Atividades em Reunião', aplicando o recorte pela janela
    [horario_inicio, horario_fim] e somando o tempo válido de linhas repetidas da mesma
    pessoa (agrupando por Email normalizado; se vazio, por Nome normalizado).
    Retorna DataFrame no padrão ['Nome', 'Email', 'Duração da Reunião'].
    """
    colunas_saida = ["Nome", "Email", "Duração da Reunião"]
    if df_atividades is None or df_atividades.empty:
        return pd.DataFrame(columns=colunas_saida)

    mapa = _identificar_colunas_atividades(df_atividades.columns)
    col_nome = mapa["nome"]
    col_entrada = mapa["entrada"]
    col_saida = mapa["saida"]
    col_duracao = mapa["duracao"]
    col_email = mapa["email"]

    tm_inicio = _normalizar_horario(horario_inicio)
    tm_fim = _normalizar_horario(horario_fim)

    agrupados: Dict[Tuple[str, str], Dict[str, Any]] = {}

    for _, row in df_atividades.iterrows():
        nome_norm = normalizar_texto(row.get(col_nome, "")) if col_nome is not None else ""
        email_norm = normalizar_email(row.get(col_email, "")) if col_email is not None else ""

        if not nome_norm and not email_norm:
            continue

        dt_entrada = parse_datetime_atividade(row.get(col_entrada)) if col_entrada is not None else None
        dt_saida = parse_datetime_atividade(row.get(col_saida)) if col_saida is not None else None

        if dt_entrada is not None and dt_saida is not None:
            segundos = calcular_duracao_recortada_segundos(
                dt_entrada=dt_entrada,
                dt_saida=dt_saida,
                horario_inicio=tm_inicio,
                horario_fim=tm_fim,
                data_referencia=data_referencia,
            )
        elif tm_inicio is None and tm_fim is None and col_duracao is not None:
            segundos = tempo_em_segundos(row.get(col_duracao))
        else:
            segundos = 0

        chave = ("EMAIL", email_norm) if email_norm else ("NOME", nome_norm)
        if chave not in agrupados:
            agrupados[chave] = {
                "Nome": nome_norm or email_norm.upper(),
                "Email": email_norm,
                "segundos": 0,
            }
        elif not agrupados[chave]["Nome"] and nome_norm:
            agrupados[chave]["Nome"] = nome_norm

        agrupados[chave]["segundos"] += segundos

    if not agrupados:
        return pd.DataFrame(columns=colunas_saida)

    registros = [
        {
            "Nome": dados["Nome"],
            "Email": dados["Email"],
            "Duração da Reunião": segundos_em_formato_hh_mm_ss(dados["segundos"]),
        }
        for dados in agrupados.values()
    ]
    return pd.DataFrame(registros, columns=colunas_saida)


def ler_resumo_reuniao(caminho: Path) -> Dict[str, Any]:
    """
    Lê a seção '1. Resumo' da lista de presença do Microsoft Teams.
    Extrai:
    - 'data': data formatada como DD/MM/AAAA
    - 'datetime': objeto datetime de início da reunião (se disponível)
    - 'datetime_fim': objeto datetime de término da reunião (se disponível)
    - 'hora_inicio_raw': texto bruto do campo 'Hora de início'
    - 'hora_termino_raw': texto bruto do campo 'Hora de término'
    - 'horario_inicio': horário formatado HH:MM (24h) de início
    - 'horario_fim': horário formatado HH:MM (24h) de término
    - 'duracao_str': duração da reunião (ex: '4h 2m 32s')
    - 'duracao_segundos': duração da reunião em segundos
    - 'tempo_medio_str': tempo médio de participação (ex: '3h 15m 10s')
    - 'tempo_medio_segundos': tempo médio de participação em segundos
    """
    resumo = {
        "data": "",
        "datetime": None,
        "datetime_fim": None,
        "hora_inicio_raw": "",
        "hora_termino_raw": "",
        "horario_inicio": "",
        "horario_fim": "",
        "duracao_str": "",
        "duracao_segundos": 0,
        "tempo_medio_str": "",
        "tempo_medio_segundos": 0,
        "tempo_medio_participacao_str": "",
        "tempo_medio_participacao_segundos": 0,
    }
    encodings = ["utf-16", "utf-8-sig", "utf-8", "latin1"]
    linhas_resumo = []

    for enc in encodings:
        try:
            with abrir_arquivo(caminho, mode="r", encoding=enc, errors="replace") as f:
                linhas = f.readlines()
                for linha in linhas:
                    limpa = linha.strip().strip('"\'').lower()
                    if limpa.startswith("2. participantes") or "2. participantes" in limpa:
                        break
                    linhas_resumo.append(linha)
                if linhas_resumo:
                    break
        except Exception:
            continue

    for linha in linhas_resumo:
        linha_str = linha.strip()
        if not linha_str:
            continue

        partes = None
        for sep in ["\t", ";", ","]:
            try:
                reader = csv.reader(io.StringIO(linha_str), delimiter=sep)
                row = next(reader)
                if len(row) >= 2 and row[0].strip():
                    partes = [row[0].strip(), row[1].strip()]
                    break
            except Exception:
                continue

        if not partes:
            for sep in ["\t", ";"]:
                if sep in linha_str:
                    bits = linha_str.split(sep, 1)
                    partes = [bits[0].strip().strip('"\''), bits[1].strip().strip('"\'')]
                    break

        if not partes or len(partes) < 2:
            continue

        chave_norm = normalizar_texto(partes[0])
        valor = partes[1].strip().strip('"\'')

        if "HORA DE INICIO" in chave_norm or "START TIME" in chave_norm:
            if not resumo["hora_inicio_raw"]:
                resumo["hora_inicio_raw"] = valor
            dt = extrair_datetime_resumo(valor)
            if dt:
                if resumo["datetime"] is None:
                    resumo["datetime"] = dt
                if not resumo["data"]:
                    resumo["data"] = dt.strftime("%d/%m/%Y")
                if not resumo["horario_inicio"]:
                    resumo["horario_inicio"] = format_time_str(dt.time())
            elif not resumo["data"]:
                resumo["data"] = extrair_data_resumo(valor)
        elif "HORA DE TERMINO" in chave_norm or "HORA DO TERMINO" in chave_norm or "HORA DE FIM" in chave_norm or "HORA DO FIM" in chave_norm:
            if not resumo["hora_termino_raw"]:
                resumo["hora_termino_raw"] = valor
            dt_fim = extrair_datetime_resumo(valor)
            if dt_fim:
                if resumo["datetime_fim"] is None:
                    resumo["datetime_fim"] = dt_fim
                if not resumo["horario_fim"]:
                    resumo["horario_fim"] = format_time_str(dt_fim.time())
        elif "TEMPO MEDIO DE PARTICIPACAO" in chave_norm or "TEMPO MEDIO" in chave_norm or "AVERAGE ATTENDANCE TIME" in chave_norm or "AVERAGE PARTICIPATION TIME" in chave_norm:
            if not resumo["tempo_medio_str"]:
                segs = tempo_em_segundos(valor)
                resumo["tempo_medio_segundos"] = segs
                val_str = valor if valor else (segundos_em_tempo(segs) if segs > 0 else "")
                resumo["tempo_medio_str"] = val_str
                resumo["tempo_medio_participacao_segundos"] = segs
                resumo["tempo_medio_participacao_str"] = val_str
        elif "DURACAO DA REUNIAO" in chave_norm or "DURACAO" in chave_norm or "MEETING DURATION" in chave_norm:
            if not resumo["duracao_str"]:
                segs = tempo_em_segundos(valor)
                resumo["duracao_segundos"] = segs
                resumo["duracao_str"] = valor if valor else (segundos_em_tempo(segs) if segs > 0 else "")

    return resumo


def _extrair_intervalo_reuniao(
    resumo: Optional[Dict[str, Any]],
    df_atividades: Optional[pd.DataFrame] = None,
    duracao_bruta_seg: int = 0,
) -> Tuple[Optional[datetime], Optional[datetime]]:
    """Determina o intervalo [dt_inicio, dt_fim] da reunião via Seção 1 (Resumo) com fallback para Seção 3."""
    res = resumo or {}
    dt_ini = res.get("datetime") if isinstance(res.get("datetime"), datetime) else None
    dt_fim = res.get("datetime_fim") if isinstance(res.get("datetime_fim"), datetime) else None

    if dt_ini is not None and dt_fim is None and duracao_bruta_seg > 0:
        dt_fim = dt_ini + timedelta(seconds=duracao_bruta_seg)
    elif dt_fim is not None and dt_ini is None and duracao_bruta_seg > 0:
        dt_ini = dt_fim - timedelta(seconds=duracao_bruta_seg)

    if (dt_ini is None or dt_fim is None) and df_atividades is not None and not df_atividades.empty:
        mapa = _identificar_colunas_atividades(df_atividades.columns)
        col_ent, col_sai = mapa["entrada"], mapa["saida"]
        if dt_ini is None and col_ent is not None:
            entradas = [
                dt for dt in (parse_datetime_atividade(v) for v in df_atividades[col_ent])
                if dt is not None
            ]
            if entradas:
                dt_ini = min(entradas)
        if dt_fim is None and col_sai is not None:
            saidas = [
                dt for dt in (parse_datetime_atividade(v) for v in df_atividades[col_sai])
                if dt is not None
            ]
            if saidas:
                dt_fim = max(saidas)

        if dt_ini is not None and dt_fim is None and duracao_bruta_seg > 0:
            dt_fim = dt_ini + timedelta(seconds=duracao_bruta_seg)
        elif dt_fim is not None and dt_ini is None and duracao_bruta_seg > 0:
            dt_ini = dt_fim - timedelta(seconds=duracao_bruta_seg)

    return dt_ini, dt_fim


def calcular_duracao_realizada_encontro_segundos(
    resumo: Optional[Dict[str, Any]],
    df_atividades: Optional[pd.DataFrame] = None,
    df_resultado: Optional[pd.DataFrame] = None,
    horario_inicio: Optional[Any] = None,
    horario_fim: Optional[Any] = None,
    duracao_prevista_seg: int = 0,
) -> int:
    """
    Calcula a duração realizada efetiva (em segundos) de um encontro/palestra.
    - Com recorte configurado (bilateral ou unilateral), calcula a interseção entre
      o intervalo da reunião (Seção 1 ou limites da Seção 3) e a janela [horario_inicio, horario_fim].
      Sem timestamps disponíveis e com recorte bilateral, limita pela largura da janela.
    - Sem recorte configurado, usa a duração bruta limitada por `duracao_prevista_seg` (se > 0).
    """
    res = resumo or {}
    dur_bruta = int(res.get("duracao_segundos", 0) or 0)
    if dur_bruta == 0:
        dur_str_raw = res.get("duracao_str", "")
        if dur_str_raw:
            dur_bruta = tempo_em_segundos(dur_str_raw)
    if (
        dur_bruta == 0
        and isinstance(res.get("datetime"), datetime)
        and isinstance(res.get("datetime_fim"), datetime)
        and res["datetime_fim"] > res["datetime"]
    ):
        dur_bruta = int((res["datetime_fim"] - res["datetime"]).total_seconds())
    if dur_bruta == 0 and df_resultado is not None and not df_resultado.empty and "Duração da Reunião" in df_resultado.columns:
        dur_bruta = max([tempo_em_segundos(t) for t in df_resultado["Duração da Reunião"]], default=0)

    tm_ini = _normalizar_horario(horario_inicio)
    tm_fim = _normalizar_horario(horario_fim)

    if tm_ini is None and tm_fim is None:
        if duracao_prevista_seg and duracao_prevista_seg > 0:
            return max(0, min(dur_bruta, int(duracao_prevista_seg)))
        return max(0, dur_bruta)

    dt_ini, dt_fim = _extrair_intervalo_reuniao(res, df_atividades=df_atividades, duracao_bruta_seg=dur_bruta)
    if dt_ini is not None and dt_fim is not None and dt_fim > dt_ini:
        data_ref = resolver_data_encontro_consistente(res, df_atividades)
        dur_rec = calcular_duracao_recortada_segundos(
            dt_entrada=dt_ini,
            dt_saida=dt_fim,
            horario_inicio=tm_ini,
            horario_fim=tm_fim,
            data_referencia=data_ref,
        )
        if dur_bruta > 0:
            dur_rec = min(dur_rec, dur_bruta)
        return max(0, dur_rec)

    if tm_ini is not None and tm_fim is not None:
        if tm_fim <= tm_ini:
            return 0
        dt_base = date(2000, 1, 1)
        janela_seg = int((datetime.combine(dt_base, tm_fim) - datetime.combine(dt_base, tm_ini)).total_seconds())
        if dur_bruta > 0:
            return max(0, min(dur_bruta, janela_seg))
        return max(0, janela_seg)

    if duracao_prevista_seg and duracao_prevista_seg > 0:
        return max(0, min(dur_bruta, int(duracao_prevista_seg)))
    return max(0, dur_bruta)


def _distribuir_teto_encontros_sem_recorte(
    duracoes: List[int],
    sem_recorte_indices: List[int],
    teto_total_seg: int,
) -> List[int]:
    """
    Limita as durações dos encontros sem recorte para que a soma total não ultrapasse
    `teto_total_seg`, aplicando teto uniforme (water-filling) aos encontros sem recorte.
    """
    resultado = list(duracoes)
    if teto_total_seg <= 0 or not sem_recorte_indices:
        return resultado

    soma_com_recorte = sum(
        duracoes[i] for i in range(len(duracoes)) if i not in sem_recorte_indices
    )
    orcamento = max(0, int(teto_total_seg) - soma_com_recorte)
    soma_sem_recorte = sum(duracoes[i] for i in sem_recorte_indices)
    if soma_sem_recorte <= orcamento:
        return resultado

    if orcamento == 0:
        for i in sem_recorte_indices:
            resultado[i] = 0
        return resultado

    ordenados = sorted(duracoes[i] for i in sem_recorte_indices)
    n = len(ordenados)
    acumulado = 0
    teto_c = orcamento // n
    restante_exact = 0
    for k, val in enumerate(ordenados):
        restantes = n - k
        if acumulado + val * restantes >= orcamento:
            sobra = orcamento - acumulado
            teto_c = sobra // restantes
            restante_exact = sobra % restantes
            break
        acumulado += val

    aplicados = 0
    for i in sem_recorte_indices:
        if duracoes[i] > teto_c:
            extra = 1 if aplicados < restante_exact else 0
            resultado[i] = teto_c + extra
            aplicados += 1

    return resultado


def calcular_duracoes_realizadas_encontros(
    lista_resumos: List[Dict[str, Any]],
    lista_resultados_encontros: Optional[List[pd.DataFrame]] = None,
    config: Optional[Dict[str, Any]] = None,
    carga_horaria_horas: Optional[float] = None,
) -> List[int]:
    """
    Calcula a duração realizada efetiva (em segundos) para cada encontro da lista,
    respeitando recortes configurados e limitando encontros sem recorte à carga horária prevista.
    """
    if not lista_resumos:
        return []

    cfg = config or {}
    h_ini_cfg = cfg.get("TM_INICIO") if cfg.get("TM_INICIO") is not None else cfg.get("HORARIO_INICIO")
    h_fim_cfg = cfg.get("TM_FIM") if cfg.get("TM_FIM") is not None else cfg.get("HORARIO_FIM")
    if isinstance(h_ini_cfg, str) and not h_ini_cfg.strip():
        h_ini_cfg = None
    if isinstance(h_fim_cfg, str) and not h_fim_cfg.strip():
        h_fim_cfg = None

    encontros_cfg = cfg.get("ENCONTROS") or []

    duracoes: List[int] = []
    sem_recorte_indices: List[int] = []
    for idx, resumo in enumerate(lista_resumos):
        df_res = (
            lista_resultados_encontros[idx]
            if lista_resultados_encontros is not None and idx < len(lista_resultados_encontros)
            else None
        )
        if resumo.get("duracao_realizada_segundos") is not None:
            dur_ef = max(0, int(resumo["duracao_realizada_segundos"]))
            duracoes.append(dur_ef)
            if not resumo.get("recorte_duracao_ativo", resumo.get("recorte_aplicado")):
                sem_recorte_indices.append(idx)
            continue

        h_ini = resumo.get("horario_inicio_recorte")
        h_fim = resumo.get("horario_fim_recorte")
        if h_ini is None and h_fim is None and idx < len(encontros_cfg):
            enc_cfg = encontros_cfg[idx] or {}
            h_ini = str(enc_cfg.get("horario_inicio", "")).strip() or None
            h_fim = str(enc_cfg.get("horario_fim", "")).strip() or None
        if h_ini is None and h_fim is None:
            h_ini, h_fim = h_ini_cfg, h_fim_cfg

        dur = calcular_duracao_realizada_encontro_segundos(
            resumo=resumo,
            df_resultado=df_res,
            horario_inicio=h_ini,
            horario_fim=h_fim,
        )
        duracoes.append(dur)
        if _normalizar_horario(h_ini) is None and _normalizar_horario(h_fim) is None:
            sem_recorte_indices.append(idx)

    if any(r.get("duracao_realizada_segundos") is None for r in lista_resumos):
        ch_raw = carga_horaria_horas if carga_horaria_horas is not None else cfg.get("CARGA_HORARIA")
        try:
            ch_num = float(str(ch_raw).replace(",", ".")) if ch_raw is not None and str(ch_raw).strip() else 0.0
        except (ValueError, TypeError):
            ch_num = 0.0
        if ch_num > 0 and sem_recorte_indices:
            duracoes = _distribuir_teto_encontros_sem_recorte(
                duracoes,
                sem_recorte_indices,
                int(round(ch_num * 3600.0)),
            )

    return duracoes
