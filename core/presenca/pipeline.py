"""Orquestração do pipeline de geração do relatório Excel e leitura da matriz para a interface."""

import re
from datetime import time, timedelta
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

import pandas as pd

from core.caminhos import (
    caminho_estendido,
    existe_com_fallback,
    garantir_diretorio,
    ler_excel_com_fallback,
    sanitizar_nome_arquivo,
)
from core.eventos import emitir_log as _emitir_log, emitir_progresso as _emitir_progresso
from core.presenca.abas_indicadores import (
    criar_aba_custos,
    criar_aba_custos_palestra,
    criar_aba_indicadores,
    criar_aba_indicadores_palestra,
    criar_aba_informacoes_curso,
    criar_aba_informacoes_palestra,
)
from core.presenca.abas_participacao import (
    ID_PARTICIPANTE,
    criar_aba_interacoes_encontro,
    criar_aba_interacoes_participante,
    criar_aba_participantes_palestra,
    criar_aba_presencas,
    criar_aba_uorg_palestra,
    organizar_colunas,
)
from core.presenca.excel_styles import exportar_excel, exportar_excel_palestra
from core.presenca.regras import (
    adicionar_aptidao,
    adicionar_carga_horaria,
    adicionar_encontros_presenca,
    adicionar_total_presencas,
    aplicar_justificativas,
    preparar_convocados,
    processar_encontro,
)
from core.presenca.teams_parser import (
    _distribuir_teto_encontros_sem_recorte,
    calcular_duracao_realizada_encontro_segundos,
    ler_atividades_reuniao,
    ler_resumo_reuniao,
    parse_datetime_atividade,
    processar_atividades_reuniao,
    resolver_data_encontro_consistente,
)
from core.presenca.teams_presenca_io import (
    ler_convocados,
    ler_presenca,
    obter_chave_ordenacao_arquivo,
    ordenar_arquivos_presenca,
    processar_interacoes_participantes,
)
from core.presenca.tempo_texto import (
    filtrar_emails_ignorados,
    normalizar_email,
    segundos_em_formato_digital,
    segundos_em_formato_hh_mm_ss,
    segundos_em_tempo,
    tempo_em_segundos,
)


def _resolver_janela_encontro(
    arquivo: Path,
    config: Optional[Dict[str, Any]],
    fallback_ini: Any,
    fallback_fim: Any,
) -> Tuple[Any, Any]:
    """Resolve (horario_inicio, horario_fim) específicos de um encontro ou usa o padrão global."""
    if config and config.get("ENCONTROS"):
        for enc in config["ENCONTROS"]:
            if str(enc.get("arquivo", "")).strip() == arquivo.name:
                ini = str(enc.get("horario_inicio", "")).strip() or None
                fim = str(enc.get("horario_fim", "")).strip() or None
                if ini is not None or fim is not None:
                    return ini, fim
                if fallback_ini is None and fallback_fim is None:
                    return None, None
                return fallback_ini, fallback_fim
    return fallback_ini, fallback_fim


def _formatar_duracao_celula_matriz(val_dur: Any) -> str:
    """Converte o valor bruto da célula de duração da aba 'Presenças' para 'HH:MM:SS'."""
    if pd.isna(val_dur):
        return "00:00:00"
    if isinstance(val_dur, (int, float)):
        return segundos_em_formato_hh_mm_ss(int(round(float(val_dur) * 86400)))
    if isinstance(val_dur, time):
        return val_dur.strftime("%H:%M:%S")
    if isinstance(val_dur, timedelta):
        return segundos_em_formato_hh_mm_ss(int(round(val_dur.total_seconds())))
    return str(val_dur or "00:00:00")


def _ler_aba_presencas_matriz(wb) -> Tuple[List[str], Dict[int, List[Dict[str, str]]]]:
    """Extrai os títulos de encontros e presenças por participante da aba 'Presenças'."""
    titulos_encontros: List[str] = []
    mapa_presencas: Dict[int, List[Dict[str, str]]] = {}
    if "Presenças" not in wb.sheetnames:
        return titulos_encontros, mapa_presencas

    rows = list(wb["Presenças"].iter_rows(values_only=True))
    if not rows:
        return titulos_encontros, mapa_presencas

    cab = rows[0]
    if ID_PARTICIPANTE not in cab:
        raise ValueError("A aba Presenças não possui IDs de participante. Gere o relatório novamente.")
    coluna_id = cab.index(ID_PARTICIPANTE)
    coluna_nome = cab.index("Nome") if "Nome" in cab else (1 if coluna_id == 0 else 0)
    inicio_enc = max(coluna_id, coluna_nome) + 1
    num_enc = (len(cab) - inicio_enc) // 2
    titulos_encontros = [
        str(cab[inicio_enc + 2 * (idx - 1)] or f"Encontro {idx}").strip()
        for idx in range(1, num_enc + 1)
    ]

    for row in rows[1:]:
        nome = str(row[coluna_nome] or "").strip()
        if not nome:
            continue
        itens = []
        for idx in range(1, num_enc + 1):
            idx_dur = inicio_enc + 2 * (idx - 1)
            idx_comp = idx_dur + 1
            val_dur = row[idx_dur] if idx_dur < len(row) else ""
            val_comp = row[idx_comp] if idx_comp < len(row) else "Ausente"
            itens.append({
                "numero": idx,
                "titulo": titulos_encontros[idx - 1],
                "duracao": _formatar_duracao_celula_matriz(val_dur),
                "status": str(val_comp or "Ausente").strip(),
            })
        chave = row[coluna_id]
        if chave is None or chave in mapa_presencas:
            raise ValueError("ID ausente ou duplicado em Presenças. Gere o relatório novamente.")
        mapa_presencas[chave] = itens

    return titulos_encontros, mapa_presencas


def carregar_matriz_presencas(caminho_relatorio: Path) -> Dict[str, Any]:
    """
    Lê as abas 'Certificação' e 'Presenças' de um relatório Excel gerado
    para exibição interativa de faltas e justificativas na interface.
    """
    from openpyxl import load_workbook
    from core.certificados import carregar_relatorio_presenca

    if not existe_com_fallback(caminho_relatorio):
        raise FileNotFoundError(f"Relatório de presenças não encontrado: {caminho_relatorio}")

    df_cert = carregar_relatorio_presenca(caminho_relatorio)
    try:
        wb = load_workbook(caminho_relatorio, data_only=True, read_only=True)
    except (FileNotFoundError, OSError):
        wb = load_workbook(caminho_estendido(caminho_relatorio), data_only=True, read_only=True)

    try:
        titulos_encontros, mapa_presencas = _ler_aba_presencas_matriz(wb)
    finally:
        wb.close()

    if mapa_presencas and (
        ID_PARTICIPANTE not in df_cert
        or not df_cert[ID_PARTICIPANTE].is_unique
        or set(df_cert[ID_PARTICIPANTE]) != set(mapa_presencas)
    ):
        raise ValueError("Os IDs de Certificação e Presenças não coincidem. Gere o relatório novamente.")
    linhas: List[Dict[str, Any]] = []
    for _, row in df_cert.iterrows():
        nome = str(row.get("Nome", "")).strip()
        email = str(row.get("Email", "")).strip() if pd.notna(row.get("Email")) else ""
        uorg = str(row.get("UORG", "")).strip() if pd.notna(row.get("UORG")) else ""
        pct_raw = row.get("% da CH Total", 0.0)
        try:
            pct_val = float(pct_raw) if pd.notna(pct_raw) else 0.0
        except (ValueError, TypeError):
            pct_val = 0.0

        linhas.append({
            "nome": nome,
            "email": email,
            "uorg": uorg,
            "presencas": int(row.get("Presenças", 0) or 0) if pd.notna(row.get("Presenças")) else 0,
            "ch_total": _formatar_duracao_celula_matriz(row.get("CH Total", "0:00:00")),
            "pct_ch": pct_val,
            "apto_ch": str(row.get("Apto por CH", "")).strip(),
            "apto_presenca": str(row.get("Apto por Presença", "")).strip(),
            "apto_ambos": str(row.get("Apto em Ambos", "")).strip(),
            "encontros": mapa_presencas.get(row.get(ID_PARTICIPANTE), []),
        })

    return {
        "titulos_encontros": titulos_encontros,
        "participantes": linhas,
    }


def _resolver_config_fallback(
    caminho_saida_excel: Path,
    caminho_convocados: Path,
    carga_horaria_horas: float,
    tempo_comparecimento_minutos: int,
    percentual_minimo_carga: float,
    percentual_minimo_encontros: float,
) -> Dict[str, Any]:
    """Localiza `curso.json` próximo às pastas do curso ou constrói configuração padrão."""
    candidatos_var = []
    if len(caminho_saida_excel.parents) > 2:
        candidatos_var.append(caminho_saida_excel.parents[2] / "curso.json")
    if len(caminho_convocados.parents) > 1:
        candidatos_var.append(caminho_convocados.parents[1] / "curso.json")
    candidatos_var.append(caminho_convocados.parent / "curso.json")
    candidatos_var.append(Path.cwd() / "curso.json")

    for cand in candidatos_var:
        if not (cand and existe_com_fallback(cand)):
            continue
        try:
            from core.config import obter_configuracao
            return obter_configuracao(cand.parent)
        except Exception:
            try:
                from core.config import carregar_curso_json, validar_curso_config
                return validar_curso_config(carregar_curso_json(cand))
            except Exception:
                pass

    nome_curso_estimado = (
        caminho_saida_excel.stem.replace("Relatório de Presença - ", "").replace("Relatorio", "").strip()
    )
    return {
        "NOME_DO_CURSO": nome_curso_estimado or "Curso",
        "CARGA_HORARIA": carga_horaria_horas,
        "CUSTO_TOTAL_EM_REAIS": 0.0,
        "DATA_INICIO": "",
        "DATA_FIM": "",
        "LOCAL_EMISSAO": "Brasília — DF",
        "DATA_EMISSAO": "",
        "PERCENTUAL_MINIMO_CARGA": percentual_minimo_carga,
        "PERCENTUAL_MINIMO_ENCONTROS": percentual_minimo_encontros,
        "TEMPO_MINIMO_PRESENCA_MINUTOS": tempo_comparecimento_minutos,
        "HORARIO_INICIO": "",
        "HORARIO_FIM": "",
        "TM_INICIO": None,
        "TM_FIM": None,
        "IGNORAR_EMAILS": [],
        "ENCONTROS": [],
        "JUSTIFICATIVAS": [],
    }


def _extrair_filtros_config(
    config: Optional[Dict[str, Any]],
    on_log: Optional[Callable[[str, str], None]],
) -> Tuple[Set[str], Any, Any]:
    """Extrai e-mails ignorados e janela global de horários de início/término da configuração."""
    emails_ignorados: Set[str] = set()
    horario_inicio_cfg = None
    horario_fim_cfg = None
    if not config:
        return emails_ignorados, horario_inicio_cfg, horario_fim_cfg

    raw_ign = config.get("IGNORAR_EMAILS") or []
    if isinstance(raw_ign, str):
        raw_ign = [p.strip() for p in re.split(r"[,;\n]", raw_ign) if p.strip()]
    emails_ignorados = {normalizar_email(e) for e in raw_ign if normalizar_email(e)}
    if emails_ignorados:
        _emitir_log(on_log, "info", f"E-mails configurados para ignorar: {len(emails_ignorados)}")

    horario_inicio_cfg = config.get("TM_INICIO") if config.get("TM_INICIO") is not None else config.get("HORARIO_INICIO")
    horario_fim_cfg = config.get("TM_FIM") if config.get("TM_FIM") is not None else config.get("HORARIO_FIM")
    if isinstance(horario_inicio_cfg, str) and not horario_inicio_cfg.strip():
        horario_inicio_cfg = None
    if isinstance(horario_fim_cfg, str) and not horario_fim_cfg.strip():
        horario_fim_cfg = None
    return emails_ignorados, horario_inicio_cfg, horario_fim_cfg


def _processar_encontros_lote(
    arquivos_presenca: List[Path],
    servidores: pd.DataFrame,
    config: Dict[str, Any],
    tempo_comparecimento_minutos: int,
    emails_ignorados: Set[str],
    horario_inicio_cfg: Any,
    horario_fim_cfg: Any,
    total_etapas: int,
    on_log: Optional[Callable[[str, str], None]],
    on_progress: Optional[Callable[[int, int, str], None]],
) -> Tuple[List[pd.DataFrame], List[pd.DataFrame], List[Dict[str, Any]], List[pd.DataFrame]]:
    """Processa presença, resumo e interações para cada arquivo de encontro."""
    resultados: List[pd.DataFrame] = []
    encontros_presenca: List[pd.DataFrame] = []
    lista_resumos: List[Dict[str, Any]] = []
    lista_interacoes: List[pd.DataFrame] = []

    _emitir_log(on_log, "info", f"Processando {len(arquivos_presenca)} lista(s) de presença...")
    for num_encontro, arq in enumerate(arquivos_presenca, start=1):
        _emitir_progresso(on_progress, num_encontro, total_etapas, f"Processando Encontro {num_encontro}: {arq.name}")
        _emitir_log(on_log, "info", f"[Encontro {num_encontro}] Processando: {arq.name}")

        h_ini_enc, h_fim_enc = _resolver_janela_encontro(arq, config, horario_inicio_cfg, horario_fim_cfg)
        recorte_enc_ativo = h_ini_enc is not None or h_fim_enc is not None

        resultado, encontro, _ = processar_encontro(
            arquivo=arq,
            servidores=servidores,
            numero_encontro=num_encontro,
            tempo_comparecimento_minutos=tempo_comparecimento_minutos,
            emails_ignorados=emails_ignorados,
            horario_inicio=h_ini_enc,
            horario_fim=h_fim_enc,
        )
        resumo = ler_resumo_reuniao(arq)
        dados_atividades = ler_atividades_reuniao(arq)
        resumo["usou_secao3"] = dados_atividades is not None
        resumo["recorte_aplicado"] = bool(recorte_enc_ativo and dados_atividades is not None)
        resumo["recorte_duracao_ativo"] = recorte_enc_ativo
        resumo["horario_inicio_recorte"] = h_ini_enc
        resumo["horario_fim_recorte"] = h_fim_enc
        resumo["duracao_recortada_segundos"] = calcular_duracao_realizada_encontro_segundos(
            resumo=resumo,
            df_atividades=dados_atividades,
            df_resultado=resultado,
            horario_inicio=h_ini_enc,
            horario_fim=h_fim_enc,
        )
        if not resumo.get("data") and dados_atividades is not None and not dados_atividades.empty:
            datas_s3 = [
                dt.date() for dt in (parse_datetime_atividade(v) for v in dados_atividades["Horário de entrada"])
                if dt is not None
            ]
            if datas_s3:
                resumo["data"] = min(datas_s3).strftime("%d/%m/%Y")

        try:
            dados_brutos = ler_presenca(arq)
            if emails_ignorados:
                dados_brutos = filtrar_emails_ignorados(dados_brutos, emails_ignorados)
            interacoes = processar_interacoes_participantes(dados_brutos)
        except ValueError:
            interacoes = pd.DataFrame(columns=[
                "Nome", "Email", "camera_qtd", "camera_ligou",
                "microfone_qtd", "microfone_ligou", "maos_qtd", "reacoes_qtd"
            ])

        resultados.append(resultado)
        encontros_presenca.append(encontro)
        lista_resumos.append(resumo)
        lista_interacoes.append(interacoes)

    return resultados, encontros_presenca, lista_resumos, lista_interacoes


def _recalcular_tempo_medio_recortado(lista_resumos: List[Dict[str, Any]], relatorio: pd.DataFrame) -> None:
    """Atualiza o Tempo Médio nos resumos cujos encontros tiveram recorte de horário ativo."""
    for idx_enc, resumo in enumerate(lista_resumos, start=1):
        if not resumo.get("recorte_aplicado"):
            continue
        col_enc = f"Encontro {idx_enc}"
        if col_enc not in relatorio.columns:
            continue
        tempos_validos = [tempo_em_segundos(v) for v in relatorio[col_enc] if tempo_em_segundos(v) > 0]
        tm_recortado = int(round(sum(tempos_validos) / len(tempos_validos))) if tempos_validos else 0
        resumo["tempo_medio_recortado_calculado"] = True
        resumo["tempo_medio_recortado_segundos"] = tm_recortado
        resumo["tempo_medio_segundos"] = tm_recortado
        resumo["tempo_medio_str"] = segundos_em_tempo(tm_recortado)
        resumo["tempo_medio_participacao_segundos"] = tm_recortado
        resumo["tempo_medio_participacao_str"] = segundos_em_tempo(tm_recortado)


def _coletar_datas_encontros(
    arquivos_presenca: List[Path],
    lista_resumos: List[Dict[str, Any]],
    config: Optional[Dict[str, Any]],
) -> List[str]:
    """Resolve a data de exibição (DD/MM/AAAA) para cada encontro processado."""
    datas_encontros: List[str] = []
    for arq, resumo in zip(arquivos_presenca, lista_resumos):
        dt_res = resumo.get("data")
        if not dt_res:
            try:
                dt, _ = obter_chave_ordenacao_arquivo(arq)
                if dt and dt.year not in (1970, 9999):
                    dt_res = dt.strftime("%d/%m/%Y")
            except Exception:
                pass
        if not dt_res and config and config.get("DATA_INICIO"):
            dt_res = str(config["DATA_INICIO"])
        datas_encontros.append(dt_res or "")
    return datas_encontros


def gerar_relatorio(
    caminho_servidores: Path,
    caminho_convocados: Path,
    arquivos_presenca: List[Path],
    caminho_saida_excel: Path,
    carga_horaria_horas: float,
    tempo_comparecimento_minutos: int,
    percentual_minimo_carga: float = 0.75,
    percentual_minimo_encontros: float = 0.75,
    config: Optional[Dict[str, Any]] = None,
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
) -> pd.DataFrame:
    """Executa o pipeline completo de geração de relatório de presenças."""
    caminho_saida_excel = Path(caminho_saida_excel)
    caminho_convocados = Path(caminho_convocados)
    caminho_servidores = Path(caminho_servidores)

    if config is None:
        config = _resolver_config_fallback(
            caminho_saida_excel=caminho_saida_excel,
            caminho_convocados=caminho_convocados,
            carga_horaria_horas=carga_horaria_horas,
            tempo_comparecimento_minutos=tempo_comparecimento_minutos,
            percentual_minimo_carga=percentual_minimo_carga,
            percentual_minimo_encontros=percentual_minimo_encontros,
        )

    emails_ignorados, horario_inicio_cfg, horario_fim_cfg = _extrair_filtros_config(config, on_log)

    _emitir_log(on_log, "info", "Carregando lista global de servidores...")
    servidores = ler_excel_com_fallback(caminho_servidores)

    arquivos_presenca = ordenar_arquivos_presenca(arquivos_presenca)
    quantidade_encontros = len(arquivos_presenca)
    if quantidade_encontros == 0:
        raise ValueError("Nenhum arquivo de presença foi fornecido.")

    total_etapas = quantidade_encontros + 4
    resultados, encontros_presenca, lista_resumos, lista_interacoes = _processar_encontros_lote(
        arquivos_presenca=arquivos_presenca,
        servidores=servidores,
        config=config,
        tempo_comparecimento_minutos=tempo_comparecimento_minutos,
        emails_ignorados=emails_ignorados,
        horario_inicio_cfg=horario_inicio_cfg,
        horario_fim_cfg=horario_fim_cfg,
        total_etapas=total_etapas,
        on_log=on_log,
        on_progress=on_progress,
    )

    todos_resultados = pd.concat(resultados, ignore_index=True)

    _emitir_progresso(on_progress, quantidade_encontros + 1, total_etapas, "Cruzando dados com a lista de convocados...")
    _emitir_log(on_log, "info", "Cruzando dados com a lista de convocados...")
    convocados = preparar_convocados(caminho_convocados, servidores, emails_ignorados=emails_ignorados)

    relatorio = adicionar_total_presencas(convocados, todos_resultados)
    relatorio = adicionar_encontros_presenca(relatorio, encontros_presenca)

    justificativas = config.get("JUSTIFICATIVAS", []) if config else []
    if justificativas:
        _emitir_log(on_log, "info", f"Aplicando {len(justificativas)} justificativa(s) registrada(s)...")
        relatorio = aplicar_justificativas(relatorio, arquivos_presenca, justificativas=justificativas)

    _recalcular_tempo_medio_recortado(lista_resumos, relatorio)

    _emitir_progresso(on_progress, quantidade_encontros + 2, total_etapas, "Calculando carga horária e critérios de aptidão...")
    _emitir_log(on_log, "info", "Calculando carga horária e critérios de aptidão...")
    relatorio, carga_segundos = adicionar_carga_horaria(
        relatorio=relatorio,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
    )
    relatorio = adicionar_aptidao(
        relatorio=relatorio,
        carga_segundos=carga_segundos,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
        percentual_minimo_carga=percentual_minimo_carga,
        percentual_minimo_encontros=percentual_minimo_encontros,
    )

    _emitir_progresso(on_progress, quantidade_encontros + 3, total_etapas, "Organizando abas e fórmulas da planilha...")
    _emitir_log(on_log, "info", "Organizando abas e fórmulas da planilha...")
    if "Nome" in relatorio.columns:
        relatorio = relatorio.sort_values(
            by="Nome",
            ascending=True,
            kind="stable",
            key=lambda col: col.astype(str).str.strip().str.lower(),
        ).reset_index(drop=True)
    elif "Presenças" in relatorio.columns:
        relatorio = relatorio.sort_values(by="Presenças", ascending=False).reset_index(drop=True)

    duracoes_iniciais = [int(r.get("duracao_recortada_segundos", 0) or 0) for r in lista_resumos]
    sem_recorte_indices = [i for i, r in enumerate(lista_resumos) if not r.get("recorte_duracao_ativo")]
    teto_total_seg = int(round(max(0.0, float(carga_horaria_horas or 0.0)) * 3600.0))
    duracoes_efetivas = _distribuir_teto_encontros_sem_recorte(duracoes_iniciais, sem_recorte_indices, teto_total_seg)
    for resumo, dur_ef in zip(lista_resumos, duracoes_efetivas):
        resumo["duracao_realizada_segundos"] = dur_ef

    # A chave acompanha o registro mesmo se cada aba for ordenada de forma diferente.
    relatorio[ID_PARTICIPANTE] = range(1, len(relatorio) + 1)
    df_presencas = criar_aba_presencas(relatorio, quantidade_encontros)
    df_certificacao = organizar_colunas(relatorio, quantidade_encontros)
    df_interacoes_participante = criar_aba_interacoes_participante(relatorio, lista_interacoes, resultados)
    df_interacoes_encontro = criar_aba_interacoes_encontro(
        len(convocados),
        lista_resumos,
        lista_interacoes,
        resultados,
        config=config,
        carga_horaria_horas=carga_horaria_horas,
    )
    df_indicadores = criar_aba_indicadores(
        len(convocados),
        relatorio,
        df_interacoes_participante,
        df_interacoes_encontro,
        lista_resumos,
        resultados,
        config=config,
        carga_horaria_horas=carga_horaria_horas,
    )
    df_custos = criar_aba_custos(
        total_convidados=len(convocados),
        relatorio=relatorio,
        quantidade_encontros=quantidade_encontros,
        carga_horaria_horas=carga_horaria_horas,
        lista_resumos=lista_resumos,
        lista_resultados_encontros=resultados,
        config=config,
    )
    df_informacoes = criar_aba_informacoes_curso(config)

    nome_arquivo_seguro = sanitizar_nome_arquivo(caminho_saida_excel.stem) + caminho_saida_excel.suffix
    caminho_saida_excel = caminho_saida_excel.parent / nome_arquivo_seguro
    datas_encontros = _coletar_datas_encontros(arquivos_presenca, lista_resumos, config)
    if not df_interacoes_encontro.empty:
        df_interacoes_encontro["Data"] = datas_encontros

    _emitir_progresso(on_progress, total_etapas, total_etapas, f"Salvando planilha em {caminho_saida_excel.name}...")
    _emitir_log(on_log, "info", f"Formatando e salvando planilha em: {caminho_saida_excel.name}...")
    garantir_diretorio(caminho_saida_excel.parent)
    exportar_excel(
        df_certificacao,
        caminho_saida_excel,
        df_presencas=df_presencas,
        df_informacoes=df_informacoes,
        df_interacoes_participante=df_interacoes_participante,
        df_interacoes_encontro=df_interacoes_encontro,
        df_indicadores=df_indicadores,
        df_custos=df_custos,
        datas_encontros=datas_encontros,
    )

    total_aptos = int((df_certificacao["Apto por CH"] == "APTO").sum())
    total_participantes = len(df_certificacao)
    _emitir_log(
        on_log,
        "sucesso",
        f"Relatório gerado! Convocados: {total_participantes} | Aptos: {total_aptos}",
    )

    return df_certificacao


def _normalizar_df_presenca_palestra(df_bruto: pd.DataFrame) -> pd.DataFrame:
    """Garante colunas padronizadas Nome, Email e Duração da Reunião na leitura da Seção 2."""
    if df_bruto is None or df_bruto.empty:
        return pd.DataFrame(columns=["Nome", "Email", "Duração da Reunião"])
    df = df_bruto.copy()
    col_dur = "Duração da Reunião" if "Duração da Reunião" in df.columns else None
    if col_dur is None:
        for c in df.columns:
            cu = str(c).upper()
            if "DURA" in cu or "PERMANENCIA" in cu or "TEMPO" in cu:
                col_dur = c
                break
    if col_dur is None:
        df["Duração da Reunião"] = "00:00:00"
    elif col_dur != "Duração da Reunião":
        df = df.rename(columns={col_dur: "Duração da Reunião"})

    col_email = "Email" if "Email" in df.columns else None
    if col_email is None:
        for c in df.columns:
            cu = str(c).upper()
            if "EMAIL" in cu or "CORREIO" in cu:
                col_email = c
                break
    if col_email is None:
        df["Email"] = ""
    elif col_email != "Email":
        df = df.rename(columns={col_email: "Email"})

    return df[["Nome", "Email", "Duração da Reunião"]]


def gerar_relatorio_palestra(
    arquivo_presenca: Path,
    caminho_saida_excel: Path,
    duracao_prevista_horas: float,
    tempo_comparecimento_minutos: int = 30,
    caminho_servidores: Optional[Path] = None,
    caminho_convocados: Optional[Path] = None,
    config: Optional[Dict[str, Any]] = None,
    on_log: Optional[Callable[[str, str], None]] = None,
    on_progress: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    """Executa o pipeline dedicado de geração de relatório de desempenho para Palestras."""
    arquivo_presenca = Path(arquivo_presenca)
    caminho_saida_excel = Path(caminho_saida_excel)

    if not existe_com_fallback(arquivo_presenca):
        raise FileNotFoundError(f"Lista de presença não encontrada: {arquivo_presenca}")

    config_eff = dict(config or {})
    if "NOME_DO_CURSO" not in config_eff:
        config_eff["NOME_DO_CURSO"] = caminho_saida_excel.stem.replace("Relatório de Palestra - ", "").strip() or "Palestra"
    if "CARGA_HORARIA" not in config_eff:
        config_eff["CARGA_HORARIA"] = duracao_prevista_horas
    if "TEMPO_MINIMO_PRESENCA_MINUTOS" not in config_eff:
        config_eff["TEMPO_MINIMO_PRESENCA_MINUTOS"] = tempo_comparecimento_minutos

    total_etapas = 5
    emails_ignorados, h_ini_cfg, h_fim_cfg = _extrair_filtros_config(config_eff, on_log)

    _emitir_progresso(on_progress, 1, total_etapas, f"Lendo lista de presença: {arquivo_presenca.name}")
    _emitir_log(on_log, "info", f"Processando lista de presença da palestra: {arquivo_presenca.name}")

    servidores = None
    tem_servidores = False
    if caminho_servidores is not None and existe_com_fallback(Path(caminho_servidores)):
        _emitir_log(on_log, "info", "Carregando lista global de servidores para enriquecer UORGs...")
        servidores = ler_excel_com_fallback(Path(caminho_servidores))
        tem_servidores = True
    else:
        _emitir_log(on_log, "info", "Lista global de servidores não cadastrada — prosseguindo sem UORG institucional.")

    h_ini_enc, h_fim_enc = _resolver_janela_encontro(arquivo_presenca, config_eff, h_ini_cfg, h_fim_cfg)
    resumo = ler_resumo_reuniao(arquivo_presenca)
    dados_atividades = ler_atividades_reuniao(arquivo_presenca)

    if dados_atividades is not None:
        if emails_ignorados:
            dados_atividades = filtrar_emails_ignorados(dados_atividades, emails_ignorados)
        data_ref = resolver_data_encontro_consistente(resumo, dados_atividades)
        df_presenca_proc = processar_atividades_reuniao(
            dados_atividades,
            horario_inicio=h_ini_enc,
            horario_fim=h_fim_enc,
            data_referencia=data_ref,
        )
    else:
        df_bruto = ler_presenca(arquivo_presenca)
        if emails_ignorados:
            df_bruto = filtrar_emails_ignorados(df_bruto, emails_ignorados)
        df_presenca_proc = _normalizar_df_presenca_palestra(df_bruto)

    _emitir_progresso(on_progress, 2, total_etapas, "Extraindo métricas de engajamento...")
    try:
        dados_secao2 = ler_presenca(arquivo_presenca)
        if emails_ignorados:
            dados_secao2 = filtrar_emails_ignorados(dados_secao2, emails_ignorados)
        df_interacoes = processar_interacoes_participantes(dados_secao2)
    except ValueError:
        df_interacoes = pd.DataFrame(columns=[
            "Nome", "Email", "camera_qtd", "camera_ligou",
            "microfone_qtd", "microfone_ligou", "maos_qtd", "reacoes_qtd"
        ])

    _emitir_progresso(on_progress, 3, total_etapas, "Consolidando participantes e indicadores...")
    convocados = None
    tem_convidados = False
    nome_convidados = ""
    if caminho_convocados is not None and existe_com_fallback(Path(caminho_convocados)):
        _emitir_log(on_log, "info", "Cruzando lista de presença com a lista de convidados...")
        convocados = ler_convocados(Path(caminho_convocados))
        if emails_ignorados:
            convocados = filtrar_emails_ignorados(convocados, emails_ignorados)
        tem_convidados = True
        nome_convidados = str(config_eff.get("CONVIDADOS_NOME_ORIGINAL") or Path(caminho_convocados).name)
    else:
        _emitir_log(on_log, "info", "Nenhuma lista de convidados informada — apurando participantes da reunião aberta.")

    df_participantes = criar_aba_participantes_palestra(
        df_presenca=df_presenca_proc,
        df_interacoes=df_interacoes,
        tempo_comparecimento_minutos=tempo_comparecimento_minutos,
        duracao_prevista_horas=duracao_prevista_horas,
        servidores=servidores,
        convocados=convocados,
    )

    duracao_prevista_seg = int(round(max(0.0, float(duracao_prevista_horas or 0.0)) * 3600.0))
    duracao_realizada_seg = calcular_duracao_realizada_encontro_segundos(
        resumo=resumo,
        df_atividades=dados_atividades,
        df_resultado=df_presenca_proc,
        horario_inicio=h_ini_enc,
        horario_fim=h_fim_enc,
        duracao_prevista_seg=duracao_prevista_seg,
    )

    _emitir_progresso(on_progress, 4, total_etapas, "Montando abas do relatório de desempenho...")
    df_indicadores = criar_aba_indicadores_palestra(
        df_participantes=df_participantes,
        tem_convidados=tem_convidados,
        duracao_prevista_horas=duracao_prevista_horas,
        duracao_realizada_seg=duracao_realizada_seg,
    )
    df_uorg = criar_aba_uorg_palestra(df_participantes) if tem_servidores else None
    df_custos = criar_aba_custos_palestra(
        df_participantes=df_participantes,
        tem_convidados=tem_convidados,
        duracao_prevista_horas=duracao_prevista_horas,
        duracao_realizada_seg=duracao_realizada_seg,
        config=config_eff,
    )
    df_informacoes = criar_aba_informacoes_palestra(
        config=config_eff,
        tem_convidados=tem_convidados,
        nome_convidados=nome_convidados,
        tem_servidores=tem_servidores,
    )

    _emitir_progresso(on_progress, 5, total_etapas, f"Salvando planilha em {caminho_saida_excel.name}...")
    _emitir_log(on_log, "info", f"Formatando e salvando relatório da palestra em: {caminho_saida_excel.name}...")
    caminho_salvo = exportar_excel_palestra(
        caminho_saida=caminho_saida_excel,
        df_indicadores=df_indicadores,
        df_participantes=df_participantes,
        df_uorg=df_uorg,
        df_custos=df_custos,
        df_informacoes=df_informacoes,
    )

    totais = int((df_participantes["Status"] == "Presente").sum()) if not df_participantes.empty else 0
    insuficientes = int((df_participantes["Status"] == "Tempo insuficiente").sum()) if not df_participantes.empty else 0
    nao_conv = (
        int(((df_participantes["Convidado"] == "Não") & (df_participantes["Status"] == "Presente")).sum())
        if tem_convidados and not df_participantes.empty and "Convidado" in df_participantes.columns
        else 0
    )
    detalhe_nao_conv = f" ({nao_conv} não convidado(s))" if nao_conv > 0 else ""
    _emitir_log(
        on_log,
        "sucesso",
        f"Relatório da palestra gerado! Participantes totais: {totais}{detalhe_nao_conv} | Tempo insuficiente: {insuficientes}",
    )

    return {
        "caminho_saida": caminho_salvo,
        "df_indicadores": df_indicadores,
        "df_participantes": df_participantes,
        "df_uorg": df_uorg,
        "df_custos": df_custos,
        "df_informacoes": df_informacoes,
        "tem_convidados": tem_convidados,
        "tem_servidores": tem_servidores,
    }


def _celula_tempo_para_segundos(val: Any) -> int:
    if isinstance(val, (int, float)):
        return max(0, int(round(float(val) * 86400.0)))
    if isinstance(val, time):
        return val.hour * 3600 + val.minute * 60 + val.second
    if isinstance(val, timedelta):
        return max(0, int(round(val.total_seconds())))
    return tempo_em_segundos(val)


def carregar_relatorio_palestra(caminho_relatorio: Path) -> Dict[str, Any]:
    """Lê os dados cacheados do relatório Excel de Palestra para exibição na Aba 3."""
    from openpyxl import load_workbook

    if not existe_com_fallback(caminho_relatorio):
        raise FileNotFoundError(f"Relatório de palestra não encontrado: {caminho_relatorio}")

    try:
        wb = load_workbook(caminho_relatorio, data_only=True, read_only=True)
    except (FileNotFoundError, OSError):
        wb = load_workbook(caminho_estendido(caminho_relatorio), data_only=True, read_only=True)

    indicadores: Dict[str, Any] = {}
    participantes: List[Dict[str, Any]] = []
    por_uorg: List[Dict[str, Any]] = []
    tem_convidados = False

    try:
        if "Indicadores" in wb.sheetnames:
            rows_ind = list(wb["Indicadores"].iter_rows(values_only=True))
            for row in rows_ind[1:]:
                if not row or not row[0]:
                    continue
                rotulo = str(row[0]).strip()
                val = row[1] if len(row) > 1 else None
                if rotulo == "Convidados / inscritos":
                    tem_convidados = True
                if any(t in rotulo for t in ("Duração", "Tempo médio")):
                    seg = _celula_tempo_para_segundos(val)
                    indicadores[rotulo] = segundos_em_formato_digital(seg).zfill(8) if len(segundos_em_formato_digital(seg)) < 8 else segundos_em_formato_digital(seg)
                    indicadores[f"{rotulo}__seg"] = seg
                elif any(t in rotulo for t in ("Taxa", "Participações")):
                    try:
                        indicadores[rotulo] = float(val or 0.0)
                    except (TypeError, ValueError):
                        indicadores[rotulo] = 0.0
                else:
                    try:
                        indicadores[rotulo] = int(round(float(val or 0)))
                    except (TypeError, ValueError):
                        indicadores[rotulo] = 0

        if "Participantes" in wb.sheetnames:
            rows_p = list(wb["Participantes"].iter_rows(values_only=True))
            if rows_p:
                cab = [str(c or "").strip() for c in rows_p[0]]
                idx_map = {nome: i for i, nome in enumerate(cab)}
                if "Convidado" in idx_map:
                    tem_convidados = True

                def _get(r, col_nome, padrao=None):
                    i = idx_map.get(col_nome)
                    return r[i] if (i is not None and i < len(r)) else padrao

                def _get_any(r, col_nomes, padrao=None):
                    for col_nome in col_nomes:
                        i = idx_map.get(col_nome)
                        if i is not None and i < len(r):
                            return r[i]
                    return padrao

                for row in rows_p[1:]:
                    nome = str(_get(row, "Nome", "") or "").strip()
                    if not nome:
                        continue
                    tempo_raw = _get_any(row, ("Tempo", "Tempo na Palestra"), 0)
                    tempo_seg = _celula_tempo_para_segundos(tempo_raw)
                    tempo_fmt = _formatar_duracao_celula_matriz(tempo_raw)
                    if len(tempo_fmt) == 7:
                        tempo_fmt = "0" + tempo_fmt
                    try:
                        pct_dur = float(_get_any(row, ("% Duração", "% da Duração"), 0.0) or 0.0)
                    except (TypeError, ValueError):
                        pct_dur = 0.0
                    status = str(_get(row, "Status", "") or "").strip()
                    if status == "Ausente":
                        tem_convidados = True
                    convidado_txt = str(_get(row, "Convidado", "") or "").strip()
                    participantes.append({
                        "nome": nome,
                        "uorg": str(_get(row, "UORG", "") or "").strip(),
                        "email": str(_get(row, "E-mail", "") or "").strip(),
                        "tempo": tempo_fmt,
                        "tempo_seg": tempo_seg,
                        "pct_duracao": pct_dur,
                        "status": status,
                        "convidado": convidado_txt,
                        "camera": str(_get(row, "Câmera", "Não") or "Não").strip(),
                        "microfone": str(_get(row, "Microfone", "Não") or "Não").strip(),
                        "maos": int(_get_any(row, ("Mãos", "Mãos levantadas"), 0) or 0),
                        "reacoes": int(_get(row, "Reações", 0) or 0),
                    })

        if "Participação por UORG" in wb.sheetnames:
            rows_u = list(wb["Participação por UORG"].iter_rows(values_only=True))
            if rows_u:
                cab_u = [str(c or "").strip() for c in rows_u[0]]
                mapa_u = {nome: i for i, nome in enumerate(cab_u)}
                idx_uorg = mapa_u.get("UORG", 1 if cab_u and cab_u[0] == ID_PARTICIPANTE else 0)
                idx_qtd = mapa_u.get(
                    "Participantes totais",
                    mapa_u.get("Participantes válidos", idx_uorg + 1),
                )
                idx_pct = mapa_u.get("% do Total", idx_qtd + 1)
                for row in rows_u[1:]:
                    if not row or idx_uorg >= len(row) or not row[idx_uorg]:
                        continue
                    try:
                        qtd = int(row[idx_qtd] or 0) if idx_qtd < len(row) else 0
                    except (TypeError, ValueError):
                        qtd = 0
                    try:
                        pct = float(row[idx_pct] or 0.0) if idx_pct < len(row) else 0.0
                    except (TypeError, ValueError):
                        pct = 0.0
                    por_uorg.append({
                        "uorg": str(row[idx_uorg]).strip(),
                        "validos": qtd,
                        "pct_total": pct,
                    })
    finally:
        wb.close()

    return {
        "tem_convidados": tem_convidados,
        "indicadores": indicadores,
        "participantes": participantes,
        "por_uorg": por_uorg,
    }
