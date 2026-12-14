"""Construção dos DataFrames das abas Indicadores, Custos e Informações do Curso."""

from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from core.certificados import formatar_carga_horaria
from core.emails import renderizar_assunto_email
from core.presenca.abas_participacao import _calcular_tempo_medio_encontro_seg
from core.presenca.teams_parser import calcular_duracoes_realizadas_encontros
from core.presenca.tempo_texto import segundos_em_formato_hh_mm_ss, tempo_em_segundos


def criar_aba_indicadores(
    total_convidados: int,
    relatorio: pd.DataFrame,
    df_interacoes_participante: pd.DataFrame,
    df_interacoes_encontro: pd.DataFrame,
    lista_resumos: List[Dict[str, Any]],
    lista_resultados_encontros: List[pd.DataFrame],
    config: Optional[Dict[str, Any]] = None,
    carga_horaria_horas: Optional[float] = None,
) -> pd.DataFrame:
    """
    Cria a Aba 3: 'Indicadores'.
    Colunas: 'Indicador', 'Resultado'
    Linhas:
    - Convidados a participar
    - Participantes totais
    - Participantes certificados
    - Carga horária realizada
    - Tempo médio de participação
    - Taxa de certificação
    - Participações com Câmera
    - Participações com Microfone
    - Total de reações
    - Total de mãos levantadas
    """
    # 1. Convidados a participar
    convidados_val = total_convidados

    # 2. Participantes totais (presentes em pelo menos 1 encontro)
    if "Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Presenças"] >= 1).sum())
    elif "Qtd Presenças" in df_interacoes_participante.columns:
        participantes_totais = int((df_interacoes_participante["Qtd Presenças"] >= 1).sum())
    elif "Quantidade de presenças" in df_interacoes_participante.columns:
        participantes_totais = int((df_interacoes_participante["Quantidade de presenças"] >= 1).sum())
    else:
        participantes_totais = 0

    # 3. Participantes certificados (por CH)
    if "Apto por CH" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto por CH"] == "APTO").sum())
    elif "Apto ao Certificado" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto ao Certificado"].astype(str).str.upper().isin(["SIM", "APTO"])).sum())
    else:
        participantes_certificados = 0

    # 4. Carga horária realizada (soma duração efetiva de todos os encontros em tempo serial do Excel)
    duracoes_efetivas = calcular_duracoes_realizadas_encontros(
        lista_resumos=lista_resumos,
        lista_resultados_encontros=lista_resultados_encontros,
        config=config,
        carga_horaria_horas=carga_horaria_horas,
    )
    total_segundos_encontros = sum(duracoes_efetivas)
    total_segundos_tempo_medio = sum(
        _calcular_tempo_medio_encontro_seg(resumo, df_res, config=config)
        for resumo, df_res in zip(lista_resumos, lista_resultados_encontros)
    )

    carga_realizada_serial = total_segundos_encontros / 86400.0
    tempo_medio_realizado_str = segundos_em_formato_hh_mm_ss(total_segundos_tempo_medio)

    # 5. Taxa de certificação (certificados / convidados)
    taxa_certificacao = (
        participantes_certificados / convidados_val
        if convidados_val > 0 else 0.0
    )

    # 6. Participações com Câmera (% de pessoas que ligaram câmera ao menos 1 vez sobre Participantes Totais)
    col_cam = (
        "Câmera" if "Câmera" in df_interacoes_participante.columns
        else ("Presenças com câmera" if "Presenças com câmera" in df_interacoes_participante.columns else None)
    )
    pessoas_camera = int((df_interacoes_participante[col_cam] >= 1).sum()) if col_cam else 0
    participacoes_camera = (
        pessoas_camera / participantes_totais
        if participantes_totais > 0 else 0.0
    )

    # 7. Participações com Microfone (% de pessoas que ligaram microfone ao menos 1 vez sobre Participantes Totais)
    col_mic = (
        "Microfone" if "Microfone" in df_interacoes_participante.columns
        else ("Presenças com microfone" if "Presenças com microfone" in df_interacoes_participante.columns else None)
    )
    pessoas_microfone = int((df_interacoes_participante[col_mic] >= 1).sum()) if col_mic else 0
    participacoes_microfone = (
        pessoas_microfone / participantes_totais
        if participantes_totais > 0 else 0.0
    )

    # 8. Total de reações (soma de todos os encontros e participantes)
    col_reac = (
        "Total Reações" if "Total Reações" in df_interacoes_participante.columns
        else ("Quantidade de reações" if "Quantidade de reações" in df_interacoes_participante.columns else None)
    )
    total_reacoes = int(df_interacoes_participante[col_reac].sum()) if col_reac else 0

    # 9. Total de mãos levantadas (soma de todos os encontros e participantes)
    col_maos = "Mãos levantadas" if "Mãos levantadas" in df_interacoes_participante.columns else None
    total_maos = int(df_interacoes_participante[col_maos].sum()) if col_maos else 0

    linhas = [
        {"Indicador": "Convidados a participar", "Resultado": convidados_val},
        {"Indicador": "Participantes totais", "Resultado": participantes_totais},
        {"Indicador": "Participantes certificados", "Resultado": participantes_certificados},
        {"Indicador": "Carga horária realizada", "Resultado": carga_realizada_serial},
        {"Indicador": "Tempo médio de participação", "Resultado": tempo_medio_realizado_str},
        {"Indicador": "Taxa de certificação", "Resultado": taxa_certificacao},
        {"Indicador": "Participações com Câmera", "Resultado": participacoes_camera},
        {"Indicador": "Participações com Microfone", "Resultado": participacoes_microfone},
        {"Indicador": "Total de reações", "Resultado": total_reacoes},
        {"Indicador": "Total de mãos levantadas", "Resultado": total_maos},
    ]

    return pd.DataFrame(linhas)


def criar_aba_custos(
    total_convidados: int,
    relatorio: pd.DataFrame,
    quantidade_encontros: int,
    carga_horaria_horas: float,
    lista_resumos: List[Dict[str, Any]],
    lista_resultados_encontros: List[pd.DataFrame],
    config: Optional[Dict[str, Any]] = None,
) -> pd.DataFrame:
    """
    Cria a Aba 'Custos'.
    Colunas: 'Item', 'Valor'
    Linhas:
    - Convidados a participar
    - Participantes totais
    - Participantes certificados
    - Custo total
    - Quantidade de encontros
    - Carga horária
    - Carga horária realizada
    - Tempo médio de participação realizado
    - Custo por convidado
    - Custo por participante
    - Custo por certificado
    - Custo por encontro
    - Custo por hora prevista
    - Custo por hora realizada
    - Custo por hora de participação média
    """
    convidados_val = int(total_convidados)

    # Participantes totais (presentes em pelo menos 1 encontro)
    if "Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Presenças"] >= 1).sum())
    elif "Qtd Presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Qtd Presenças"] >= 1).sum())
    elif "Quantidade de presenças" in relatorio.columns:
        participantes_totais = int((relatorio["Quantidade de presenças"] >= 1).sum())
    else:
        participantes_totais = 0

    # Participantes certificados
    if "Apto por CH" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto por CH"] == "APTO").sum())
    elif "Apto ao Certificado" in relatorio.columns:
        participantes_certificados = int((relatorio["Apto ao Certificado"].astype(str).str.upper().isin(["SIM", "APTO"])).sum())
    else:
        participantes_certificados = 0

    # Custo total
    if config and ("CUSTO_TOTAL_EM_REAIS" in config or "CUSTO_TOTAL_REAIS" in config or "CUSTO_TOTAL" in config):
        custo_raw = config.get("CUSTO_TOTAL_EM_REAIS", config.get("CUSTO_TOTAL_REAIS", config.get("CUSTO_TOTAL", 0.0)))
        try:
            if isinstance(custo_raw, str):
                limpo = custo_raw.replace("R$", "").replace("r$", "").strip()
                if "," in limpo and "." in limpo:
                    limpo = limpo.replace(".", "").replace(",", ".")
                elif "," in limpo:
                    limpo = limpo.replace(",", ".")
                custo_total = float(limpo)
            else:
                custo_total = float(custo_raw)
        except (ValueError, TypeError):
            custo_total = 0.0
    else:
        custo_total = 0.0

    qtd_encontros = int(quantidade_encontros)

    # Carga horária prevista (formato HH:MM:SS)
    try:
        ch_segundos = int(float(carga_horaria_horas or 0.0) * 3600)
    except (ValueError, TypeError):
        ch_segundos = 0
    carga_horaria_str = segundos_em_formato_hh_mm_ss(ch_segundos)

    # Carga horária realizada (soma duração efetiva dos encontros em tempo serial do Excel)
    duracoes_efetivas = calcular_duracoes_realizadas_encontros(
        lista_resumos=lista_resumos,
        lista_resultados_encontros=lista_resultados_encontros,
        config=config,
        carga_horaria_horas=carga_horaria_horas,
    )
    total_segundos_encontros = sum(duracoes_efetivas)
    total_segundos_tempo_medio = sum(
        _calcular_tempo_medio_encontro_seg(resumo, df_res, config=config)
        for resumo, df_res in zip(lista_resumos, lista_resultados_encontros)
    )

    carga_realizada_serial = total_segundos_encontros / 86400.0
    tempo_medio_realizado_str = segundos_em_formato_hh_mm_ss(total_segundos_tempo_medio)

    # Métricas derivadas de custo
    custo_por_convidado = (custo_total / convidados_val) if convidados_val > 0 else 0.0
    custo_por_participante = (custo_total / participantes_totais) if participantes_totais > 0 else 0.0
    custo_por_certificado = (custo_total / participantes_certificados) if participantes_certificados > 0 else 0.0
    custo_por_encontro = (custo_total / qtd_encontros) if qtd_encontros > 0 else 0.0

    # Custo por hora prevista: Custo total / Carga Horária Prevista
    horas_previstas = float(carga_horaria_horas or 0.0)
    if horas_previstas > 0:
        custo_por_hora_prevista = custo_total / horas_previstas
    else:
        custo_por_hora_prevista = 0.0

    # Custo por hora realizada: Custo total / Carga Horária Realizada (com fallback para prevista)
    horas_realizadas = total_segundos_encontros / 3600.0
    if horas_realizadas > 0:
        custo_por_hora_realizada = custo_total / horas_realizadas
    elif horas_previstas > 0:
        custo_por_hora_realizada = custo_por_hora_prevista
    else:
        custo_por_hora_realizada = 0.0

    # Custo por hora de participação média: Custo total / Tempo Médio Acumulado
    horas_tempo_medio = total_segundos_tempo_medio / 3600.0
    if horas_tempo_medio > 0:
        custo_por_hora_participacao = custo_total / horas_tempo_medio
    else:
        custo_por_hora_participacao = 0.0

    linhas = [
        {"Item": "Convidados a participar", "Valor": convidados_val},
        {"Item": "Participantes totais", "Valor": participantes_totais},
        {"Item": "Participantes certificados", "Valor": participantes_certificados},
        {"Item": "Custo total", "Valor": custo_total},
        {"Item": "Quantidade de encontros", "Valor": qtd_encontros},
        {"Item": "Carga horária", "Valor": carga_horaria_str},
        {"Item": "Carga horária realizada", "Valor": carga_realizada_serial},
        {"Item": "Tempo médio de participação realizado", "Valor": tempo_medio_realizado_str},
        {"Item": "Custo por convidado", "Valor": custo_por_convidado},
        {"Item": "Custo por participante", "Valor": custo_por_participante},
        {"Item": "Custo por certificado", "Valor": custo_por_certificado},
        {"Item": "Custo por encontro", "Valor": custo_por_encontro},
        {"Item": "Custo por hora prevista", "Valor": custo_por_hora_prevista},
        {"Item": "Custo por hora realizada", "Valor": custo_por_hora_realizada},
        {"Item": "Custo por hora de participação média", "Valor": custo_por_hora_participacao},
    ]

    return pd.DataFrame(linhas)


def formatar_valor_configuracao(chave: str, valor: Any, config: Dict[str, Any]) -> str:
    """Formata valores das variáveis para exibição amigável e não técnica."""
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        if chave == "DATA_FIM":
            dt_inicio = config.get("DATA_INICIO", "")
            return f"{dt_inicio} (Curso de 1 dia)" if dt_inicio else "Curso de 1 dia"
        if chave == "LOCAL_EMISSAO":
            return "Brasília — DF"
        if chave in ("HORARIO_INICIO", "HORARIO_FIM"):
            return "Sem recorte"
        return "-"

    val_str = str(valor).strip()

    if chave in ("HORARIO_INICIO", "HORARIO_FIM"):
        if hasattr(valor, "strftime"):
            return valor.strftime("%H:%M:%S") if valor.second else valor.strftime("%H:%M")
        return val_str

    if chave == "CARGA_HORARIA":
        return formatar_carga_horaria(val_str)

    elif chave in ("PERCENTUAL_MINIMO_CARGA", "PERCENTUAL_MINIMO_ENCONTROS"):
        try:
            pct_num = float(str(val_str).replace("%", "").replace(",", "."))
            if pct_num > 1.0:
                pct_num = pct_num / 100.0
            pct_100 = pct_num * 100.0
            if pct_100.is_integer():
                return f"{int(pct_100)}%"
            return f"{pct_100:.1f}%"
        except (ValueError, TypeError):
            return f"{val_str}%"

    elif chave == "TEMPO_MINIMO_PRESENCA_MINUTOS":
        try:
            minutos = int(float(str(val_str).replace(",", ".")))
            return f"{minutos} minutos" if minutos != 1 else "1 minuto"
        except (ValueError, TypeError):
            return f"{val_str} minutos"

    elif chave == "DATA_FIM":
        if not val_str or val_str == config.get("DATA_INICIO"):
            dt_inicio = config.get("DATA_INICIO", "")
            return f"{dt_inicio} (Curso de 1 dia)" if dt_inicio else "Curso de 1 dia"
        return val_str

    elif chave == "ASSUNTO_EMAIL":
        return renderizar_assunto_email(val_str, nome=None, config=config)

    elif chave in ("CUSTO_TOTAL_EM_REAIS", "CUSTO_TOTAL_REAIS", "CUSTO_TOTAL"):
        try:
            val_limpo = str(val_str).replace("R$", "").replace("r$", "").strip()
            if "," in val_limpo and "." in val_limpo:
                val_limpo = val_limpo.replace(".", "").replace(",", ".")
            elif "," in val_limpo:
                val_limpo = val_limpo.replace(",", ".")
            val_f = float(val_limpo)
            return f"R$ {val_f:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        except (ValueError, TypeError):
            return f"R$ {val_str}"

    return val_str


def _resumir_horarios_encontros(config: Dict[str, Any]) -> Tuple[str, str, str, str]:
    """
    Retorna (val_inicio, val_fim, obs_inicio, obs_fim) para a aba 'Informações do Curso'.
    Se todos os encontros compartilham a mesma janela ou se há apenas horário global, exibe o valor único.
    Se os encontros possuem horários distintos, indica 'Variável por encontro' e detalha nas observações.
    """
    obs_padrao_ini = "Horário inicial considerado para contabilizar a permanência em cada encontro."
    obs_padrao_fim = "Horário final considerado para contabilizar a permanência em cada encontro."

    encontros = config.get("ENCONTROS") or []
    pares = [(str(e.get("horario_inicio", "")).strip(), str(e.get("horario_fim", "")).strip()) for e in encontros]
    pares_preenchidos = [(i, f) for i, f in pares if i or f]

    if not pares_preenchidos:
        return (
            formatar_valor_configuracao("HORARIO_INICIO", config.get("HORARIO_INICIO", ""), config),
            formatar_valor_configuracao("HORARIO_FIM", config.get("HORARIO_FIM", ""), config),
            obs_padrao_ini,
            obs_padrao_fim,
        )

    unicos = set(pares)
    if len(unicos) == 1:
        ini_u, fim_u = next(iter(unicos))
        return (
            formatar_valor_configuracao("HORARIO_INICIO", ini_u, config),
            formatar_valor_configuracao("HORARIO_FIM", fim_u, config),
            obs_padrao_ini,
            obs_padrao_fim,
        )

    detalhes_ini = " | ".join(
        f"Enc. {idx}: {ini or '-'}" for idx, (ini, _) in enumerate(pares, start=1)
    )
    detalhes_fim = " | ".join(
        f"Enc. {idx}: {fim or '-'}" for idx, (_, fim) in enumerate(pares, start=1)
    )
    return (
        "Variável por encontro",
        "Variável por encontro",
        f"Por encontro: {detalhes_ini}",
        f"Por encontro: {detalhes_fim}",
    )


def criar_aba_informacoes_curso(config: Optional[Dict[str, Any]] = None) -> pd.DataFrame:
    """
    Cria DataFrame para a aba 'Informações do Curso'.
    Contém 3 colunas amigáveis:
    - 'Item': Nome descritivo da informação do curso
    - 'Configuração': Valor formatado de modo acessível e não técnico (ex: '75%', '30 minutos')
    - 'Observação': Breve explicação sobre a finalidade da informação
    """
    if not config:
        config = {}

    pct_encontros = config.get("PERCENTUAL_MINIMO_ENCONTROS", 0.75)
    try:
        pct_encontros_num = float(str(pct_encontros).replace("%", "").replace(",", "."))
        if pct_encontros_num > 1.0:
            pct_encontros_num = pct_encontros_num / 100.0
    except (ValueError, TypeError):
        pct_encontros_num = 0.75

    pct_carga = config.get("PERCENTUAL_MINIMO_CARGA", 0.75)
    try:
        pct_carga_num = float(str(pct_carga).replace("%", "").replace(",", "."))
        if pct_carga_num > 1.0:
            pct_carga_num = pct_carga_num / 100.0
    except (ValueError, TypeError):
        pct_carga_num = 0.75

    data_emissao = config.get("DATA_EMISSAO")
    if not data_emissao:
        data_emissao = config.get("DATA_FIM") or config.get("DATA_INICIO") or ""

    val_h_ini, val_h_fim, obs_h_ini, obs_h_fim = _resumir_horarios_encontros(config)

    linhas = [
        {
            "Item": "Nome do Curso",
            "Configuração": formatar_valor_configuracao("NOME_DO_CURSO", config.get("NOME_DO_CURSO", ""), config),
            "Observação": "Nome oficial da capacitação que será impresso no certificado.",
        },
        {
            "Item": "Carga Horária",
            "Configuração": formatar_valor_configuracao("CARGA_HORARIA", config.get("CARGA_HORARIA", ""), config),
            "Observação": "Carga horária total prevista para o curso, utilizada para o cálculo de frequência.",
        },
        {
            "Item": "Data de Início",
            "Configuração": formatar_valor_configuracao("DATA_INICIO", config.get("DATA_INICIO", ""), config),
            "Observação": "Data do primeiro encontro ou início das atividades do treinamento.",
        },
        {
            "Item": "Data de Fim",
            "Configuração": formatar_valor_configuracao("DATA_FIM", config.get("DATA_FIM", ""), config),
            "Observação": "Data de encerramento das atividades.",
        },
        {
            "Item": "Local de Emissão",
            "Configuração": formatar_valor_configuracao("LOCAL_EMISSAO", config.get("LOCAL_EMISSAO", "Brasília — DF"), config),
            "Observação": "Cidade e UF do órgão emissor exibidas no certificado.",
        },
        {
            "Item": "Data de Emissão",
            "Configuração": formatar_valor_configuracao("DATA_EMISSAO", data_emissao, config),
            "Observação": "Data oficial de registro e expedição impressa no certificado.",
        },
        {
            "Item": "Percentual Mínimo de Carga Horária",
            "Configuração": pct_carga_num,
            "Observação": "Percentual mínimo da carga horária exigido para que o participante seja aprovado.",
        },
        {
            "Item": "Percentual Mínimo de Presença em Encontros",
            "Configuração": pct_encontros_num,
            "Observação": "Percentual mínimo de encontros/aulas em que o participante deve comparecer.",
        },
        {
            "Item": "Tempo Mínimo de Permanência na Reunião",
            "Configuração": formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", config.get("TEMPO_MINIMO_PRESENCA_MINUTOS", 30), config),
            "Observação": "Tempo mínimo exigido em cada reunião para validação da presença no encontro.",
        },
        {
            "Item": "Horário de Início",
            "Configuração": val_h_ini,
            "Observação": obs_h_ini,
        },
        {
            "Item": "Horário de Fim",
            "Configuração": val_h_fim,
            "Observação": obs_h_fim,
        },
    ]

    return pd.DataFrame(linhas)


def _extrair_custo_total_config(config: Optional[Dict[str, Any]]) -> float:
    if not config:
        return 0.0
    if not any(k in config for k in ("CUSTO_TOTAL_EM_REAIS", "CUSTO_TOTAL_REAIS", "CUSTO_TOTAL")):
        return 0.0
    custo_raw = config.get("CUSTO_TOTAL_EM_REAIS", config.get("CUSTO_TOTAL_REAIS", config.get("CUSTO_TOTAL", 0.0)))
    try:
        if isinstance(custo_raw, str):
            limpo = custo_raw.replace("R$", "").replace("r$", "").strip()
            if "," in limpo and "." in limpo:
                limpo = limpo.replace(".", "").replace(",", ".")
            elif "," in limpo:
                limpo = limpo.replace(",", ".")
            return float(limpo)
        return float(custo_raw or 0.0)
    except (ValueError, TypeError):
        return 0.0


def _calcular_metricas_palestra(
    df_participantes: pd.DataFrame,
    tem_convidados: bool,
    duracao_prevista_horas: float,
    duracao_realizada_seg: int,
) -> Dict[str, Any]:
    validos_df = df_participantes[df_participantes["Status"] == "Presente"] if not df_participantes.empty else df_participantes
    insuf_df = df_participantes[df_participantes["Status"] == "Tempo insuficiente"] if not df_participantes.empty else df_participantes
    ausentes_df = df_participantes[df_participantes["Status"] == "Ausente"] if not df_participantes.empty else df_participantes

    participantes_totais = len(validos_df)
    entradas_insuficientes = len(insuf_df)
    ausentes = len(ausentes_df)
    total_pessoas = len(df_participantes)

    if tem_convidados and "Convidado" in df_participantes.columns and not df_participantes.empty:
        convidados_df = df_participantes[df_participantes["Convidado"] == "Sim"]
        nao_conv_df = df_participantes[df_participantes["Convidado"] == "Não"]
        total_convidados = len(convidados_df)
        convidados_presentes = int((convidados_df["Status"] == "Presente").sum())
        nao_convidados = int((nao_conv_df["Status"] == "Presente").sum())
        nao_convidados_total = len(nao_conv_df)
    else:
        total_convidados = len(df_participantes) if tem_convidados else 0
        convidados_presentes = participantes_totais if tem_convidados else 0
        nao_convidados = 0
        nao_convidados_total = 0

    taxa_comparecimento = (participantes_totais / total_pessoas) if (tem_convidados and total_pessoas > 0) else 0.0

    duracao_prevista_seg = int(round(max(0.0, float(duracao_prevista_horas or 0.0)) * 3600.0))
    col_tempo_df = next((c for c in ("Tempo", "Tempo na Palestra") if c in validos_df.columns), None)
    if not validos_df.empty and col_tempo_df:
        tempos_validos_seg = [
            int(round(float(v) * 86400.0)) if isinstance(v, (int, float)) else tempo_em_segundos(v)
            for v in validos_df[col_tempo_df]
        ]
        tempo_medio_seg = int(round(sum(tempos_validos_seg) / len(tempos_validos_seg))) if tempos_validos_seg else 0
    else:
        tempo_medio_seg = 0

    taxa_retencao = (tempo_medio_seg / duracao_prevista_seg) if duracao_prevista_seg > 0 else 0.0

    if participantes_totais > 0:
        cam_sim = int((validos_df["Câmera"] == "Sim").sum())
        mic_sim = int((validos_df["Microfone"] == "Sim").sum())
        pct_camera = cam_sim / participantes_totais
        pct_microfone = mic_sim / participantes_totais
    else:
        pct_camera = 0.0
        pct_microfone = 0.0

    col_maos_df = next((c for c in ("Mãos", "Mãos levantadas") if c in df_participantes.columns), None)
    total_maos = int(df_participantes[col_maos_df].sum()) if (not df_participantes.empty and col_maos_df) else 0
    total_reacoes = int(df_participantes["Reações"].sum()) if (not df_participantes.empty and "Reações" in df_participantes.columns) else 0

    return {
        "tem_convidados": tem_convidados,
        "convidados": total_convidados,
        "total_pessoas": total_pessoas,
        "convidados_validos": convidados_presentes,
        "nao_convidados_validos": nao_convidados,
        "nao_convidados": nao_convidados,
        "nao_convidados_total": nao_convidados_total,
        "participantes_totais": participantes_totais,
        "participantes_validos": participantes_totais,
        "entradas_insuficientes": entradas_insuficientes,
        "ausentes": ausentes,
        "taxa_comparecimento": taxa_comparecimento,
        "duracao_prevista_seg": duracao_prevista_seg,
        "duracao_realizada_seg": int(max(0, duracao_realizada_seg)),
        "tempo_medio_seg": tempo_medio_seg,
        "taxa_retencao": taxa_retencao,
        "pct_camera": pct_camera,
        "pct_microfone": pct_microfone,
        "total_maos": total_maos,
        "total_reacoes": total_reacoes,
    }


def criar_aba_indicadores_palestra(
    df_participantes: pd.DataFrame,
    tem_convidados: bool,
    duracao_prevista_horas: float,
    duracao_realizada_seg: int,
) -> pd.DataFrame:
    """Cria a aba 'Indicadores' para o relatório de Palestra."""
    m = _calcular_metricas_palestra(
        df_participantes=df_participantes,
        tem_convidados=tem_convidados,
        duracao_prevista_horas=duracao_prevista_horas,
        duracao_realizada_seg=duracao_realizada_seg,
    )

    linhas: List[Dict[str, Any]] = []
    if tem_convidados:
        linhas.append({"Indicador": "Convidados / inscritos", "Resultado": m["convidados"]})
    linhas.append({"Indicador": "Participantes totais", "Resultado": m["participantes_totais"]})
    if tem_convidados:
        linhas.append({"Indicador": "Participantes não convidados", "Resultado": m["nao_convidados"]})
    linhas.append({"Indicador": "Entradas abaixo do tempo mínimo", "Resultado": m["entradas_insuficientes"]})
    if tem_convidados:
        linhas.append({"Indicador": "Taxa de comparecimento", "Resultado": m["taxa_comparecimento"]})

    linhas.extend([
        {"Indicador": "Duração prevista", "Resultado": m["duracao_prevista_seg"] / 86400.0},
        {"Indicador": "Duração realizada", "Resultado": m["duracao_realizada_seg"] / 86400.0},
        {"Indicador": "Tempo médio de participação", "Resultado": m["tempo_medio_seg"] / 86400.0},
        {"Indicador": "Taxa média de retenção", "Resultado": m["taxa_retencao"]},
        {"Indicador": "Participações com Câmera", "Resultado": m["pct_camera"]},
        {"Indicador": "Participações com Microfone", "Resultado": m["pct_microfone"]},
        {"Indicador": "Total de mãos levantadas", "Resultado": m["total_maos"]},
        {"Indicador": "Total de reações", "Resultado": m["total_reacoes"]},
    ])
    return pd.DataFrame(linhas)


def criar_aba_custos_palestra(
    df_participantes: pd.DataFrame,
    tem_convidados: bool,
    duracao_prevista_horas: float,
    duracao_realizada_seg: int,
    config: Optional[Dict[str, Any]] = None,
) -> Optional[pd.DataFrame]:
    """Cria a aba 'Custos' para Palestra (retorna None quando custo_total <= 0)."""
    custo_total = _extrair_custo_total_config(config)
    if custo_total <= 0:
        return None

    m = _calcular_metricas_palestra(
        df_participantes=df_participantes,
        tem_convidados=tem_convidados,
        duracao_prevista_horas=duracao_prevista_horas,
        duracao_realizada_seg=duracao_realizada_seg,
    )

    convidados = m["convidados"]
    totais = m["participantes_totais"]
    horas_previstas = float(duracao_prevista_horas or 0.0)
    horas_realizadas = m["duracao_realizada_seg"] / 3600.0
    horas_media = m["tempo_medio_seg"] / 3600.0

    custo_por_convidado = (custo_total / convidados) if (tem_convidados and convidados > 0) else 0.0
    custo_por_participante = (custo_total / totais) if totais > 0 else 0.0
    custo_por_hora_prev = (custo_total / horas_previstas) if horas_previstas > 0 else 0.0
    if horas_realizadas > 0:
        custo_por_hora_real = custo_total / horas_realizadas
    else:
        custo_por_hora_real = custo_por_hora_prev
    custo_por_hora_media = (custo_total / horas_media) if horas_media > 0 else 0.0

    linhas: List[Dict[str, Any]] = []
    if tem_convidados:
        linhas.append({"Item": "Convidados / inscritos", "Valor": convidados})
    linhas.extend([
        {"Item": "Participantes totais", "Valor": totais},
        {"Item": "Custo total", "Valor": custo_total},
        {"Item": "Duração prevista", "Valor": m["duracao_prevista_seg"] / 86400.0},
        {"Item": "Duração realizada", "Valor": m["duracao_realizada_seg"] / 86400.0},
        {"Item": "Tempo médio de participação", "Valor": m["tempo_medio_seg"] / 86400.0},
    ])
    if tem_convidados:
        linhas.append({"Item": "Custo por convidado", "Valor": custo_por_convidado})
    linhas.extend([
        {"Item": "Custo por participante", "Valor": custo_por_participante},
        {"Item": "Custo por hora prevista", "Valor": custo_por_hora_prev},
        {"Item": "Custo por hora realizada", "Valor": custo_por_hora_real},
        {"Item": "Custo por hora de participação média", "Valor": custo_por_hora_media},
    ])
    return pd.DataFrame(linhas)


def criar_aba_informacoes_palestra(
    config: Optional[Dict[str, Any]] = None,
    tem_convidados: bool = False,
    nome_convidados: str = "",
    tem_servidores: bool = False,
) -> pd.DataFrame:
    """Cria a aba 'Informações da Palestra' com parâmetros e metadados da apuração."""
    cfg = config or {}
    val_h_ini, val_h_fim, _, _ = _resumir_horarios_encontros(cfg)

    palestrante = str(cfg.get("PALESTRANTE", "") or "").strip() or "-"
    observacoes = str(cfg.get("OBSERVACOES", "") or "").strip() or "-"

    linhas = [
        {
            "Item": "Nome da Palestra",
            "Configuração": formatar_valor_configuracao("NOME_DO_CURSO", cfg.get("NOME_DO_CURSO", ""), cfg),
            "Observação": "Título oficial da palestra avaliada neste relatório.",
        },
        {
            "Item": "Palestrante / Observação",
            "Configuração": palestrante if observacoes == "-" else (observacoes if palestrante == "-" else f"{palestrante} — {observacoes}"),
            "Observação": "Palestrante, tema ou observação complementar registrada para o evento.",
        },
        {
            "Item": "Data",
            "Configuração": formatar_valor_configuracao("DATA_INICIO", cfg.get("DATA_INICIO", ""), cfg),
            "Observação": "Data de realização da palestra.",
        },
        {
            "Item": "Duração Prevista",
            "Configuração": formatar_valor_configuracao("CARGA_HORARIA", cfg.get("CARGA_HORARIA", ""), cfg),
            "Observação": "Duração prevista do evento, utilizada no cálculo de % da Duração e retenção.",
        },
        {
            "Item": "Permanência Mínima",
            "Configuração": formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", cfg.get("TEMPO_MINIMO_PRESENCA_MINUTOS", 30), cfg),
            "Observação": "Tempo mínimo de permanência para contabilizar o participante como válido ('Presente').",
        },
        {
            "Item": "Horário de Início",
            "Configuração": val_h_ini,
            "Observação": "Recorte inicial aplicado às atividades da reunião (se informado).",
        },
        {
            "Item": "Horário de Fim",
            "Configuração": val_h_fim,
            "Observação": "Recorte final aplicado às atividades da reunião (se informado).",
        },
        {
            "Item": "Custo Total",
            "Configuração": formatar_valor_configuracao("CUSTO_TOTAL_EM_REAIS", cfg.get("CUSTO_TOTAL_EM_REAIS", 0.0), cfg),
            "Observação": "Investimento total informado para a palestra.",
        },
    ]
    return pd.DataFrame(linhas)
