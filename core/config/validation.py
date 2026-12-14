"""
Validação das regras de negócio de configuração do curso.
"""

from dataclasses import asdict
from datetime import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from core.config.models import (
    DEFAULT_ASSUNTO_EMAIL,
    DEFAULT_LOCAL_EMISSAO,
    TIPO_EVENTO_CURSO,
    TIPO_EVENTO_PALESTRA,
    TIPOS_EVENTO_VALIDOS,
    ConfigValidationError,
    CursoConfig,
    EncontroConfig,
    JustificativaConfig,
    carregar_curso_json,
)
from core.config.parsers import (
    format_time_str,
    normalizar_lista_emails,
    parse_custo,
    parse_date,
    parse_percentage,
    parse_time,
)


def _extrair_valor_chave(dados: Dict[str, Any], *chaves: str, padrao: Any = None) -> Any:
    for c in chaves:
        if c in dados and dados[c] is not None:
            return dados[c]
    return padrao


def _parse_horario_opcional(
    valor_str: str,
    rotulo: str,
    erros: List[str],
    nome_encontro: str = "",
) -> Tuple[Optional[time], str]:
    """Faz parse de um horário opcional, registrando erro contextualizado se inválido."""
    if not valor_str:
        return None, ""
    try:
        tm = parse_time(valor_str)
        return tm, format_time_str(tm)
    except Exception as e:
        if nome_encontro:
            erros.append(f"[ERRO] Encontro '{nome_encontro}': '{rotulo}' inválido ({e}).")
            return None, ""
        erros.append(f"[ERRO] '{rotulo}' inválido ('{valor_str}'): {e}")
        return None, valor_str


def _validar_identificacao_e_financeiro(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    nome_curso = str(_extrair_valor_chave(raw, "nome_do_curso", "NOME_DO_CURSO", padrao="")).strip()
    if not nome_curso:
        erros.append("[ERRO] O campo 'Nome do curso' é obrigatório.")
    config["NOME_DO_CURSO"] = nome_curso

    carga_raw = _extrair_valor_chave(raw, "carga_horaria", "CARGA_HORARIA", padrao="")
    if carga_raw is None or str(carga_raw).strip() == "":
        erros.append("[ERRO] O campo 'Carga horária' é obrigatório.")
    else:
        try:
            carga = float(str(carga_raw).replace(",", "."))
            if carga <= 0:
                erros.append(f"[ERRO] 'Carga horária' deve ser maior que zero (recebido: {carga_raw}).")
            config["CARGA_HORARIA"] = int(carga) if carga.is_integer() else carga
        except ValueError:
            erros.append(f"[ERRO] 'Carga horária' deve ser um número válido (ex: 16 ou 20), recebido: '{carga_raw}'.")

    custo_raw = _extrair_valor_chave(raw, "custo_total_em_reais", "CUSTO_TOTAL_EM_REAIS", padrao=0.0)
    try:
        val_custo = parse_custo(custo_raw)
        if val_custo < 0:
            erros.append("[ERRO] 'Custo total em reais' não pode ser negativo.")
        config["CUSTO_TOTAL_EM_REAIS"] = val_custo
    except ValueError:
        erros.append(f"[ERRO] 'Custo total em reais' deve ser um número válido, recebido: '{custo_raw}'.")


def _validar_datas_e_emissao(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    data_inicio_str = str(_extrair_valor_chave(raw, "data_inicio", "DATA_INICIO", padrao="")).strip()
    dt_inicio = None
    if not data_inicio_str:
        erros.append("[ERRO] O campo 'Data de início' é obrigatório no formato DD/MM/AAAA.")
    else:
        try:
            dt_inicio = parse_date(data_inicio_str)
            config["DATA_INICIO"] = data_inicio_str
            config["DT_INICIO"] = dt_inicio
        except Exception:
            erros.append(f"[ERRO] 'Data de início' inválida: '{data_inicio_str}'. Use DD/MM/AAAA.")

    data_fim_str = str(_extrair_valor_chave(raw, "data_fim", "DATA_FIM", padrao="")).strip()
    if data_fim_str:
        try:
            dt_fim = parse_date(data_fim_str)
            config["DATA_FIM"] = data_fim_str
            config["DT_FIM"] = dt_fim
            if dt_inicio and dt_fim < dt_inicio:
                erros.append(
                    f"[ERRO] 'Data de término' ({data_fim_str}) não pode ser anterior a 'Data de início' ({data_inicio_str})."
                )
        except Exception:
            erros.append(f"[ERRO] 'Data de término' inválida: '{data_fim_str}'. Use DD/MM/AAAA ou deixe em branco.")
    else:
        config["DATA_FIM"] = ""
        config["DT_FIM"] = None

    local_emissao = str(_extrair_valor_chave(raw, "local_emissao", "LOCAL_EMISSAO", padrao=DEFAULT_LOCAL_EMISSAO)).strip()
    config["LOCAL_EMISSAO"] = local_emissao or DEFAULT_LOCAL_EMISSAO

    data_emissao_str = str(_extrair_valor_chave(raw, "data_emissao", "DATA_EMISSAO", padrao="")).strip()
    if not data_emissao_str:
        erros.append("[ERRO] O campo 'Data de emissão' é obrigatório no formato DD/MM/AAAA.")
    else:
        try:
            config["DATA_EMISSAO"] = data_emissao_str
            config["DT_EMISSAO"] = parse_date(data_emissao_str)
        except Exception:
            erros.append(f"[ERRO] 'Data de emissão' inválida: '{data_emissao_str}'. Use DD/MM/AAAA.")


def _validar_criterios_aprovacao(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    pct_carga_raw = _extrair_valor_chave(raw, "percentual_minimo_carga", "PERCENTUAL_MINIMO_CARGA", padrao=0.75)
    try:
        config["PERCENTUAL_MINIMO_CARGA"] = parse_percentage(pct_carga_raw)
    except Exception as e:
        erros.append(f"[ERRO] 'Percentual mínimo de carga': {e}")

    pct_enc_raw = _extrair_valor_chave(raw, "percentual_minimo_encontros", "PERCENTUAL_MINIMO_ENCONTROS", padrao=0.75)
    try:
        config["PERCENTUAL_MINIMO_ENCONTROS"] = parse_percentage(pct_enc_raw)
    except Exception as e:
        erros.append(f"[ERRO] 'Percentual mínimo de encontros': {e}")

    tempo_min_raw = _extrair_valor_chave(raw, "tempo_minimo_presenca_minutos", "TEMPO_MINIMO_PRESENCA_MINUTOS", padrao=30)
    try:
        tempo_min = int(tempo_min_raw)
        if tempo_min < 0:
            erros.append("[ERRO] 'Tempo mínimo de presença (minutos)' não pode ser negativo.")
        config["TEMPO_MINIMO_PRESENCA_MINUTOS"] = tempo_min
    except (ValueError, TypeError):
        erros.append(f"[ERRO] 'Tempo mínimo de presença (minutos)' deve ser inteiro, recebido: '{tempo_min_raw}'.")


def _validar_horarios_e_encontros(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    h_ini_str = str(_extrair_valor_chave(raw, "horario_inicio", "HORARIO_INICIO", padrao="")).strip()
    h_fim_str = str(_extrair_valor_chave(raw, "horario_fim", "HORARIO_FIM", padrao="")).strip()

    tm_ini, fmt_ini = _parse_horario_opcional(h_ini_str, "Horário de início", erros)
    config["HORARIO_INICIO"] = fmt_ini
    config["TM_INICIO"] = tm_ini

    tm_fim, fmt_fim = _parse_horario_opcional(h_fim_str, "Horário de fim", erros)
    config["HORARIO_FIM"] = fmt_fim
    config["TM_FIM"] = tm_fim

    if tm_ini and tm_fim and tm_fim <= tm_ini:
        erros.append(
            f"[ERRO] 'Horário de fim' ({format_time_str(tm_fim)}) deve ser posterior a 'Horário de início' ({format_time_str(tm_ini)})."
        )

    encontros_validados: List[Dict[str, Any]] = []
    for enc in raw.get("encontros") or []:
        enc_obj = enc if isinstance(enc, EncontroConfig) else EncontroConfig.from_dict(enc)
        e_ini_tm, e_ini_fmt = _parse_horario_opcional(
            enc_obj.horario_inicio, "Horário de início", erros, nome_encontro=enc_obj.arquivo
        )
        e_fim_tm, e_fim_fmt = _parse_horario_opcional(
            enc_obj.horario_fim, "Horário de fim", erros, nome_encontro=enc_obj.arquivo
        )
        if e_ini_tm and e_fim_tm and e_fim_tm <= e_ini_tm:
            erros.append(
                f"[ERRO] Encontro '{enc_obj.arquivo}': 'Horário de fim' ({e_fim_fmt}) deve ser posterior ao início ({e_ini_fmt})."
            )
        encontros_validados.append({
            "arquivo": enc_obj.arquivo,
            "data_detectada": enc_obj.data_detectada,
            "tempo_medio_segundos": enc_obj.tempo_medio_segundos,
            "duracao_segundos": enc_obj.duracao_segundos,
            "horario_inicio": e_ini_fmt,
            "horario_fim": e_fim_fmt,
        })

    config["ENCONTROS"] = encontros_validados


def _validar_justificativas_e_email(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    justificativas_norm: List[Dict[str, Any]] = []
    for just in raw.get("justificativas") or []:
        j_obj = just if isinstance(just, JustificativaConfig) else JustificativaConfig.from_dict(just)
        justificativas_norm.append(asdict(j_obj))
    config["JUSTIFICATIVAS"] = justificativas_norm

    config["IGNORAR_EMAILS"] = normalizar_lista_emails(
        _extrair_valor_chave(raw, "ignorar_emails", "IGNORAR_EMAILS", padrao=[])
    )
    assunto = str(_extrair_valor_chave(raw, "assunto_email", "ASSUNTO_EMAIL", padrao=DEFAULT_ASSUNTO_EMAIL)).strip()
    config["ASSUNTO_EMAIL"] = assunto or DEFAULT_ASSUNTO_EMAIL

    corpo = str(_extrair_valor_chave(raw, "corpo_email", "CORPO_EMAIL", padrao="")).strip()
    if not corpo:
        erros.append("[ERRO] O corpo do e-mail não pode estar vazio.")
    config["CORPO_EMAIL"] = corpo


def _validar_palestra_config(
    raw: Dict[str, Any],
    config: Dict[str, Any],
    erros: List[str],
) -> None:
    """Valida regras simplificadas de uma Palestra (sem campos de certificação)."""
    nome_palestra = str(_extrair_valor_chave(raw, "nome_do_curso", "NOME_DO_CURSO", padrao="")).strip()
    if not nome_palestra:
        erros.append("[ERRO] O campo 'Nome da palestra' é obrigatório.")
    config["NOME_DO_CURSO"] = nome_palestra

    carga_raw = _extrair_valor_chave(raw, "carga_horaria", "CARGA_HORARIA", padrao="")
    if carga_raw is None or str(carga_raw).strip() == "":
        erros.append("[ERRO] O campo 'Duração prevista (horas)' é obrigatório.")
    else:
        try:
            carga = float(str(carga_raw).replace(",", "."))
            if carga <= 0:
                erros.append(f"[ERRO] 'Duração prevista (horas)' deve ser maior que zero (recebido: {carga_raw}).")
            config["CARGA_HORARIA"] = int(carga) if carga.is_integer() else carga
        except ValueError:
            erros.append(f"[ERRO] 'Duração prevista (horas)' deve ser um número válido (ex: 1.5 ou 2), recebido: '{carga_raw}'.")

    custo_raw = _extrair_valor_chave(raw, "custo_total_em_reais", "CUSTO_TOTAL_EM_REAIS", padrao=0.0)
    try:
        val_custo = parse_custo(custo_raw)
        if val_custo < 0:
            erros.append("[ERRO] 'Custo total em reais' não pode ser negativo.")
        config["CUSTO_TOTAL_EM_REAIS"] = val_custo
    except ValueError:
        erros.append(f"[ERRO] 'Custo total em reais' deve ser um número válido, recebido: '{custo_raw}'.")

    data_str = str(_extrair_valor_chave(raw, "data_inicio", "DATA_INICIO", padrao="")).strip()
    if not data_str:
        erros.append("[ERRO] O campo 'Data da palestra' é obrigatório no formato DD/MM/AAAA.")
    else:
        try:
            dt_palestra = parse_date(data_str)
            config["DATA_INICIO"] = data_str
            config["DT_INICIO"] = dt_palestra
            config["DATA_FIM"] = data_str
            config["DT_FIM"] = dt_palestra
        except Exception:
            erros.append(f"[ERRO] 'Data da palestra' inválida: '{data_str}'. Use DD/MM/AAAA.")

    config["LOCAL_EMISSAO"] = ""
    config["DATA_EMISSAO"] = ""
    config["DT_EMISSAO"] = None
    config["PERCENTUAL_MINIMO_CARGA"] = 0.0
    config["PERCENTUAL_MINIMO_ENCONTROS"] = 0.0

    tempo_min_raw = _extrair_valor_chave(raw, "tempo_minimo_presenca_minutos", "TEMPO_MINIMO_PRESENCA_MINUTOS", padrao=30)
    try:
        tempo_min = int(tempo_min_raw)
        if tempo_min < 0:
            erros.append("[ERRO] 'Permanência mínima (minutos)' não pode ser negativo.")
        config["TEMPO_MINIMO_PRESENCA_MINUTOS"] = tempo_min
    except (ValueError, TypeError):
        erros.append(f"[ERRO] 'Permanência mínima (minutos)' deve ser inteiro, recebido: '{tempo_min_raw}'.")

    _validar_horarios_e_encontros(raw, config, erros)
    config["JUSTIFICATIVAS"] = []
    config["IGNORAR_EMAILS"] = normalizar_lista_emails(
        _extrair_valor_chave(raw, "ignorar_emails", "IGNORAR_EMAILS", padrao=[])
    )
    config["ASSUNTO_EMAIL"] = ""
    config["CORPO_EMAIL"] = ""


def validar_curso_config(config_input: Union[CursoConfig, Dict[str, Any]]) -> Dict[str, Any]:
    """
    Valida regras de negócio de um CursoConfig (ou dicionário equivalente).
    Retorna dicionário normalizado em MAIÚSCULAS consumido pelos módulos de
    relatório, certificados e e-mails, ou levanta ConfigValidationError.
    """
    raw = config_input.to_dict() if isinstance(config_input, CursoConfig) else dict(config_input)
    erros: List[str] = []
    config: Dict[str, Any] = {}

    tipo_raw = str(_extrair_valor_chave(raw, "tipo_evento", "TIPO_EVENTO", padrao=TIPO_EVENTO_CURSO)).strip().lower()
    tipo_evento = tipo_raw if tipo_raw in TIPOS_EVENTO_VALIDOS else TIPO_EVENTO_CURSO
    config["TIPO_EVENTO"] = tipo_evento
    config["PALESTRANTE"] = str(_extrair_valor_chave(raw, "palestrante", "PALESTRANTE", padrao="")).strip()
    config["OBSERVACOES"] = str(_extrair_valor_chave(raw, "observacoes", "OBSERVACOES", padrao="")).strip()

    if tipo_evento == TIPO_EVENTO_PALESTRA:
        _validar_palestra_config(raw, config, erros)
    else:
        _validar_identificacao_e_financeiro(raw, config, erros)
        _validar_datas_e_emissao(raw, config, erros)
        _validar_criterios_aprovacao(raw, config, erros)
        _validar_horarios_e_encontros(raw, config, erros)
        _validar_justificativas_e_email(raw, config, erros)

    if erros:
        raise ConfigValidationError(erros)
    return config


def obter_configuracao(diretorio_curso: Path) -> Dict[str, Any]:
    """Carrega e valida as configurações do arquivo curso.json de um curso."""
    caminho_json = Path(diretorio_curso) / "curso.json"
    cfg = carregar_curso_json(caminho_json)
    return validar_curso_config(cfg)
