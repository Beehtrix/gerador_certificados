"""Detecção de alterações em etapas anteriores (relatório e certificados) via assinaturas SHA-256."""

import hashlib
import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from core.app_paths import (
    localizar_modelo_global,
    obter_caminho_curso_json,
    obter_caminho_servidores_global,
    obter_pasta_convidados_curso,
    obter_pasta_presencas_curso,
    obter_pasta_saida_curso,
)
from core.caminhos import caminho_estendido, existe_com_fallback
from core.config import CursoConfig, carregar_curso_json, salvar_curso_json
from core.validator import listar_arquivos_validos


_ROTULOS_COMPONENTES_RELATORIO = {
    "arq": "arquivos de entrada ou horários (Aba 1)",
    "cfg": "dados ou critérios do curso (Aba 2)",
    "srv": "lista global de servidores",
    "jus": "justificativas de faltas (Aba 3)",
}

_ROTULOS_COMPONENTES_CERTIFICADOS = {
    "rel": "relatório de presenças / justificativas (Aba 3)",
    "tpl": "modelo global de certificado (.pptx/.pptm)",
    "crt": "dados de emissão do curso (Aba 2)",
}


def _resolver_raiz_curso(
    diretorio_curso: Path,
    raiz: Optional[Union[str, Path]] = None,
) -> Optional[Path]:
    """Resolve a raiz de dados associada à pasta de um curso."""
    if raiz is not None:
        return Path(raiz)
    candidato = Path(diretorio_curso).parent.parent
    if (candidato / "global").exists():
        return candidato
    return None


def _sha256_arquivo(caminho: Optional[Path]) -> str:
    """Retorna prefixo hexadecimal do SHA-256 dos bytes do arquivo (ou '' se ausente)."""
    if caminho is None or not existe_com_fallback(caminho):
        return ""
    hasher = hashlib.sha256()
    try:
        ctx = open(caminho, "rb")
    except (FileNotFoundError, OSError):
        try:
            ctx = open(caminho_estendido(caminho), "rb")
        except OSError:
            return ""
    with ctx as fp:
        for bloco in iter(lambda: fp.read(65536), b""):
            hasher.update(bloco)
    return hasher.hexdigest()[:16]


def _stat_mtime_ns(caminho: Optional[Path]) -> int:
    """Retorna st_mtime_ns seguro com suporte a caminhos longos no Windows."""
    if caminho is None or not existe_com_fallback(caminho):
        return 0
    try:
        return int(caminho.stat().st_mtime_ns)
    except OSError:
        try:
            return int(Path(caminho_estendido(caminho)).stat().st_mtime_ns)
        except OSError:
            return 0


def _hash_payload_json(dados: Any) -> str:
    """Calcula digest determinístico curto de uma estrutura JSON-serializável."""
    bruto = json.dumps(dados, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(bruto).hexdigest()[:16]


def _formatar_assinatura(componentes: Dict[str, str]) -> str:
    """Serializa componentes em string compacta versionada (ex.: v1|arq=...|cfg=...)."""
    partes = ["v1"] + [f"{k}={v}" for k, v in componentes.items()]
    return "|".join(partes)


def _parse_assinatura_componentes(assinatura: str) -> Dict[str, str]:
    """Extrai o mapa de componentes de uma assinatura salva; vazio se ausente/legada."""
    texto = str(assinatura or "").strip()
    if not texto.startswith("v1|"):
        return {}
    resultado: Dict[str, str] = {}
    for trecho in texto.split("|")[1:]:
        if "=" not in trecho:
            continue
        chave, valor = trecho.split("=", 1)
        resultado[chave] = valor
    return resultado


def _carregar_cfg_ou_informado(diretorio_curso: Path, config: Optional[CursoConfig]) -> CursoConfig:
    if config is not None:
        return config
    caminho_json = obter_caminho_curso_json(diretorio_curso)
    if existe_com_fallback(caminho_json):
        return carregar_curso_json(caminho_json)
    return CursoConfig()


def _calcular_componentes_relatorio(
    diretorio_curso: Path,
    config: CursoConfig,
    raiz: Optional[Union[str, Path]] = None,
) -> Dict[str, str]:
    """Calcula os hashes por grupo de dependências do Relatório de Presenças."""
    curso_path = Path(diretorio_curso)
    pasta_conv = obter_pasta_convidados_curso(curso_path)
    pasta_pres = obter_pasta_presencas_curso(curso_path)

    arqs_conv = [
        [p.name, _sha256_arquivo(p)]
        for p in sorted(listar_arquivos_validos(pasta_conv, (".csv",)), key=lambda item: item.name.lower())
    ]
    arqs_pres = [
        [p.name, _sha256_arquivo(p)]
        for p in sorted(listar_arquivos_validos(pasta_pres, (".csv", ".tsv", ".txt")), key=lambda item: item.name.lower())
    ]
    encontros = [
        [
            e.arquivo,
            str(e.data_detectada or "").strip(),
            str(e.horario_inicio or "").strip(),
            str(e.horario_fim or "").strip(),
        ]
        for e in (config.encontros or [])
    ]

    raiz_alvo = _resolver_raiz_curso(curso_path, raiz)
    arq_serv = obter_caminho_servidores_global(raiz_alvo) if raiz_alvo is not None else None
    serv_payload = _sha256_arquivo(arq_serv) if (arq_serv is not None and existe_com_fallback(arq_serv)) else "NONE"

    if config.eh_palestra:
        justs = []
        cfg_payload = {
            "tipo_evento": config.tipo_evento,
            "nome_do_curso": str(config.nome_do_curso or "").strip(),
            "palestrante": str(config.palestrante or "").strip(),
            "observacoes": str(config.observacoes or "").strip(),
            "carga_horaria": round(float(config.carga_horaria or 0.0), 4),
            "custo_total_em_reais": round(float(config.custo_total_em_reais or 0.0), 2),
            "data_inicio": str(config.data_inicio or "").strip(),
            "tempo_minimo_presenca_minutos": int(config.tempo_minimo_presenca_minutos),
            "ignorar_emails": [str(e).strip().lower() for e in (config.ignorar_emails or []) if str(e).strip()],
        }
    else:
        justs = sorted(
            [
                j.arquivo_encontro.strip(),
                j.email.strip().lower(),
                j.nome.strip().upper(),
                int(j.tempo_abonado_segundos),
                j.motivo.strip(),
            ]
            for j in (config.justificativas or [])
        )

        cfg_payload = {
            "nome_do_curso": str(config.nome_do_curso or "").strip(),
            "carga_horaria": round(float(config.carga_horaria or 0.0), 4),
            "custo_total_em_reais": round(float(config.custo_total_em_reais or 0.0), 2),
            "data_inicio": str(config.data_inicio or "").strip(),
            "data_fim": str(config.data_fim or "").strip(),
            "local_emissao": str(config.local_emissao or "").strip(),
            "data_emissao": str(config.data_emissao or "").strip(),
            "percentual_minimo_carga": round(float(config.percentual_minimo_carga or 0.0), 4),
            "percentual_minimo_encontros": round(float(config.percentual_minimo_encontros or 0.0), 4),
            "tempo_minimo_presenca_minutos": int(config.tempo_minimo_presenca_minutos),
            "ignorar_emails": [str(e).strip().lower() for e in (config.ignorar_emails or []) if str(e).strip()],
        }

    return {
        "arq": _hash_payload_json({"conv": arqs_conv, "pres": arqs_pres, "enc": encontros}),
        "cfg": _hash_payload_json(cfg_payload),
        "srv": _hash_payload_json(serv_payload),
        "jus": _hash_payload_json(justs),
    }


def _calcular_componentes_certificados(
    diretorio_curso: Path,
    config: CursoConfig,
    raiz: Optional[Union[str, Path]] = None,
) -> Dict[str, str]:
    """Calcula os hashes por grupo de dependências da emissão de Certificados."""
    curso_path = Path(diretorio_curso)
    pasta_rel = obter_pasta_saida_curso(curso_path) / "relatorio_presencas"
    rels = listar_arquivos_validos(pasta_rel, (".xlsx",))
    caminho_rel = rels[0] if rels else None

    raiz_alvo = _resolver_raiz_curso(curso_path, raiz)
    modelo_ppt = localizar_modelo_global(raiz_alvo) if raiz_alvo is not None else None

    rel_payload = [caminho_rel.name, _sha256_arquivo(caminho_rel)] if caminho_rel is not None else "NONE"
    tpl_payload = [modelo_ppt.name, _sha256_arquivo(modelo_ppt)] if modelo_ppt is not None else "NONE"
    crt_payload = {
        "nome_do_curso": str(config.nome_do_curso or "").strip(),
        "carga_horaria": round(float(config.carga_horaria or 0.0), 4),
        "data_inicio": str(config.data_inicio or "").strip(),
        "data_fim": str(config.data_fim or "").strip(),
        "data_emissao": str(config.data_emissao or "").strip(),
        "local_emissao": str(config.local_emissao or "").strip(),
    }

    return {
        "rel": _hash_payload_json(rel_payload),
        "tpl": _hash_payload_json(tpl_payload),
        "crt": _hash_payload_json(crt_payload),
    }


def calcular_assinatura_relatorio(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
) -> str:
    """Retorna a assinatura determinística das entradas atuais do relatório Excel."""
    cfg = _carregar_cfg_ou_informado(Path(diretorio_curso), config)
    return _formatar_assinatura(_calcular_componentes_relatorio(Path(diretorio_curso), cfg, raiz=raiz))


def calcular_assinatura_certificados(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
) -> str:
    """Retorna a assinatura determinística das entradas atuais da geração de certificados."""
    cfg = _carregar_cfg_ou_informado(Path(diretorio_curso), config)
    return _formatar_assinatura(_calcular_componentes_certificados(Path(diretorio_curso), cfg, raiz=raiz))


def registrar_geracao_relatorio(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
) -> CursoConfig:
    """Grava no curso.json a assinatura das entradas usadas na geração do relatório atual."""
    curso_path = Path(diretorio_curso)
    caminho_json = obter_caminho_curso_json(curso_path)
    cfg = carregar_curso_json(caminho_json) if existe_com_fallback(caminho_json) else _carregar_cfg_ou_informado(curso_path, config)
    cfg.assinatura_relatorio = calcular_assinatura_relatorio(curso_path, cfg, raiz=raiz)
    salvar_curso_json(caminho_json, cfg)
    return cfg


def registrar_geracao_certificados(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
) -> CursoConfig:
    """Grava no curso.json a assinatura das entradas usadas na emissão dos certificados."""
    curso_path = Path(diretorio_curso)
    caminho_json = obter_caminho_curso_json(curso_path)
    cfg = carregar_curso_json(caminho_json) if existe_com_fallback(caminho_json) else _carregar_cfg_ou_informado(curso_path, config)
    cfg.assinatura_certificados = calcular_assinatura_certificados(curso_path, cfg, raiz=raiz)
    salvar_curso_json(caminho_json, cfg)
    return cfg


def _juntar_motivos(motivos: List[str]) -> str:
    vistos: List[str] = []
    for item in motivos:
        if item and item not in vistos:
            vistos.append(item)
    if not vistos:
        return ""
    if len(vistos) == 1:
        return vistos[0]
    return ", ".join(vistos[:-1]) + " e " + vistos[-1]


def verificar_desatualizacao_relatorio(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
    qtd_colunas_encontros_relatorio: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Indica se o relatório Excel gerado está desatualizado frente a alterações em
    etapas anteriores (arquivos de entrada, horários, critérios ou servidores).
    """
    curso_path = Path(diretorio_curso)
    cfg = _carregar_cfg_ou_informado(curso_path, config)
    pasta_rel = obter_pasta_saida_curso(curso_path) / "relatorio_presencas"
    rels = listar_arquivos_validos(pasta_rel, (".xlsx",))
    if not rels:
        return {"tem_relatorio": False, "desatualizado": False, "motivos": [], "mensagem": ""}

    caminho_rel = rels[0]
    motivos: List[str] = []
    colunas_divergem = (
        qtd_colunas_encontros_relatorio is not None
        and int(qtd_colunas_encontros_relatorio) != len(cfg.encontros)
    )
    if colunas_divergem:
        motivos.append("listas de presença adicionadas ou removidas (Aba 1)")

    comp_salvos = _parse_assinatura_componentes(cfg.assinatura_relatorio)
    if comp_salvos:
        comp_atuais = _calcular_componentes_relatorio(curso_path, cfg, raiz=raiz)
        for chave, rotulo in _ROTULOS_COMPONENTES_RELATORIO.items():
            if comp_salvos.get(chave) != comp_atuais.get(chave):
                if chave == "arq" and colunas_divergem:
                    continue
                if chave == "cfg" and cfg.eh_palestra:
                    motivos.append("dados ou critérios da palestra (Aba 2)")
                else:
                    motivos.append(rotulo)
        desatualizado = bool(motivos) or (cfg.assinatura_relatorio != _formatar_assinatura(comp_atuais))
    else:
        # Cursos legados sem assinatura salva ainda detectam modificações posteriores ao .xlsx
        rel_mtime = _stat_mtime_ns(caminho_rel)
        if rel_mtime > 0:
            pasta_conv = obter_pasta_convidados_curso(curso_path)
            pasta_pres = obter_pasta_presencas_curso(curso_path)
            arqs_entrada = listar_arquivos_validos(pasta_conv, (".csv",)) + listar_arquivos_validos(
                pasta_pres, (".csv", ".tsv", ".txt")
            )
            if any(_stat_mtime_ns(p) > rel_mtime for p in arqs_entrada) and not colunas_divergem:
                motivos.append("arquivos de entrada (Aba 1)")
            raiz_alvo = _resolver_raiz_curso(curso_path, raiz)
            arq_serv = obter_caminho_servidores_global(raiz_alvo) if raiz_alvo is not None else None
            if arq_serv is not None and _stat_mtime_ns(arq_serv) > rel_mtime:
                motivos.append(_ROTULOS_COMPONENTES_RELATORIO["srv"])
            if _stat_mtime_ns(obter_caminho_curso_json(curso_path)) > rel_mtime:
                motivos.append("dados, critérios ou horários do curso")
        desatualizado = bool(motivos)

    if not desatualizado:
        return {"tem_relatorio": True, "desatualizado": False, "motivos": [], "mensagem": ""}

    resumo_motivos = _juntar_motivos(motivos) or "etapas anteriores"
    mensagem = (
        f"Alterações detectadas em {resumo_motivos}. "
        "Gere o relatório novamente para atualizar a apuração e a planilha Excel."
    )
    return {"tem_relatorio": True, "desatualizado": True, "motivos": motivos, "mensagem": mensagem}


def verificar_desatualizacao_certificados(
    diretorio_curso: Path,
    config: Optional[CursoConfig] = None,
    raiz: Optional[Union[str, Path]] = None,
    qtd_colunas_encontros_relatorio: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Indica se os certificados já gerados estão desatualizados frente a alterações no
    relatório, nos dados/critérios do curso, nos arquivos de entrada ou no modelo global.
    """
    curso_path = Path(diretorio_curso)
    cfg = _carregar_cfg_ou_informado(curso_path, config)
    pasta_saida = obter_pasta_saida_curso(curso_path)

    pdfs_ind = listar_arquivos_validos(pasta_saida / "certificados_pdf", (".pdf",))
    pdfs_junto = listar_arquivos_validos(pasta_saida / "certificados_juntos_pdf", (".pdf",))
    ppts_junto = listar_arquivos_validos(pasta_saida / "certificados_juntos_ppt", (".pptx", ".pptm"))
    saidas_certs = pdfs_ind + pdfs_junto + ppts_junto

    if not saidas_certs:
        return {
            "tem_certificados": False,
            "desatualizado": False,
            "relatorio_desatualizado": False,
            "motivos": [],
            "mensagem": "",
        }

    status_rel = verificar_desatualizacao_relatorio(
        curso_path,
        config=cfg,
        raiz=raiz,
        qtd_colunas_encontros_relatorio=qtd_colunas_encontros_relatorio,
    )
    motivos: List[str] = list(status_rel["motivos"])
    relatorio_stale = bool(status_rel["desatualizado"]) or not status_rel["tem_relatorio"]
    if not status_rel["tem_relatorio"]:
        motivos.append("relatório de presenças ausente ou removido (Aba 3)")

    comp_salvos = _parse_assinatura_componentes(cfg.assinatura_certificados)
    certs_mudaram = False
    if comp_salvos:
        comp_atuais = _calcular_componentes_certificados(curso_path, cfg, raiz=raiz)
        for chave, rotulo in _ROTULOS_COMPONENTES_CERTIFICADOS.items():
            if comp_salvos.get(chave) != comp_atuais.get(chave):
                if chave == "crt" and _ROTULOS_COMPONENTES_RELATORIO["cfg"] in motivos:
                    continue
                if chave == "rel" and not status_rel["tem_relatorio"]:
                    continue
                motivos.append(rotulo)
        certs_mudaram = (cfg.assinatura_certificados != _formatar_assinatura(comp_atuais))
    else:
        mtimes_certs = [_stat_mtime_ns(p) for p in saidas_certs if _stat_mtime_ns(p) > 0]
        cert_mtime = min(mtimes_certs) if mtimes_certs else 0
        if cert_mtime > 0:
            rels = listar_arquivos_validos(pasta_saida / "relatorio_presencas", (".xlsx",))
            if rels and _stat_mtime_ns(rels[0]) > cert_mtime:
                motivos.append(_ROTULOS_COMPONENTES_CERTIFICADOS["rel"])
                certs_mudaram = True
            raiz_alvo = _resolver_raiz_curso(curso_path, raiz)
            modelo_ppt = localizar_modelo_global(raiz_alvo) if raiz_alvo is not None else None
            if modelo_ppt is not None and _stat_mtime_ns(modelo_ppt) > cert_mtime:
                motivos.append(_ROTULOS_COMPONENTES_CERTIFICADOS["tpl"])
                certs_mudaram = True

    desatualizado = relatorio_stale or certs_mudaram or bool(motivos)
    if not desatualizado:
        return {
            "tem_certificados": True,
            "desatualizado": False,
            "relatorio_desatualizado": False,
            "motivos": [],
            "mensagem": "",
        }

    resumo_motivos = _juntar_motivos(motivos) or "etapas anteriores"
    if relatorio_stale:
        mensagem = (
            f"Alterações detectadas em {resumo_motivos}. "
            "Gere o relatório novamente na Aba 3 e depois clique em 'Gerar Certificados' para aplicar as alterações."
        )
    else:
        mensagem = (
            f"Alterações detectadas em {resumo_motivos}. "
            "Clique em 'Gerar Certificados' para gerar os certificados novamente e aplicar as alterações."
        )

    return {
        "tem_certificados": True,
        "desatualizado": True,
        "relatorio_desatualizado": relatorio_stale,
        "motivos": motivos,
        "mensagem": mensagem,
    }
