"""Importação de listas, pré-leitura de resumos para autopreenchimento e horários dos encontros."""

from dataclasses import dataclass, field
from itertools import count
from pathlib import Path
from typing import List, Optional, Union

from core.app_paths import (
    garantir_estrutura_curso,
    garantir_estrutura_palestra,
    obter_caminho_curso_json,
    obter_pasta_convidados_curso,
    obter_pasta_presencas_curso,
)
from core.caminhos import (
    caminho_estendido_path,
    copiar_arquivo_com_fallback,
    existe_com_fallback,
    sanitizar_nome_arquivo,
)
from core.config import (
    CursoConfig,
    EncontroConfig,
    carregar_curso_json,
    format_time_str,
    parse_time,
    salvar_curso_json,
)
from core.cursos_repo.assinaturas import _sha256_arquivo
from core.cursos_repo.repositorio import _limpar_arquivo
from core.validator import listar_arquivos_validos


def extrair_metadados_resumo_presenca(arquivo: Path) -> EncontroConfig:
    """
    Lê rapidamente a Seção '1. Resumo' de uma lista de presença do Teams
    para pré-preenchimento de data, tempo médio e horários de início/término.
    """
    from core.presenca import extrair_datetime_resumo, ler_resumo_reuniao

    resumo = ler_resumo_reuniao(arquivo)
    data_str = resumo.get("data", "") or ""
    horario_inicio = resumo.get("horario_inicio", "") or ""
    horario_fim = resumo.get("horario_fim", "") or ""
    if horario_inicio and horario_fim:
        try:
            if parse_time(horario_fim) <= parse_time(horario_inicio):
                horario_fim = ""
        except Exception:
            horario_fim = ""

    hora_ini_raw = resumo.get("hora_inicio_raw", "") or ""
    if not data_str and hora_ini_raw:
        dt_ini = extrair_datetime_resumo(hora_ini_raw)
        if dt_ini is not None:
            data_str = dt_ini.strftime("%d/%m/%Y")

    return EncontroConfig(
        arquivo=arquivo.name,
        data_detectada=data_str,
        tempo_medio_segundos=int(resumo.get("tempo_medio_segundos", 0) or 0),
        duracao_segundos=int(resumo.get("duracao_segundos", 0) or 0),
        horario_inicio=horario_inicio,
        horario_fim=horario_fim,
    )


def _segundos_para_horas_arredondadas(total_segundos: int) -> float:
    if total_segundos <= 0:
        return 0.0
    horas = round(total_segundos / 3600.0, 2)
    return int(horas) if horas.is_integer() else horas


def sincronizar_encontros_e_autopreencher(
    diretorio_curso: Path,
    forcar_recalculo: bool = False,
) -> CursoConfig:
    """
    Reconcilia os arquivos em entrada/presencas/ com curso.json em ordem cronológica,
    pré-preenchendo carga horária, datas e horários de início/fim a partir do '1. Resumo'.
    """
    from core.presenca import ordenar_arquivos_presenca

    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    pasta_pres = obter_pasta_presencas_curso(diretorio_curso)

    arquivos = listar_arquivos_validos(pasta_pres, (".csv", ".tsv", ".txt"))
    arquivos_ordenados = ordenar_arquivos_presenca(arquivos) if arquivos else []

    existentes_por_arq = {e.arquivo: e for e in cfg.encontros}
    novos_encontros: List[EncontroConfig] = []

    for arq in arquivos_ordenados:
        meta = extrair_metadados_resumo_presenca(arq)
        anterior = existentes_por_arq.get(arq.name)
        if anterior is not None and not forcar_recalculo:
            if anterior.horario_inicio:
                meta.horario_inicio = anterior.horario_inicio
            if anterior.horario_fim:
                meta.horario_fim = anterior.horario_fim
        novos_encontros.append(meta)

    cfg.encontros = novos_encontros

    if forcar_recalculo:
        cfg.campos_editados_manualmente = []

    editados = set(cfg.campos_editados_manualmente)

    if novos_encontros:
        if cfg.eh_palestra:
            enc_p = novos_encontros[0]
            dur_base = enc_p.duracao_segundos if enc_p.duracao_segundos > 0 else enc_p.tempo_medio_segundos
            if "carga_horaria" not in editados and dur_base > 0:
                cfg.carga_horaria = _segundos_para_horas_arredondadas(dur_base)

            datas_validas = [e.data_detectada for e in novos_encontros if e.data_detectada]
            if datas_validas and "data_inicio" not in editados:
                cfg.data_inicio = datas_validas[0]
                cfg.data_fim = datas_validas[0]
                cfg.data_emissao = ""
        else:
            total_medio_seg = sum(e.tempo_medio_segundos for e in novos_encontros)
            if "carga_horaria" not in editados and total_medio_seg > 0:
                cfg.carga_horaria = _segundos_para_horas_arredondadas(total_medio_seg)

            datas_validas = [e.data_detectada for e in novos_encontros if e.data_detectada]
            if datas_validas:
                if "data_inicio" not in editados:
                    cfg.data_inicio = datas_validas[0]
                if "data_fim" not in editados:
                    cfg.data_fim = datas_validas[-1]
                if "data_emissao" not in editados:
                    cfg.data_emissao = datas_validas[-1]
    else:
        if "carga_horaria" not in editados:
            cfg.carga_horaria = 0.0
        if "data_inicio" not in editados:
            cfg.data_inicio = ""
        if "data_fim" not in editados:
            cfg.data_fim = ""
        if "data_emissao" not in editados:
            cfg.data_emissao = ""

    salvar_curso_json(caminho_json, cfg)
    return cfg


def importar_convidados(diretorio_curso: Path, origem: Union[str, Path]) -> CursoConfig:
    """Importa a lista de convidados (.csv) copiando para entrada/convidados/convidados.csv."""
    origem_path = Path(origem)
    if not existe_com_fallback(origem_path) or not origem_path.is_file():
        raise FileNotFoundError(f"Arquivo de convidados não encontrado: {origem_path}")
    if origem_path.name.startswith("~$"):
        raise ValueError("Arquivo temporário inválido (~$).")
    if origem_path.suffix.lower() != ".csv":
        raise ValueError("A lista de convidados deve estar no formato .csv.")

    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    if cfg.eh_palestra:
        garantir_estrutura_palestra(diretorio_curso)
    else:
        garantir_estrutura_curso(diretorio_curso)

    pasta_conv = obter_pasta_convidados_curso(diretorio_curso)
    for antigo in listar_arquivos_validos(pasta_conv, (".csv",)):
        _limpar_arquivo(antigo)

    destino = pasta_conv / "convidados.csv"
    copiar_arquivo_com_fallback(origem_path, destino)

    cfg.convidados_nome_original = origem_path.name
    salvar_curso_json(caminho_json, cfg)
    return cfg


def remover_convidados(diretorio_curso: Path) -> CursoConfig:
    """Remove a lista de convidados importada do curso."""
    pasta_conv = obter_pasta_convidados_curso(diretorio_curso)
    for arq in listar_arquivos_validos(pasta_conv, (".csv",)):
        _limpar_arquivo(arq)

    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    cfg.convidados_nome_original = ""
    salvar_curso_json(caminho_json, cfg)
    return cfg


@dataclass
class ResumoImportacaoPresencas:
    importadas: List[str] = field(default_factory=list)
    repetidas: List[str] = field(default_factory=list)
    renomeadas: List[str] = field(default_factory=list)


def _copiar_lista_sem_sobrescrever(origem: Path, pasta: Path) -> Path:
    base = sanitizar_nome_arquivo(origem.stem)
    ext = origem.suffix.lower()
    for numero in count(1):
        nome = f"{base}{ext}" if numero == 1 else f"{base}_{numero}{ext}"
        destino = pasta / nome
        try:
            # Reserva o nome sem sobrescrever um arquivo criado por outra janela.
            caminho_estendido_path(destino).touch(exist_ok=False)
        except FileExistsError:
            continue
        try:
            copiar_arquivo_com_fallback(origem, destino)
        except Exception:
            _limpar_arquivo(destino)
            raise
        return destino


def importar_listas_presenca(
    diretorio_curso: Path,
    origens: List[Union[str, Path]],
    forcar_recalculo: bool = False,
    substituir_existentes: Optional[bool] = None,
    *,
    resumo: Optional[ResumoImportacaoPresencas] = None,
) -> CursoConfig:
    """
    Copia uma ou mais listas de presença (.csv/.tsv/.txt) para entrada/presencas/ e autopreenche.
    Em cursos, ignora cópias idênticas e numera arquivos distintos com o mesmo nome.
    Em palestras (ou quando substituir_existentes=True), mantém apenas 1 lista de presença,
    substituindo a anterior.
    """
    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json) if existe_com_fallback(caminho_json) else CursoConfig()
    if substituir_existentes is None:
        substituir_existentes = cfg.eh_palestra

    if cfg.eh_palestra:
        garantir_estrutura_palestra(diretorio_curso)
    else:
        garantir_estrutura_curso(diretorio_curso)

    pasta_pres = obter_pasta_presencas_curso(diretorio_curso)

    validos: List[Path] = []
    for item in origens:
        origem_path = Path(item)
        if not existe_com_fallback(origem_path) or not origem_path.is_file():
            raise FileNotFoundError(f"Lista de presença não encontrada: {origem_path}")
        if origem_path.name.startswith("~$"):
            continue
        ext = origem_path.suffix.lower()
        if ext not in (".csv", ".tsv", ".txt"):
            raise ValueError(f"Formato inválido para lista de presença '{origem_path.name}'. Use .csv, .tsv ou .txt.")
        validos.append(origem_path)

    if resumo is None:
        resumo = ResumoImportacaoPresencas()
    existentes = listar_arquivos_validos(pasta_pres, (".csv", ".tsv", ".txt"))
    if substituir_existentes:
        validos = validos[:1]

    # Só lê o conteúdo das listas antigas cujo tamanho coincide com alguma entrada.
    tamanhos = {caminho_estendido_path(p).stat().st_size for p in validos}
    assinaturas = {}
    for existente in existentes:
        if caminho_estendido_path(existente).stat().st_size in tamanhos:
            assinatura = _sha256_arquivo(existente)
            if not assinatura:
                raise OSError(f"Não foi possível verificar a lista de presença '{existente.name}'.")
            assinaturas[assinatura] = existente

    alterado = False
    for origem_path in validos:
        assinatura = _sha256_arquivo(origem_path)
        if not assinatura:
            raise OSError(f"Não foi possível ler a lista de presença '{origem_path.name}'.")
        if assinatura in assinaturas:
            destino = assinaturas[assinatura]
            resumo.repetidas.append(origem_path.name)
        else:
            destino = _copiar_lista_sem_sobrescrever(origem_path, pasta_pres)
            alterado = True
            assinaturas[assinatura] = destino
            resumo.importadas.append(destino.name)
            if destino.name != origem_path.name:
                resumo.renomeadas.append(destino.name)
        if substituir_existentes:
            for antigo in existentes:
                if antigo != destino:
                    _limpar_arquivo(antigo)
                    alterado = True

    if not alterado and not forcar_recalculo and {p.name for p in existentes} == {e.arquivo for e in cfg.encontros}:
        return cfg
    return sincronizar_encontros_e_autopreencher(diretorio_curso, forcar_recalculo=forcar_recalculo)


def remover_lista_presenca(diretorio_curso: Path, nome_arquivo: str) -> CursoConfig:
    """Remove uma lista de presença e suas justificativas associadas, atualizando o curso."""
    pasta_pres = obter_pasta_presencas_curso(diretorio_curso)
    alvo = pasta_pres / nome_arquivo
    if existe_com_fallback(alvo):
        _limpar_arquivo(alvo)

    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)
    cfg.justificativas = [j for j in cfg.justificativas if j.arquivo_encontro != nome_arquivo]
    salvar_curso_json(caminho_json, cfg)

    return sincronizar_encontros_e_autopreencher(diretorio_curso)


def atualizar_horario_encontro(
    diretorio_curso: Path,
    nome_arquivo: str,
    horario_inicio: str,
    horario_fim: str,
) -> CursoConfig:
    """Atualiza o horário de início e término de um encontro específico."""
    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)

    ini_fmt = format_time_str(parse_time(horario_inicio)) if str(horario_inicio).strip() else ""
    fim_fmt = format_time_str(parse_time(horario_fim)) if str(horario_fim).strip() else ""
    if ini_fmt and fim_fmt and parse_time(fim_fmt) <= parse_time(ini_fmt):
        raise ValueError("O horário de término deve ser posterior ao horário de início.")

    encontrado = False
    for enc in cfg.encontros:
        if enc.arquivo == nome_arquivo:
            enc.horario_inicio = ini_fmt
            enc.horario_fim = fim_fmt
            encontrado = True
            break

    if not encontrado:
        raise FileNotFoundError(f"Encontro não encontrado no curso: {nome_arquivo}")

    salvar_curso_json(caminho_json, cfg)
    return cfg


def aplicar_horario_para_todos_encontros(
    diretorio_curso: Path,
    horario_inicio: str,
    horario_fim: str,
) -> CursoConfig:
    """Define o mesmo horário de início e fim para todas as listas de presença do curso."""
    caminho_json = obter_caminho_curso_json(diretorio_curso)
    cfg = carregar_curso_json(caminho_json)

    ini_fmt = format_time_str(parse_time(horario_inicio)) if str(horario_inicio).strip() else ""
    fim_fmt = format_time_str(parse_time(horario_fim)) if str(horario_fim).strip() else ""
    if ini_fmt and fim_fmt and parse_time(fim_fmt) <= parse_time(ini_fmt):
        raise ValueError("O horário de término deve ser posterior ao horário de início.")

    for enc in cfg.encontros:
        enc.horario_inicio = ini_fmt
        enc.horario_fim = fim_fmt

    salvar_curso_json(caminho_json, cfg)
    return cfg
