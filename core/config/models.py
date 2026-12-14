"""
Modelos dataclass versionados (curso.json e app_config.json), migrações e persistência JSON.
"""

from dataclasses import asdict, dataclass, field
from datetime import datetime
import json
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

from core.caminhos import abrir_arquivo, existe_com_fallback, garantir_diretorio
from core.config.parsers import normalizar_lista_emails


CURRENT_CURSO_SCHEMA_VERSION = 1
CURRENT_APP_SCHEMA_VERSION = 1

TIPO_EVENTO_CURSO = "curso"
TIPO_EVENTO_PALESTRA = "palestra"
TIPOS_EVENTO_VALIDOS = (TIPO_EVENTO_CURSO, TIPO_EVENTO_PALESTRA)

DEFAULT_LOCAL_EMISSAO = "Brasília — DF"
DEFAULT_ASSUNTO_EMAIL = "Certificado - Curso {nome_curso}"
DEFAULT_CORPO_EMAIL = (
    "Prezada(o) {nome_participante},\n\n"
    "Esta é uma mensagem automatizada. Não é necessário respondê-la.\n\n"
    "Encaminhamos, em anexo, o certificado referente à sua participação no curso “{nome_curso}” "
    "({periodo}), com carga horária de {carga_horaria}.\n\n"
    "Agradecemos pela participação.\n\n"
    "Atenciosamente,\n\n"
    "Divisão de Capacitação e Movimentação – DIVCAM/SGP/ANM\n"
    "Superintendência de Gestão de Pessoas – SGP/ANM"
)


class ConfigValidationError(Exception):
    """Exceção levantada quando há erro de validação nas configurações do curso."""

    def __init__(self, errors: List[str]):
        super().__init__("\n".join(errors))
        self.errors = errors


@dataclass
class EncontroConfig:
    """Configuração e metadados de uma lista de presença individual."""

    arquivo: str
    data_detectada: str = ""
    tempo_medio_segundos: int = 0
    duracao_segundos: int = 0
    horario_inicio: str = ""
    horario_fim: str = ""

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "EncontroConfig":
        return cls(
            arquivo=str(data.get("arquivo", "")).strip(),
            data_detectada=str(data.get("data_detectada", "")).strip(),
            tempo_medio_segundos=int(data.get("tempo_medio_segundos", 0) or 0),
            duracao_segundos=int(data.get("duracao_segundos", 0) or 0),
            horario_inicio=str(data.get("horario_inicio", "")).strip(),
            horario_fim=str(data.get("horario_fim", "")).strip(),
        )


@dataclass
class JustificativaConfig:
    """Registro de falta justificada para um participante em um encontro específico."""

    nome: str
    email: str
    arquivo_encontro: str
    tempo_abonado_segundos: int
    motivo: str = ""

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "JustificativaConfig":
        return cls(
            nome=str(data.get("nome", "")).strip(),
            email=str(data.get("email", "")).strip(),
            arquivo_encontro=str(data.get("arquivo_encontro", "")).strip(),
            tempo_abonado_segundos=max(0, int(data.get("tempo_abonado_segundos", 0) or 0)),
            motivo=str(data.get("motivo", "")).strip(),
        )


@dataclass
class CursoConfig:
    """Modelo completo persistido em curso.json."""

    schema_version: int = CURRENT_CURSO_SCHEMA_VERSION
    id_curso: str = ""
    nome_do_curso: str = ""
    tipo_evento: str = TIPO_EVENTO_CURSO
    palestrante: str = ""
    observacoes: str = ""
    carga_horaria: float = 0.0
    custo_total_em_reais: float = 0.0
    data_inicio: str = ""
    data_fim: str = ""
    local_emissao: str = DEFAULT_LOCAL_EMISSAO
    data_emissao: str = ""
    percentual_minimo_carga: float = 0.75
    percentual_minimo_encontros: float = 0.75
    tempo_minimo_presenca_minutos: int = 30
    ignorar_emails: List[str] = field(default_factory=list)
    assunto_email: str = DEFAULT_ASSUNTO_EMAIL
    corpo_email: str = DEFAULT_CORPO_EMAIL
    convidados_nome_original: str = ""
    encontros: List[EncontroConfig] = field(default_factory=list)
    justificativas: List[JustificativaConfig] = field(default_factory=list)
    campos_editados_manualmente: List[str] = field(default_factory=list)
    assinatura_relatorio: str = ""
    assinatura_certificados: str = ""
    criado_em: str = ""
    atualizado_em: str = ""

    @property
    def eh_palestra(self) -> bool:
        """Indica se o registro representa uma palestra de encontro único."""
        return self.tipo_evento == TIPO_EVENTO_PALESTRA

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "CursoConfig":
        encontros_raw = data.get("encontros") or []
        justificativas_raw = data.get("justificativas") or []
        campos_manuais = data.get("campos_editados_manualmente") or []
        tipo_raw = str(data.get("tipo_evento", TIPO_EVENTO_CURSO) or TIPO_EVENTO_CURSO).strip().lower()
        tipo_evento = tipo_raw if tipo_raw in TIPOS_EVENTO_VALIDOS else TIPO_EVENTO_CURSO

        return cls(
            schema_version=int(data.get("schema_version", CURRENT_CURSO_SCHEMA_VERSION) or CURRENT_CURSO_SCHEMA_VERSION),
            id_curso=str(data.get("id_curso", "")).strip(),
            nome_do_curso=str(data.get("nome_do_curso", "")).strip(),
            tipo_evento=tipo_evento,
            palestrante=str(data.get("palestrante", "")).strip(),
            observacoes=str(data.get("observacoes", "")).strip(),
            carga_horaria=float(data.get("carga_horaria", 0.0) or 0.0),
            custo_total_em_reais=float(data.get("custo_total_em_reais", 0.0) or 0.0),
            data_inicio=str(data.get("data_inicio", "")).strip(),
            data_fim=str(data.get("data_fim", "")).strip(),
            local_emissao=str(data.get("local_emissao", DEFAULT_LOCAL_EMISSAO)).strip() or DEFAULT_LOCAL_EMISSAO,
            data_emissao=str(data.get("data_emissao", "")).strip(),
            percentual_minimo_carga=float(data.get("percentual_minimo_carga", 0.75) if data.get("percentual_minimo_carga") is not None else 0.75),
            percentual_minimo_encontros=float(data.get("percentual_minimo_encontros", 0.75) if data.get("percentual_minimo_encontros") is not None else 0.75),
            tempo_minimo_presenca_minutos=int(data.get("tempo_minimo_presenca_minutos", 30) if data.get("tempo_minimo_presenca_minutos") is not None else 30),
            ignorar_emails=normalizar_lista_emails(data.get("ignorar_emails", [])),
            assunto_email=str(data.get("assunto_email", DEFAULT_ASSUNTO_EMAIL)).strip() or DEFAULT_ASSUNTO_EMAIL,
            corpo_email=str(data.get("corpo_email", DEFAULT_CORPO_EMAIL)),
            convidados_nome_original=str(data.get("convidados_nome_original", "")).strip(),
            encontros=[EncontroConfig.from_dict(e) for e in encontros_raw if isinstance(e, dict)],
            justificativas=[JustificativaConfig.from_dict(j) for j in justificativas_raw if isinstance(j, dict)],
            campos_editados_manualmente=[str(c).strip() for c in campos_manuais if str(c).strip()],
            assinatura_relatorio=str(data.get("assinatura_relatorio", "")).strip(),
            assinatura_certificados=str(data.get("assinatura_certificados", "")).strip(),
            criado_em=str(data.get("criado_em", "")).strip(),
            atualizado_em=str(data.get("atualizado_em", "")).strip(),
        )


@dataclass
class AppConfig:
    """Configurações globais persistidas em app_config.json."""

    schema_version: int = CURRENT_APP_SCHEMA_VERSION
    ultimo_curso_id: str = ""
    ultimo_tipo_evento: str = TIPO_EVENTO_CURSO
    servidores_nome_original: str = ""
    modelo_nome_original: str = ""
    modelo_arquivo: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "AppConfig":
        tipo_raw = str(data.get("ultimo_tipo_evento", TIPO_EVENTO_CURSO) or TIPO_EVENTO_CURSO).strip().lower()
        ultimo_tipo = tipo_raw if tipo_raw in TIPOS_EVENTO_VALIDOS else TIPO_EVENTO_CURSO
        return cls(
            schema_version=int(data.get("schema_version", CURRENT_APP_SCHEMA_VERSION) or CURRENT_APP_SCHEMA_VERSION),
            ultimo_curso_id=str(data.get("ultimo_curso_id", "")).strip(),
            ultimo_tipo_evento=ultimo_tipo,
            servidores_nome_original=str(data.get("servidores_nome_original", "")).strip(),
            modelo_nome_original=str(data.get("modelo_nome_original", "")).strip(),
            modelo_arquivo=str(data.get("modelo_arquivo", "")).strip(),
        )


MigrationFn = Callable[[Dict[str, Any]], Dict[str, Any]]
MIGRACOES_CURSO: Dict[int, MigrationFn] = {}
MIGRACOES_APP: Dict[int, MigrationFn] = {}


def _executar_migracoes(
    raw: Dict[str, Any],
    versao_alvo: int,
    registro_migracoes: Dict[int, MigrationFn],
) -> Tuple[Dict[str, Any], bool]:
    """Aplica migrações sequenciais v -> v+1 até atingir versao_alvo."""
    dados = dict(raw)
    versao_atual = int(dados.get("schema_version", 1) or 1)
    foi_migrado = "schema_version" not in dados or versao_atual < versao_alvo

    while versao_atual < versao_alvo:
        fn = registro_migracoes.get(versao_atual)
        if fn is not None:
            dados = fn(dados)
        versao_atual += 1
        dados["schema_version"] = versao_atual

    if "schema_version" not in dados:
        dados["schema_version"] = versao_alvo

    return dados, foi_migrado


def migrar_curso_dict(
    raw: Dict[str, Any],
    versao_alvo: int = CURRENT_CURSO_SCHEMA_VERSION,
    registro_migracoes: Optional[Dict[int, MigrationFn]] = None,
) -> Tuple[Dict[str, Any], bool]:
    """Migra um dicionário de curso.json para a versão de esquema atual."""
    reg = registro_migracoes if registro_migracoes is not None else MIGRACOES_CURSO
    return _executar_migracoes(raw, versao_alvo=versao_alvo, registro_migracoes=reg)


def migrar_app_dict(
    raw: Dict[str, Any],
    versao_alvo: int = CURRENT_APP_SCHEMA_VERSION,
    registro_migracoes: Optional[Dict[int, MigrationFn]] = None,
) -> Tuple[Dict[str, Any], bool]:
    """Migra um dicionário de app_config.json para a versão de esquema atual."""
    reg = registro_migracoes if registro_migracoes is not None else MIGRACOES_APP
    return _executar_migracoes(raw, versao_alvo=versao_alvo, registro_migracoes=reg)


def _ler_json(caminho: Path) -> Dict[str, Any]:
    if not existe_com_fallback(caminho):
        raise FileNotFoundError(f"Arquivo JSON não encontrado: {caminho}")
    with abrir_arquivo(caminho, "r", encoding="utf-8-sig") as f:
        dados = json.load(f)
    if not isinstance(dados, dict):
        raise ValueError(f"Estrutura inválida no arquivo JSON: {caminho}")
    return dados


def _gravar_json(caminho: Path, dados: Dict[str, Any]) -> Path:
    caminho = Path(caminho)
    garantir_diretorio(caminho.parent)
    with abrir_arquivo(caminho, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
    return caminho


def carregar_curso_json(caminho_json: Path) -> CursoConfig:
    """Lê, migra se necessário e desserializa curso.json em CursoConfig."""
    raw = _ler_json(caminho_json)
    migrado, precisa_salvar = migrar_curso_dict(raw)
    cfg = CursoConfig.from_dict(migrado)
    if precisa_salvar:
        salvar_curso_json(caminho_json, cfg, atualizar_timestamp=False)
    return cfg


def salvar_curso_json(
    caminho_json: Path,
    config: Union[CursoConfig, Dict[str, Any]],
    atualizar_timestamp: bool = True,
) -> Path:
    """Grava CursoConfig (ou dict) em curso.json com schema_version atualizado."""
    cfg = config if isinstance(config, CursoConfig) else CursoConfig.from_dict(config)
    agora = datetime.now().isoformat(timespec="seconds")
    if not cfg.criado_em:
        cfg.criado_em = agora
    if atualizar_timestamp or not cfg.atualizado_em:
        cfg.atualizado_em = agora
    cfg.schema_version = CURRENT_CURSO_SCHEMA_VERSION
    return _gravar_json(caminho_json, cfg.to_dict())


def carregar_app_config(caminho_json: Path) -> AppConfig:
    """Lê app_config.json (retornando configuração padrão se ainda não existir)."""
    if not existe_com_fallback(caminho_json):
        return AppConfig()
    raw = _ler_json(caminho_json)
    migrado, precisa_salvar = migrar_app_dict(raw)
    cfg = AppConfig.from_dict(migrado)
    if precisa_salvar:
        salvar_app_config(caminho_json, cfg)
    return cfg


def salvar_app_config(caminho_json: Path, config: Union[AppConfig, Dict[str, Any]]) -> Path:
    """Grava AppConfig em app_config.json."""
    cfg = config if isinstance(config, AppConfig) else AppConfig.from_dict(config)
    cfg.schema_version = CURRENT_APP_SCHEMA_VERSION
    return _gravar_json(caminho_json, cfg.to_dict())
