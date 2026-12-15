"""Helpers compartilhados de formatação, mapeamento de células e cache de fórmulas OpenPyXL."""

from typing import Any, Dict, List, Optional, Tuple

from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter


_COR_BORDA_CINZA = "D9D9D9"


def _lado_borda_fina_cinza() -> Side:
    """Retorna um lado de borda fina cinza (#D9D9D9)."""
    return Side(style="thin", color=_COR_BORDA_CINZA)


def borda_fina_cinza() -> Border:
    """Retorna borda fina cinza (#D9D9D9) nos quatro lados."""
    lado = _lado_borda_fina_cinza()
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def aplicar_borda_externa_tabela(planilha) -> None:
    """Aplica borda fina cinza (#D9D9D9) nos quatro limites externos da tabela preservando bordas internas."""
    max_row = planilha.max_row
    max_col = planilha.max_column
    ultima = planilha.column_dimensions.get(get_column_letter(max_col))
    if max_col > 1 and ultima is not None and ultima.hidden:
        max_col -= 1
    if max_row < 1 or max_col < 1:
        return

    lado = _lado_borda_fina_cinza()
    for num_linha in range(1, max_row + 1):
        eh_topo = num_linha == 1
        eh_base = num_linha == max_row
        for num_col in range(1, max_col + 1):
            eh_esq = num_col == 1
            eh_dir = num_col == max_col
            if not (eh_topo or eh_base or eh_esq or eh_dir):
                continue

            celula = planilha.cell(row=num_linha, column=num_col)
            borda_atual = celula.border
            celula.border = Border(
                left=lado if eh_esq else (borda_atual.left if borda_atual else None),
                right=lado if eh_dir else (borda_atual.right if borda_atual else None),
                top=lado if eh_topo else (borda_atual.top if borda_atual else None),
                bottom=lado if eh_base else (borda_atual.bottom if borda_atual else None),
            )


def alinhamento_central() -> Alignment:
    """Retorna alinhamento centralizado horizontal e verticalmente."""
    return Alignment(horizontal="center", vertical="center")


def alinhamento_esquerda(wrap_text: bool = False) -> Alignment:
    """Retorna alinhamento à esquerda centralizado verticalmente."""
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap_text)


def atribuir_formula_com_cache(
    planilha,
    celula,
    formula: str,
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]] = None,
    number_format: Optional[str] = None,
    centralizar: bool = False,
) -> None:
    """Preserva o valor pré-calculado em `mapa_cacheados` e injeta a fórmula na célula."""
    if mapa_cacheados is not None and celula.value is not None:
        mapa_cacheados.setdefault(planilha.title, {})[celula.coordinate] = celula.value
    celula.value = formula
    if number_format is not None:
        celula.number_format = number_format
    if centralizar:
        celula.alignment = alinhamento_central()


def mapear_linhas_por_rotulo(planilha, coluna: int = 1) -> Dict[str, int]:
    """Mapeia o rótulo textual de uma coluna (linhas >= 2) para o respectivo número da linha."""
    mapa: Dict[str, int] = {}
    for num_linha in range(2, planilha.max_row + 1):
        rotulo = str(planilha.cell(row=num_linha, column=coluna).value or "").strip()
        mapa[rotulo] = num_linha
    return mapa


def listar_cabecalhos(planilha) -> List[Tuple[str, str]]:
    """Retorna pares (letra_coluna, texto_cabecalho) da linha 1."""
    return [
        (get_column_letter(col_idx), str(planilha.cell(row=1, column=col_idx).value or "").strip())
        for col_idx in range(1, planilha.max_column + 1)
    ]


def encontrar_coluna(
    cabecalhos: List[Tuple[str, str]],
    exatos: Tuple[str, ...] = (),
    prefixos: Tuple[str, ...] = (),
    case_insensitive: bool = False,
    default: Optional[str] = None,
    primeiro: bool = False,
) -> Optional[str]:
    """Localiza a letra da coluna pelos critérios exatos ou por prefixo."""
    exatos_cmp = tuple(e.lower() for e in exatos) if case_insensitive else exatos
    prefixos_cmp = tuple(p.lower() for p in prefixos) if case_insensitive else prefixos
    encontrada = default
    for letra, cab in cabecalhos:
        cab_cmp = cab.lower() if case_insensitive else cab
        if cab_cmp in exatos_cmp or (prefixos_cmp and cab_cmp.startswith(prefixos_cmp)):
            encontrada = letra
            if primeiro:
                break
    return encontrada


def converter_valor_numerico(valor: Any, tokens_remover: Tuple[str, ...] = ()) -> Optional[float]:
    """Converte string formatada (ex.: percentual ou moeda) em float, ou None se inválido."""
    texto = str(valor or "")
    for token in tokens_remover:
        texto = texto.replace(token, "")
    texto = texto.strip().replace(",", ".")
    try:
        return float(texto)
    except (ValueError, TypeError):
        return None


def aplicar_estilo_linha_chave_valor(cel_chave, cel_valor, cor_fundo, borda: Border) -> None:
    """Aplica estilo padrão de tabelas chave-valor (Indicadores / Custos)."""
    for cel in (cel_chave, cel_valor):
        cel.fill = cor_fundo
        cel.border = borda
    cel_chave.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    cel_chave.alignment = alinhamento_esquerda()
    cel_valor.alignment = alinhamento_central()
