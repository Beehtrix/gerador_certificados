"""Formatação específica e injeção de fórmulas dinâmicas por aba no workbook OpenPyXL."""

import math
import re
from typing import Any, Dict, List, Optional, Tuple

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import FilterColumn

from core.presenca.abas_participacao import ID_PARTICIPANTE
from core.presenca.excel_helpers import (
    alinhamento_central,
    alinhamento_esquerda,
    aplicar_borda_externa_tabela,
    aplicar_estilo_linha_chave_valor,
    atribuir_formula_com_cache,
    borda_fina_cinza,
    converter_valor_numerico,
    encontrar_coluna,
    listar_cabecalhos,
    mapear_linhas_por_rotulo,
)
from core.presenca.tempo_texto import tempo_em_segundos


def _inicio_encontros_presencas(ws_pres) -> int:
    """Retorna a coluna inicial (base 1) dos pares Encontro/Comparecimento na aba 'Presenças'."""
    for col_idx in range(1, min(ws_pres.max_column, 3) + 1):
        if str(ws_pres.cell(row=1, column=col_idx).value or "").strip() == "Nome":
            return col_idx + 1
    return 3 if str(ws_pres.cell(row=1, column=1).value or "").strip() == ID_PARTICIPANTE else 2


def _obter_colunas_encontros_presencas(workbook) -> Tuple[List[str], List[str]]:
    """Mapeia colunas de duração e comparecimento da aba 'Presenças'."""
    cols_dur: List[str] = []
    cols_comp: List[str] = []
    if "Presenças" not in workbook.sheetnames:
        return cols_dur, cols_comp

    ws_pres = workbook["Presenças"]
    inicio = _inicio_encontros_presencas(ws_pres)
    num_enc = (ws_pres.max_column - inicio + 1) // 2
    for idx in range(1, num_enc + 1):
        col_dur_idx = inicio + 2 * (idx - 1)
        col_comp_idx = col_dur_idx + 1
        if col_comp_idx <= ws_pres.max_column:
            cols_dur.append(get_column_letter(col_dur_idx))
            cols_comp.append(get_column_letter(col_comp_idx))
    return cols_dur, cols_comp


def _referencia_por_id(destino, origem, primeira: str, ultima: str) -> str:
    """INDEX devolve a linha inteira do intervalo quando a coluna é zero."""
    id_local = encontrar_coluna(listar_cabecalhos(destino), exatos=(ID_PARTICIPANTE,))
    id_origem = encontrar_coluna(listar_cabecalhos(origem), exatos=(ID_PARTICIPANTE,))
    if not id_local or not id_origem:
        raise ValueError(f"Falta {ID_PARTICIPANTE} em {destino.title} ou {origem.title}.")
    fim = origem.max_row
    ids = f"'{origem.title}'!${id_origem}$2:${id_origem}${fim}"
    dados = f"'{origem.title}'!${primeira}$2:${ultima}${fim}"
    return f"INDEX({dados},MATCH(${id_local}{{linha}},{ids},0),0)"


def _injetar_formulas_linha_certificacao(
    planilha,
    num_linha: int,
    cols: Dict[str, Optional[str]],
    refs: Dict[str, int],
    col_inicio: Optional[str],
    col_fim: Optional[str],
    linha_presencas: str,
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Injeta as fórmulas de uma linha de participante na aba 'Certificação'."""
    col_pres, col_ch, col_pct_ch = cols["pres"], cols["ch"], cols["pct_ch"]
    col_apto_ch, col_apto_pres, col_apto_ambos = cols["apto_ch"], cols["apto_pres"], cols["apto_ambos"]

    especs = [
        (col_pres, bool(linha_presencas),
         f'=COUNTIFS({linha_presencas}, "?*", {linha_presencas}, "<>Ausente")', "0"),
        (col_ch, bool(linha_presencas and col_inicio and col_fim),
         f"=SUMIF('Presenças'!${col_inicio}$1:${col_fim}$1, \"Encontro*\", {linha_presencas})", "[h]:mm:ss"),
        (col_pct_ch, bool(col_ch),
         f"=IF('Informações do Curso'!$B${refs['ch_info']}>0, ({col_ch}{num_linha}*24)/'Informações do Curso'!$B${refs['ch_info']}, 0)", "0.0%"),
        (col_apto_ch, bool(col_pct_ch),
         f'=IF({col_pct_ch}{num_linha}>=\'Informações do Curso\'!$B${refs["pct_ch_info"]}, "APTO", "NÃO APTO")', None),
        (col_apto_pres, bool(col_pres),
         f"=IF({col_pres}{num_linha}>=MAX(1, ROUNDUP('Custos'!$B${refs['enc_custos']} * 'Informações do Curso'!$B${refs['pct_enc_info']}, 0)), \"APTO\", \"NÃO APTO\")", None),
        (col_apto_ambos, bool(col_apto_ch and col_apto_pres),
         f'=IF(AND({col_apto_ch}{num_linha}="APTO", {col_apto_pres}{num_linha}="APTO"), "APTO", "NÃO APTO")', None),
    ]
    for col_dest, condicao, formula, fmt in especs:
        if col_dest and condicao:
            atribuir_formula_com_cache(planilha, planilha[f"{col_dest}{num_linha}"], formula, mapa_cacheados, number_format=fmt, centralizar=True)


def _paridade_visivel(inicio: int) -> str:
    """A primeira linha visível usa a cor par, inclusive após aplicar filtros."""
    return f"MOD(SUBTOTAL(103,$A${inicio}:$A{inicio})+1,2)"


def _habilitar_ordenacao(planilha, ajustar_largura: bool = True) -> None:
    """Configura AutoFilter incluindo o ID e aplica faixas visíveis após as regras de situação."""
    fim = get_column_letter(planilha.max_column)
    planilha.auto_filter.ref = f"A1:{fim}{planilha.max_row}"
    if ajustar_largura:
        for celula in planilha[1]:
            if celula.coordinate in planilha.merged_cells:
                continue
            if celula.value:
                coluna = planilha.column_dimensions[celula.column_letter]
                coluna.width = max(coluna.width or 0, len(str(celula.value)) + 6)

    inicio = 2
    if inicio > planilha.max_row:
        return
    faixa = f"A{inicio}:{fim}{planilha.max_row}"
    for paridade, cor in enumerate(("F2F2F2", "FFFFFF")):
        planilha.conditional_formatting.add(
            faixa,
            FormulaRule(
                formula=[f"{_paridade_visivel(inicio)}={paridade}"],
                fill=PatternFill(fill_type="solid", fgColor=cor, bgColor=cor),
            ),
        )


def _aplicar_formatacao_condicional_aptidao(
    planilha,
    col_apto_ch: Optional[str],
    col_apto_pres: Optional[str],
    col_apto_ambos: Optional[str],
    estilos: Dict[str, Any],
) -> None:
    """Adiciona regras de formatação condicional APTO / NÃO APTO com efeito zebrado na aba 'Certificação'."""
    col_inicio = col_apto_ch or col_apto_pres or col_apto_ambos
    col_fim = col_apto_ambos or col_apto_pres or col_apto_ch
    if not (col_inicio and col_fim and planilha.max_row >= 2):
        return
    faixa = f"{col_inicio}2:{col_fim}{planilha.max_row}"
    for valor, fonte, fundo_par, fundo_impar in (
        ("APTO", estilos["apto_font"], "DCF5E3", "F0FDF4"),
        ("NÃO APTO", estilos["nao_apto_font"], "FFD6DC", "FFEBEE"),
    ):
        for paridade, fundo in enumerate((fundo_par, fundo_impar)):
            planilha.conditional_formatting.add(
                faixa,
                FormulaRule(
                    formula=[f'AND(TRIM({col_inicio}2)="{valor}",{_paridade_visivel(2)}={paridade})'],
                    font=fonte,
                    fill=PatternFill(fill_type="solid", fgColor=fundo, bgColor=fundo),
                    stopIfTrue=True,
                ),
            )


def formatar_aba_certificacao(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Certificação',
    injetando fórmulas dinâmicas e regras de formatação condicional para as colunas de Aptidão.
    """
    if workbook is None:
        aplicar_borda_externa_tabela(planilha)
        return

    cabs = listar_cabecalhos(planilha)
    cols = {
        "pres": encontrar_coluna(cabs, exatos=("Presenças",)),
        "ch": encontrar_coluna(cabs, exatos=("CH Total",)),
        "pct_ch": encontrar_coluna(cabs, exatos=("% da CH Total",)),
        "apto_ch": encontrar_coluna(cabs, exatos=("Apto por CH", "Apto ao Certificado")),
        "apto_pres": encontrar_coluna(cabs, prefixos=("Apto por Presença", "Apto por Encontros")),
        "apto_ambos": encontrar_coluna(cabs, exatos=("Apto em Ambos",)),
    }

    mapa_info = mapear_linhas_por_rotulo(workbook["Informações do Curso"]) if "Informações do Curso" in workbook.sheetnames else {}
    mapa_custos = mapear_linhas_por_rotulo(workbook["Custos"]) if "Custos" in workbook.sheetnames else {}
    refs = {
        "ch_info": mapa_info.get("Carga Horária", 3),
        "pct_ch_info": mapa_info.get("Percentual Mínimo de Carga Horária", 8),
        "pct_enc_info": mapa_info.get("Percentual Mínimo de Presença em Encontros", 9),
        "enc_custos": mapa_custos.get("Quantidade de encontros", 6),
    }

    cols_dur_pres, cols_comp_pres = _obter_colunas_encontros_presencas(workbook)
    col_inicio = cols_dur_pres[0] if cols_dur_pres else None
    col_fim = cols_comp_pres[-1] if cols_comp_pres else (cols_dur_pres[-1] if cols_dur_pres else None)

    referencia = _referencia_por_id(planilha, workbook["Presenças"], col_inicio, col_fim) if (col_inicio and col_fim) else ""
    for num_linha in range(2, planilha.max_row + 1):
        _injetar_formulas_linha_certificacao(
            planilha=planilha,
            num_linha=num_linha,
            cols=cols,
            refs=refs,
            col_inicio=col_inicio,
            col_fim=col_fim,
            linha_presencas=referencia.format(linha=num_linha),
            mapa_cacheados=mapa_cacheados,
        )

    _aplicar_formatacao_condicional_aptidao(
        planilha,
        cols["apto_ch"],
        cols["apto_pres"],
        cols["apto_ambos"],
        estilos,
    )
    _habilitar_ordenacao(planilha)
    aplicar_borda_externa_tabela(planilha)


def formatar_aba_interacoes_participante(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Interações por participante',
    injetando fórmulas dinâmicas para 'Qtd Presenças', '% Câmera' e '% Microfone'.
    """
    if workbook is None:
        aplicar_borda_externa_tabela(planilha)
        return

    cabs = listar_cabecalhos(planilha)
    col_pres = encontrar_coluna(cabs, exatos=("Qtd Presenças", "Quantidade de presenças", "Presenças"))
    col_cam = encontrar_coluna(cabs, exatos=("Câmera", "Presenças com câmera"))
    col_pct_cam = encontrar_coluna(cabs, exatos=("% Câmera", "Percentual Câmera"))
    col_mic = encontrar_coluna(cabs, exatos=("Microfone", "Presenças com microfone"))
    col_pct_mic = encontrar_coluna(cabs, exatos=("% Microfone", "Percentual Microfone"))

    referencia = ""
    if "Certificação" in workbook.sheetnames:
        cert = workbook["Certificação"]
        col_pres_cert = encontrar_coluna(listar_cabecalhos(cert), exatos=("Presenças",))
        if col_pres_cert and encontrar_coluna(cabs, exatos=(ID_PARTICIPANTE,)):
            referencia = _referencia_por_id(planilha, cert, col_pres_cert, col_pres_cert)

    for num_linha in range(2, planilha.max_row + 1):
        especs = [
            (col_pres, bool(referencia), "=" + referencia.format(linha=num_linha), "0"),
            (col_pct_cam, bool(col_cam and col_pres), f"=IF({col_pres}{num_linha}>0, {col_cam}{num_linha}/{col_pres}{num_linha}, 0)", "0.0%"),
            (col_pct_mic, bool(col_mic and col_pres), f"=IF({col_pres}{num_linha}>0, {col_mic}{num_linha}/{col_pres}{num_linha}, 0)", "0.0%"),
        ]
        for col_dest, cond, formula, fmt in especs:
            if col_dest and cond:
                atribuir_formula_com_cache(planilha, planilha[f"{col_dest}{num_linha}"], formula, mapa_cacheados, number_format=fmt, centralizar=True)

    _habilitar_ordenacao(planilha)
    aplicar_borda_externa_tabela(planilha)


def _extrair_contagem_de_total(valor: Any) -> Optional[Tuple[int, int]]:
    """Extrai (quantidade, total) de textos no formato 'X de Y'."""
    if valor is None:
        return None
    correspondencia = re.fullmatch(r"\s*(\d+)\s+de\s+(\d+)\s*", str(valor))
    if not correspondencia:
        return None
    return int(correspondencia.group(1)), int(correspondencia.group(2))


def _aplicar_formato_contagem(celula, total_fallback: Optional[int] = None) -> Optional[int]:
    """Converte 'X de Y' em número inteiro mantendo ' de Y' visível para ordenação."""
    par = _extrair_contagem_de_total(celula.value)
    if par is not None:
        qtd, total = par
        celula.value = qtd
        celula.number_format = f'0" de {total}"'
        celula.alignment = alinhamento_central()
        return total
    if isinstance(celula.value, (int, float)) and not isinstance(celula.value, bool):
        celula.number_format = f'0" de {total_fallback}"' if total_fallback is not None else "0"
        celula.alignment = alinhamento_central()
        return total_fallback
    return total_fallback


def formatar_aba_interacoes_encontro(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Aplica formatação específica e refinada para a aba 'Interações por encontro',
    convertendo 'CH Realizada' para tempo nativo [h]:mm:ss, injetando fórmulas
    dinâmicas para 'Tempo Médio' e 'Presentes', e armazenando quantidades numéricas
    com sufixo ' de Y' visível para ordenação correta no Excel.
    """
    if workbook is None:
        aplicar_borda_externa_tabela(planilha)
        return

    cabs = listar_cabecalhos(planilha)
    col_ch = encontrar_coluna(cabs, exatos=("CH Realizada", "CH realizada"))
    col_tm = encontrar_coluna(cabs, exatos=("Tempo Médio", "Tempo médio"))
    col_presentes = encontrar_coluna(cabs, exatos=("Presentes",))
    col_camera = encontrar_coluna(cabs, exatos=("Ligou a câmera",))
    col_microfone = encontrar_coluna(cabs, exatos=("Ligou o microfone",))

    total_convocados_wb = None
    if "Certificação" in workbook.sheetnames:
        total_convocados_wb = max(0, workbook["Certificação"].max_row - 1)
    elif "Indicadores" in workbook.sheetnames:
        mapa_ind = mapear_linhas_por_rotulo(workbook["Indicadores"])
        r_conv = mapa_ind.get("Convidados a participar")
        if r_conv:
            val_ind = (
                (mapa_cacheados or {}).get("Indicadores", {}).get(f"B{r_conv}")
                or workbook["Indicadores"][f"B{r_conv}"].value
            )
            if isinstance(val_ind, (int, float)) and not isinstance(val_ind, bool):
                total_convocados_wb = int(val_ind)

    col_id = encontrar_coluna(cabs, exatos=("ID",))
    cols_dur, colunas_status = _obter_colunas_encontros_presencas(workbook)
    dados = ""
    if col_id and cols_dur and colunas_status:
        dados = f"'Presenças'!${cols_dur[0]}$2:${colunas_status[-1]}${workbook['Presenças'].max_row}"

    for num_linha in range(2, planilha.max_row + 1):
        # O par de colunas de cada encontro é determinado pelo ID, não pela linha.
        indice = f"2*${col_id}{num_linha}" if col_id else ""
        duracoes = f"INDEX({dados},0,{indice}-1)" if dados and indice else ""
        status = f"INDEX({dados},0,{indice})" if dados and indice else ""

        if col_ch:
            cel_ch = planilha[f"{col_ch}{num_linha}"]
            if isinstance(cel_ch.value, str) and ":" in cel_ch.value:
                cel_ch.value = tempo_em_segundos(cel_ch.value) / 86400.0
            cel_ch.number_format = "[h]:mm:ss"
            cel_ch.alignment = alinhamento_central()
        if col_tm and duracoes:
            atribuir_formula_com_cache(
                planilha,
                planilha[f"{col_tm}{num_linha}"],
                f'=IFERROR(AVERAGEIF({duracoes}, ">0"), 0)',
                mapa_cacheados,
                number_format="[h]:mm:ss",
                centralizar=True,
            )
        if col_presentes:
            cel_pres = planilha[f"{col_presentes}{num_linha}"]
            total_conv = _aplicar_formato_contagem(cel_pres, total_fallback=total_convocados_wb)
            if status:
                atribuir_formula_com_cache(
                    planilha,
                    cel_pres,
                    f'=COUNTIFS({status}, "<>Ausente", {status}, "<>")',
                    mapa_cacheados,
                    number_format=f'0" de {total_conv}"' if total_conv is not None else "0",
                    centralizar=True,
                )
        for col_contagem in (col_camera, col_microfone):
            if col_contagem:
                _aplicar_formato_contagem(planilha[f"{col_contagem}{num_linha}"])

    _habilitar_ordenacao(planilha)
    aplicar_borda_externa_tabela(planilha)


def _vincular_indicadores_certificacao(
    planilha,
    ws_cert,
    mapa_linhas: Dict[str, int],
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Injeta fórmulas em 'Indicadores' referenciando a aba 'Certificação'."""
    cabs = listar_cabecalhos(ws_cert)
    col_nome = encontrar_coluna(cabs, exatos=("nome", "participante", "servidor"), case_insensitive=True, default="A") or "A"
    col_pres = encontrar_coluna(cabs, exatos=("Presenças",))
    col_ch = encontrar_coluna(cabs, exatos=("CH Total",))
    col_apto = encontrar_coluna(cabs, exatos=("Apto por CH", "Apto ao Certificado"))

    formulas = [
        ("Convidados a participar", True, f"=MAX(0, COUNTA('Certificação'!{col_nome}:{col_nome}) - 1)"),
        ("Participantes totais", bool(col_pres), f'=COUNTIF(\'Certificação\'!{col_pres}:{col_pres}, ">=1")'),
        ("Participantes certificados", bool(col_apto), f'=COUNTIF(\'Certificação\'!{col_apto}:{col_apto}, "APTO")'),
        ("Tempo médio de participação", bool(col_ch), f'=IFERROR(AVERAGEIF(\'Certificação\'!{col_ch}:{col_ch}, ">0"), 0)'),
    ]
    for rotulo, condicao, formula in formulas:
        if condicao and rotulo in mapa_linhas:
            atribuir_formula_com_cache(planilha, planilha.cell(row=mapa_linhas[rotulo], column=2), formula, mapa_cacheados)


def _vincular_indicadores_interacoes(
    planilha,
    ws_part,
    mapa_linhas: Dict[str, int],
    r_tot: int,
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Injeta fórmulas em 'Indicadores' referenciando 'Interações por participante'."""
    cabs = listar_cabecalhos(ws_part)
    col_cam = encontrar_coluna(cabs, exatos=("Câmera", "Presenças com câmera"))
    col_mic = encontrar_coluna(cabs, exatos=("Microfone", "Presenças com microfone"))
    col_reac = encontrar_coluna(cabs, exatos=("Total Reações", "Quantidade de reações"))
    col_maos = encontrar_coluna(cabs, exatos=("Mãos levantadas", "Mãos"))

    tem_tot = "Participantes totais" in mapa_linhas
    formulas = [
        ("Participações com Câmera", bool(col_cam and tem_tot), f'=IF(B{r_tot}>0, COUNTIF(\'Interações por participante\'!{col_cam}:{col_cam}, ">=1")/B{r_tot}, 0)'),
        ("Participações com Microfone", bool(col_mic and tem_tot), f'=IF(B{r_tot}>0, COUNTIF(\'Interações por participante\'!{col_mic}:{col_mic}, ">=1")/B{r_tot}, 0)'),
        ("Total de reações", bool(col_reac), f"=SUM('Interações por participante'!{col_reac}:{col_reac})"),
        ("Total de mãos levantadas", bool(col_maos), f"=SUM('Interações por participante'!{col_maos}:{col_maos})"),
    ]
    for rotulo, condicao, formula in formulas:
        if condicao and rotulo in mapa_linhas:
            atribuir_formula_com_cache(planilha, planilha.cell(row=mapa_linhas[rotulo], column=2), formula, mapa_cacheados)


def _estilizar_linhas_indicadores(planilha, estilos: Dict[str, Any]) -> None:
    """Aplica bordas, zebra e formatação numérica/percentual nas linhas da aba 'Indicadores'."""
    borda = borda_fina_cinza()
    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        cel_ind = planilha.cell(row=num_linha, column=1)
        cel_res = planilha.cell(row=num_linha, column=2)
        aplicar_estilo_linha_chave_valor(cel_ind, cel_res, cor_fundo, borda)

        ind_nome = str(cel_ind.value or "")
        if any(termo in ind_nome for termo in ("Taxa", "Participações", "Porcentagem", "%")):
            if not str(cel_res.value or "").startswith("="):
                num_pct = converter_valor_numerico(cel_res.value, tokens_remover=("%",))
                if num_pct is not None:
                    cel_res.value = num_pct / 100.0 if num_pct > 1.0 else num_pct
            cel_res.number_format = "0.0%"
            cel_res.font = Font(name="Calibri", size=11, bold=True, color="000000")
        elif "Tempo médio" in ind_nome or "Carga horária" in ind_nome:
            if "Carga horária" in ind_nome and not str(cel_res.value or "").startswith("=") and isinstance(cel_res.value, str) and ":" in cel_res.value:
                cel_res.value = tempo_em_segundos(cel_res.value) / 86400.0
            cel_res.number_format = "[h]:mm:ss"
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")


def formatar_aba_indicadores(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Aplica formatação específica e refinada para a aba 'Indicadores', injetando fórmulas dinâmicas."""
    planilha.row_dimensions[1].height = 28
    mapa_linhas = mapear_linhas_por_rotulo(planilha)
    r_conv = mapa_linhas.get("Convidados a participar", 2)
    r_tot = mapa_linhas.get("Participantes totais", 3)
    r_cert = mapa_linhas.get("Participantes certificados", 4)
    r_taxa = mapa_linhas.get("Taxa de certificação", 7)

    if workbook is not None:
        if "Certificação" in workbook.sheetnames:
            _vincular_indicadores_certificacao(planilha, workbook["Certificação"], mapa_linhas, mapa_cacheados)
        if all(k in mapa_linhas for k in ("Taxa de certificação", "Convidados a participar", "Participantes certificados")):
            atribuir_formula_com_cache(
                planilha,
                planilha.cell(row=r_taxa, column=2),
                f"=IF(B{r_conv}>0, B{r_cert}/B{r_conv}, 0)",
                mapa_cacheados,
            )
        if "Interações por participante" in workbook.sheetnames:
            _vincular_indicadores_interacoes(planilha, workbook["Interações por participante"], mapa_linhas, r_tot, mapa_cacheados)
        if "Interações por encontro" in workbook.sheetnames and "Carga horária realizada" in mapa_linhas:
            cabs_enc = listar_cabecalhos(workbook["Interações por encontro"])
            col_ch_enc = encontrar_coluna(cabs_enc, exatos=("CH Realizada", "CH realizada"))
            if col_ch_enc:
                cel_ch_ind = planilha.cell(row=mapa_linhas["Carga horária realizada"], column=2)
                if isinstance(cel_ch_ind.value, str) and ":" in cel_ch_ind.value:
                    cel_ch_ind.value = tempo_em_segundos(cel_ch_ind.value) / 86400.0
                atribuir_formula_com_cache(
                    planilha,
                    cel_ch_ind,
                    f"=SUM('Interações por encontro'!{col_ch_enc}:{col_ch_enc})",
                    mapa_cacheados,
                    number_format="[h]:mm:ss",
                )

    _estilizar_linhas_indicadores(planilha, estilos)
    aplicar_borda_externa_tabela(planilha)


def _vincular_formulas_custos(
    planilha,
    workbook,
    mapa_linhas: Dict[str, int],
    linhas_ref: Dict[str, int],
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Injeta vínculos entre a aba 'Custos' e as demais abas do workbook."""
    if "Indicadores" in workbook.sheetnames:
        mapa_ind = mapear_linhas_por_rotulo(workbook["Indicadores"])
        vinculos_ind = [
            ("Convidados a participar", linhas_ref["conv"], mapa_ind.get("Convidados a participar", 2)),
            ("Participantes totais", linhas_ref["tot"], mapa_ind.get("Participantes totais", 3)),
            ("Participantes certificados", linhas_ref["cert"], mapa_ind.get("Participantes certificados", 4)),
            ("Carga horária realizada", linhas_ref["ch_real"], mapa_ind.get("Carga horária realizada", 5)),
            ("Tempo médio de participação realizado", linhas_ref["tm_real"], mapa_ind.get("Tempo médio de participação", 6)),
        ]
        for rotulo, r_dest, r_orig in vinculos_ind:
            if rotulo in mapa_linhas:
                cel_dest = planilha.cell(row=r_dest, column=2)
                if rotulo == "Carga horária realizada" and isinstance(cel_dest.value, str) and ":" in cel_dest.value:
                    cel_dest.value = tempo_em_segundos(cel_dest.value) / 86400.0
                atribuir_formula_com_cache(planilha, cel_dest, f"=Indicadores!B{r_orig}", mapa_cacheados)
    else:
        if "Certificação" in workbook.sheetnames and "Convidados a participar" in mapa_linhas:
            cabs_cert = listar_cabecalhos(workbook["Certificação"])
            col_nome = encontrar_coluna(cabs_cert, exatos=("nome", "participante", "servidor"), case_insensitive=True, default="A", primeiro=True) or "A"
            atribuir_formula_com_cache(
                planilha,
                planilha.cell(row=linhas_ref["conv"], column=2),
                f"=MAX(0, COUNTA('Certificação'!{col_nome}:{col_nome}) - 1)",
                mapa_cacheados,
            )
        if "Interações por encontro" in workbook.sheetnames and "Carga horária realizada" in mapa_linhas:
            cabs_enc = listar_cabecalhos(workbook["Interações por encontro"])
            col_ch_enc = encontrar_coluna(cabs_enc, exatos=("CH Realizada", "CH realizada"))
            if col_ch_enc:
                cel_ch_custo = planilha.cell(row=linhas_ref["ch_real"], column=2)
                if isinstance(cel_ch_custo.value, str) and ":" in cel_ch_custo.value:
                    cel_ch_custo.value = tempo_em_segundos(cel_ch_custo.value) / 86400.0
                atribuir_formula_com_cache(
                    planilha,
                    cel_ch_custo,
                    f"=SUM('Interações por encontro'!{col_ch_enc}:{col_ch_enc})",
                    mapa_cacheados,
                    number_format="[h]:mm:ss",
                )

    if "Interações por encontro" in workbook.sheetnames and "Quantidade de encontros" in mapa_linhas:
        cabs_enc = listar_cabecalhos(workbook["Interações por encontro"])
        col_id = encontrar_coluna(cabs_enc, exatos=("id", "encontro", "data"), case_insensitive=True, default="A", primeiro=True) or "A"
        atribuir_formula_com_cache(
            planilha,
            planilha.cell(row=linhas_ref["encontros"], column=2),
            f"=MAX(0, COUNTA('Interações por encontro'!{col_id}:{col_id}) - 1)",
            mapa_cacheados,
        )

    if "Informações do Curso" in workbook.sheetnames and "Carga horária" in mapa_linhas:
        mapa_info = mapear_linhas_por_rotulo(workbook["Informações do Curso"])
        r_ch_info = mapa_info.get("Carga Horária", 3)
        atribuir_formula_com_cache(
            planilha,
            planilha.cell(row=linhas_ref["ch_prev"], column=2),
            f"='Informações do Curso'!$B${r_ch_info}/24",
            mapa_cacheados,
        )


def _estilizar_linhas_custos(
    planilha,
    estilos: Dict[str, Any],
    formulas_custos: Dict[str, str],
    mapa_cacheados: Optional[Dict[str, Dict[str, Any]]],
) -> None:
    """Injeta fórmulas derivadas de custo e aplica estilos/formatos numéricos em 'Custos'."""
    borda = borda_fina_cinza()
    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        cel_item = planilha.cell(row=num_linha, column=1)
        cel_val = planilha.cell(row=num_linha, column=2)
        aplicar_estilo_linha_chave_valor(cel_item, cel_val, cor_fundo, borda)

        item_nome = str(cel_item.value or "").strip()
        if item_nome in formulas_custos:
            atribuir_formula_com_cache(planilha, cel_val, formulas_custos[item_nome], mapa_cacheados)

        if "Custo" in item_nome:
            if not str(cel_val.value or "").startswith("="):
                num_moeda = converter_valor_numerico(cel_val.value, tokens_remover=("R$", "r$"))
                if num_moeda is not None:
                    cel_val.value = num_moeda
            cel_val.number_format = '"R$" #,##0.00'
            cel_val.font = Font(name="Calibri", size=11, bold=(item_nome == "Custo total"), color="000000")
        elif "Carga horária" in item_nome or "Tempo médio" in item_nome:
            if item_nome == "Carga horária realizada" and not str(cel_val.value or "").startswith("=") and isinstance(cel_val.value, str) and ":" in cel_val.value:
                cel_val.value = tempo_em_segundos(cel_val.value) / 86400.0
            cel_val.number_format = "[h]:mm:ss"
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")


def formatar_aba_custos(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Aplica formatação específica e refinada para a aba 'Custos', injetando fórmulas dinâmicas."""
    planilha.row_dimensions[1].height = 28
    mapa_linhas = mapear_linhas_por_rotulo(planilha)
    linhas_ref = {
        "conv": mapa_linhas.get("Convidados a participar", 2),
        "tot": mapa_linhas.get("Participantes totais", 3),
        "cert": mapa_linhas.get("Participantes certificados", 4),
        "custo": mapa_linhas.get("Custo total", 5),
        "encontros": mapa_linhas.get("Quantidade de encontros", 6),
        "ch_prev": mapa_linhas.get("Carga horária", 7),
        "ch_real": mapa_linhas.get("Carga horária realizada", 8),
        "tm_real": mapa_linhas.get("Tempo médio de participação realizado", mapa_linhas.get("Tempo médio de participação", 9)),
    }

    if workbook is not None:
        _vincular_formulas_custos(planilha, workbook, mapa_linhas, linhas_ref, mapa_cacheados)

    r_conv, r_tot, r_cert = linhas_ref["conv"], linhas_ref["tot"], linhas_ref["cert"]
    r_custo, r_encontros = linhas_ref["custo"], linhas_ref["encontros"]
    r_ch_prev, r_ch_real, r_tm_real = linhas_ref["ch_prev"], linhas_ref["ch_real"], linhas_ref["tm_real"]
    formulas_custos = {
        "Custo por convidado": f"=IF(B{r_conv}>0, B{r_custo}/B{r_conv}, 0)",
        "Custo por participante": f"=IF(B{r_tot}>0, B{r_custo}/B{r_tot}, 0)",
        "Custo por certificado": f"=IF(B{r_cert}>0, B{r_custo}/B{r_cert}, 0)",
        "Custo por encontro": f"=IF(B{r_encontros}>0, B{r_custo}/B{r_encontros}, 0)",
        "Custo por hora prevista": f"=IF(B{r_ch_prev}*24>0, B{r_custo}/(B{r_ch_prev}*24), 0)",
        "Custo por hora realizada": f"=IF(B{r_ch_real}*24>0, B{r_custo}/(B{r_ch_real}*24), IF(B{r_ch_prev}*24>0, B{r_custo}/(B{r_ch_prev}*24), 0))",
        "Custo por hora de participação média": f"=IF(B{r_tm_real}*24>0, B{r_custo}/(B{r_tm_real}*24), 0)",
    }
    _estilizar_linhas_custos(planilha, estilos, formulas_custos, mapa_cacheados)
    aplicar_borda_externa_tabela(planilha)


def _extrair_datas_encontros_workbook(workbook) -> Optional[List[str]]:
    """Extrai lista de datas a partir da aba 'Interações por encontro', se presente."""
    if "Interações por encontro" not in workbook.sheetnames:
        return None
    sheet_int = workbook["Interações por encontro"]
    col_data_idx = next(
        (c for c in range(1, sheet_int.max_column + 1) if str(sheet_int.cell(row=1, column=c).value).strip() == "Data"),
        None,
    )
    if col_data_idx is None:
        return None
    return [
        str(val).strip() if (val := sheet_int.cell(row=r, column=col_data_idx).value) is not None else ""
        for r in range(2, sheet_int.max_row + 1)
    ]


def _mesclar_cabecalhos_presencas(
    planilha,
    num_encontros: int,
    datas_encontros: Optional[List[str]],
    estilos: Dict[str, Any],
    inicio_encontros: int = 2,
) -> None:
    """Mescla cabeçalhos 'Encontro n — data' e aplica estilo da linha 1 na aba 'Presenças'."""
    for idx in range(1, num_encontros + 1):
        col_inicio = inicio_encontros + 2 * (idx - 1)
        col_fim = col_inicio + 1
        if col_fim > planilha.max_column:
            break
        data_str = str(datas_encontros[idx - 1] or "").strip() if datas_encontros and idx - 1 < len(datas_encontros) else ""
        titulo = f"Encontro {idx} — {data_str}" if data_str else f"Encontro {idx}"

        planilha.cell(row=1, column=col_inicio, value=titulo)
        planilha.cell(row=1, column=col_fim, value=None)

        faixa = f"{get_column_letter(col_inicio)}1:{get_column_letter(col_fim)}1"
        if not any(str(r) == faixa for r in planilha.merged_cells.ranges):
            planilha.merge_cells(start_row=1, start_column=col_inicio, end_row=1, end_column=col_fim)

    alinh_centro = alinhamento_central()
    for col_idx in range(1, planilha.max_column + 1):
        cel = planilha.cell(row=1, column=col_idx)
        cel.fill = estilos["cabecalho_fill"]
        cel.font = estilos["cabecalho_font"]
        cel.alignment = alinh_centro


def _estilizar_linhas_presencas(
    planilha,
    num_encontros: int,
    estilos: Dict[str, Any],
    inicio_encontros: int = 2,
) -> None:
    """Aplica zebra, formato [h]:mm:ss e destaque condicional por comparecimento na aba 'Presenças'."""
    alinh_esq = alinhamento_esquerda()
    alinh_centro = alinhamento_central()
    fonte_normal = Font(name="Calibri", size=11, color="000000")
    ultima_linha = planilha.max_row
    for idx in range(1, num_encontros + 1):
        col_dur_idx = inicio_encontros + 2 * (idx - 1)
        col_comp_idx = col_dur_idx + 1
        if ultima_linha < 2 or col_comp_idx > planilha.max_column:
            continue
        duracao = get_column_letter(col_dur_idx)
        status = get_column_letter(col_comp_idx)
        faixa = f"{duracao}2:{status}{ultima_linha}"
        for valor, texto, fundo_par, fundo_impar in (
            ("Presente", "168821", "DCF5E3", "F0FDF4"),
            ("Ausente", "C62828", "FFD6DC", "FFEBEE"),
            ("Justificado", "9C6500", "FDE9A4", "FEF3C7"),
        ):
            fonte = Font(color=texto, bold=valor == "Ausente", italic=valor == "Justificado")
            for paridade, fundo in enumerate((fundo_par, fundo_impar)):
                planilha.conditional_formatting.add(
                    faixa,
                    FormulaRule(
                        formula=[f'AND(TRIM(${status}2)="{valor}",{_paridade_visivel(2)}={paridade})'],
                        font=fonte,
                        fill=PatternFill(fill_type="solid", fgColor=fundo, bgColor=fundo),
                        stopIfTrue=True,
                    ),
                )

    col_nome = inicio_encontros - 1
    for num_linha in range(2, planilha.max_row + 1):
        cor_linha = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        for col_idx in range(1, planilha.max_column + 1):
            cel = planilha.cell(row=num_linha, column=col_idx)
            cel.fill = cor_linha
            cel.alignment = alinh_esq if col_idx == col_nome else alinh_centro

        for idx in range(1, num_encontros + 1):
            col_dur = inicio_encontros + 2 * (idx - 1)
            col_comp = col_dur + 1
            if col_comp > planilha.max_column:
                continue
            cel_dur = planilha.cell(row=num_linha, column=col_dur)
            cel_comp = planilha.cell(row=num_linha, column=col_comp)
            if cel_dur.value is not None:
                if isinstance(cel_dur.value, str) and ":" in cel_dur.value:
                    cel_dur.value = tempo_em_segundos(cel_dur.value) / 86400.0
                cel_dur.number_format = "[h]:mm:ss"

            cel_comp.font = fonte_normal
            cel_dur.font = fonte_normal


def _ajustar_larguras_presencas(planilha, num_encontros: int, inicio_encontros: int = 2) -> None:
    """Ajusta larguras das colunas da aba 'Presenças' considerando os títulos mesclados."""
    if inicio_encontros > 2:
        maior_id = max((len(str(c.value)) for c in planilha["A"] if c.value is not None), default=2)
        planilha.column_dimensions["A"].width = max(maior_id + 3, 6)

    col_nome_letra = get_column_letter(inicio_encontros - 1)
    maior_nome = max((len(str(c.value)) for c in planilha[col_nome_letra] if c.value is not None), default=0)
    planilha.column_dimensions[col_nome_letra].width = min(max(maior_nome + 3, 12), 50)

    def _tam_dur(val) -> int:
        return 8 if isinstance(val, (int, float)) else len(str(val or ""))

    for idx in range(1, num_encontros + 1):
        col_dur = inicio_encontros + 2 * (idx - 1)
        col_comp = col_dur + 1
        if col_comp > planilha.max_column:
            break
        titulo = str(planilha.cell(row=1, column=col_dur).value or "")
        maior_dur = max((_tam_dur(planilha.cell(row=r, column=col_dur).value) for r in range(2, planilha.max_row + 1)), default=8)
        maior_comp = max((len(str(planilha.cell(row=r, column=col_comp).value or "")) for r in range(2, planilha.max_row + 1)), default=8)

        min_w_dur = max(maior_dur + 3, 10)
        min_w_comp = max(maior_comp + 3, 11)
        w_total = max(len(titulo) + 3, min_w_dur + min_w_comp)
        w_dur = max(min_w_dur, math.ceil(w_total / 2))
        w_comp = max(min_w_comp, w_total - w_dur)

        planilha.column_dimensions[get_column_letter(col_dur)].width = w_dur
        planilha.column_dimensions[get_column_letter(col_comp)].width = w_comp


def formatar_aba_presencas(
    planilha,
    workbook,
    estilos: Dict[str, Any],
    datas_encontros: Optional[List[str]] = None,
):
    """
    Aplica formatação específica e refinada para a aba 'Presenças':
    - Mescla os títulos 'Encontro n' e 'Comparecimento n' em um título único por encontro contendo data.
    - Mantém setas de ordenação/filtro apenas nas colunas iniciais (ID e Nome).
    - Centraliza as colunas de duração e comparecimento e destaca ausências/justificativas.
    - Converte durações em tempo nativo do Excel ('[h]:mm:ss') e ajusta larguras.
    """
    if datas_encontros is None:
        datas_encontros = _extrair_datas_encontros_workbook(workbook)

    inicio_encontros = _inicio_encontros_presencas(planilha)
    num_encontros = (planilha.max_column - inicio_encontros + 1) // 2
    if num_encontros < 1:
        return

    _mesclar_cabecalhos_presencas(planilha, num_encontros, datas_encontros, estilos, inicio_encontros=inicio_encontros)
    planilha.auto_filter.filterColumn.clear()
    for col_idx in range(inicio_encontros, inicio_encontros + 2 * num_encontros):
        # colId começa em zero. Apenas ID e Nome exibem seta de filtro/ordenação.
        planilha.auto_filter.filterColumn.append(FilterColumn(colId=col_idx - 1, hiddenButton=True, showButton=False))
    _estilizar_linhas_presencas(planilha, num_encontros, estilos, inicio_encontros=inicio_encontros)
    _ajustar_larguras_presencas(planilha, num_encontros, inicio_encontros=inicio_encontros)
    _habilitar_ordenacao(planilha)
    aplicar_borda_externa_tabela(planilha)


def formatar_aba_participantes_palestra(planilha, estilos, workbook=None, mapa_cacheados=None):
    """
    Formata a aba 'Participantes' do relatório de Palestra:
    - Converte 'Tempo na Palestra' para tempo nativo [h]:mm:ss
    - Injeta fórmula dinâmica com cache XML em '% da Duração'
    - Aplica destaque visual condicional por Status ('Presente', 'Tempo insuficiente', 'Ausente')
    """
    cabs = listar_cabecalhos(planilha)
    col_tempo = encontrar_coluna(cabs, exatos=("Tempo", "Tempo na Palestra"))
    col_pct = encontrar_coluna(cabs, exatos=("% Duração", "% da Duração"))
    col_status = encontrar_coluna(cabs, exatos=("Status",))
    col_conv = encontrar_coluna(cabs, exatos=("Convidado",))

    mapa_info = (
        mapear_linhas_por_rotulo(workbook["Informações da Palestra"])
        if workbook is not None and "Informações da Palestra" in workbook.sheetnames
        else {}
    )
    r_dur_info = mapa_info.get("Duração Prevista", 5)

    for num_linha in range(2, planilha.max_row + 1):
        if col_tempo:
            cel_t = planilha[f"{col_tempo}{num_linha}"]
            if isinstance(cel_t.value, str) and ":" in cel_t.value:
                cel_t.value = tempo_em_segundos(cel_t.value) / 86400.0
            cel_t.number_format = "[h]:mm:ss"

        if col_pct and col_tempo and workbook is not None and "Informações da Palestra" in workbook.sheetnames:
            formula_pct = f"=IF('Informações da Palestra'!$B${r_dur_info}>0, ({col_tempo}{num_linha}*24)/'Informações da Palestra'!$B${r_dur_info}, 0)"
            atribuir_formula_com_cache(
                planilha,
                planilha[f"{col_pct}{num_linha}"],
                formula_pct,
                mapa_cacheados,
                number_format="0.0%",
                centralizar=True,
            )

    if col_status and planilha.max_row >= 2:
        faixa = f"{col_status}2:{col_status}{planilha.max_row}"
        for valor, cor_txt, fundo_par, fundo_impar, eh_italico in (
            ("Presente", "168821", "DCF5E3", "F0FDF4", False),
            ("Tempo insuficiente", "9C6500", "FDE9A4", "FEF3C7", True),
            ("Ausente", "C62828", "FFD6DC", "FFEBEE", False),
        ):
            fonte = Font(color=cor_txt, bold=(valor != "Presente"), italic=eh_italico)
            for paridade, fundo in enumerate((fundo_par, fundo_impar)):
                planilha.conditional_formatting.add(
                    faixa,
                    FormulaRule(
                        formula=[f'AND(TRIM(${col_status}2)="{valor}",{_paridade_visivel(2)}={paridade})'],
                        font=fonte,
                        fill=PatternFill(fill_type="solid", fgColor=fundo, bgColor=fundo),
                        stopIfTrue=True,
                    ),
                )

    if col_conv and planilha.max_row >= 2:
        faixa_conv = f"{col_conv}2:{col_conv}{planilha.max_row}"
        fonte_nao_conv = Font(color="155EEF", bold=True)
        for paridade, fundo in enumerate(("DBEAFE", "EFF6FF")):
            planilha.conditional_formatting.add(
                faixa_conv,
                FormulaRule(
                    formula=[f'AND(TRIM(${col_conv}2)="Não",{_paridade_visivel(2)}={paridade})'],
                    font=fonte_nao_conv,
                    fill=PatternFill(fill_type="solid", fgColor=fundo, bgColor=fundo),
                    stopIfTrue=True,
                ),
            )

    _habilitar_ordenacao(planilha, ajustar_largura=False)
    aplicar_borda_externa_tabela(planilha)


def formatar_aba_indicadores_palestra(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Formata a aba 'Indicadores' da Palestra com fórmulas dinâmicas e cache XML."""
    planilha.row_dimensions[1].height = 28
    mapa_linhas = mapear_linhas_por_rotulo(planilha)

    if workbook is not None and "Participantes" in workbook.sheetnames:
        ws_part = workbook["Participantes"]
        cabs_p = listar_cabecalhos(ws_part)
        col_nome = encontrar_coluna(cabs_p, exatos=("Nome",), default="A") or "A"
        col_tempo = encontrar_coluna(cabs_p, exatos=("Tempo", "Tempo na Palestra"), default="D") or "D"
        col_status = encontrar_coluna(cabs_p, exatos=("Status",), default="F") or "F"
        col_conv = encontrar_coluna(cabs_p, exatos=("Convidado",))
        col_cam = encontrar_coluna(cabs_p, exatos=("Câmera",), default="G") or "G"
        col_mic = encontrar_coluna(cabs_p, exatos=("Microfone",), default="H") or "H"
        col_maos = encontrar_coluna(cabs_p, exatos=("Mãos", "Mãos levantadas"), default="I") or "I"
        col_reac = encontrar_coluna(cabs_p, exatos=("Reações",), default="J") or "J"

        r_conv = mapa_linhas.get("Convidados / inscritos")
        r_tot = mapa_linhas.get("Participantes totais") or mapa_linhas.get("Participantes válidos")
        r_dur_prev = mapa_linhas.get("Duração prevista")
        r_tm = mapa_linhas.get("Tempo médio de participação")

        denom_uniao = f"MAX(0, COUNTA('Participantes'!{col_nome}:{col_nome}) - 1)"
        formula_conv = (
            f'=COUNTIF(\'Participantes\'!{col_conv}:{col_conv}, "Sim")'
            if col_conv
            else f"={denom_uniao}"
        )
        formulas: List[Tuple[str, bool, str]] = [
            ("Convidados / inscritos", True, formula_conv),
            ("Participantes totais", True, f'=COUNTIF(\'Participantes\'!{col_status}:{col_status}, "Presente")'),
            ("Entradas abaixo do tempo mínimo", True, f'=COUNTIF(\'Participantes\'!{col_status}:{col_status}, "Tempo insuficiente")'),
            ("Tempo médio de participação", True, f'=IFERROR(AVERAGEIF(\'Participantes\'!{col_status}:{col_status}, "Presente", \'Participantes\'!{col_tempo}:{col_tempo}), 0)'),
            ("Total de mãos levantadas", True, f"=SUM('Participantes'!{col_maos}:{col_maos})"),
            ("Total de reações", True, f"=SUM('Participantes'!{col_reac}:{col_reac})"),
        ]
        if col_conv:
            formulas.append((
                "Participantes não convidados",
                True,
                f'=COUNTIFS(\'Participantes\'!{col_conv}:{col_conv}, "Não", \'Participantes\'!{col_status}:{col_status}, "Presente")',
            ))
        if r_tot and "Taxa de comparecimento" in mapa_linhas:
            formula_taxa = f"=IF({denom_uniao}>0, B{r_tot}/{denom_uniao}, 0)"
            formulas.append(("Taxa de comparecimento", True, formula_taxa))
        if "Informações da Palestra" in workbook.sheetnames:
            mapa_info = mapear_linhas_por_rotulo(workbook["Informações da Palestra"])
            r_dur_info = mapa_info.get("Duração Prevista")
            if r_dur_info:
                formulas.append(("Duração prevista", True, f"='Informações da Palestra'!$B${r_dur_info}/24"))
        if r_dur_prev and r_tm:
            formulas.append(("Taxa média de retenção", True, f"=IF(B{r_dur_prev}>0, B{r_tm}/B{r_dur_prev}, 0)"))
        if r_tot:
            formulas.append(("Participações com Câmera", True, f'=IF(B{r_tot}>0, COUNTIFS(\'Participantes\'!{col_status}:{col_status}, "Presente", \'Participantes\'!{col_cam}:{col_cam}, "Sim")/B{r_tot}, 0)'))
            formulas.append(("Participações com Microfone", True, f'=IF(B{r_tot}>0, COUNTIFS(\'Participantes\'!{col_status}:{col_status}, "Presente", \'Participantes\'!{col_mic}:{col_mic}, "Sim")/B{r_tot}, 0)'))

        for rotulo, condicao, formula in formulas:
            if condicao and rotulo in mapa_linhas:
                atribuir_formula_com_cache(planilha, planilha.cell(row=mapa_linhas[rotulo], column=2), formula, mapa_cacheados)

    borda = borda_fina_cinza()
    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        cel_ind = planilha.cell(row=num_linha, column=1)
        cel_res = planilha.cell(row=num_linha, column=2)
        aplicar_estilo_linha_chave_valor(cel_ind, cel_res, cor_fundo, borda)

        ind_nome = str(cel_ind.value or "")
        if any(termo in ind_nome for termo in ("Taxa", "Participações", "%")):
            cel_res.number_format = "0.0%"
            cel_res.font = Font(name="Calibri", size=11, bold=True, color="000000")
        elif any(termo in ind_nome for termo in ("Duração", "Tempo médio")):
            cel_res.number_format = "[h]:mm:ss"
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_res.number_format = "0"
            cel_res.font = Font(name="Calibri", size=11, bold=False, color="000000")

    aplicar_borda_externa_tabela(planilha)


def formatar_aba_uorg_palestra(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Formata a aba 'Participação por UORG' da Palestra com fórmulas dinâmicas."""
    sem_borda = Border()
    for col_idx in range(1, planilha.max_column + 1):
        planilha.cell(row=1, column=col_idx).border = sem_borda

    cabs = listar_cabecalhos(planilha)
    col_uorg_dest = encontrar_coluna(cabs, exatos=("UORG",), default="A") or "A"
    col_qtd = encontrar_coluna(cabs, exatos=("Participantes totais", "Participantes válidos"), default="B") or "B"
    col_pct = encontrar_coluna(cabs, exatos=("% do Total",), default="C") or "C"

    r_tot_ind = None
    col_uorg_p = "B"
    col_status_p = "F"
    if workbook is not None:
        if "Indicadores" in workbook.sheetnames:
            mapa_ind_uorg = mapear_linhas_por_rotulo(workbook["Indicadores"])
            r_tot_ind = mapa_ind_uorg.get("Participantes totais") or mapa_ind_uorg.get("Participantes válidos")
        if "Participantes" in workbook.sheetnames:
            cabs_p = listar_cabecalhos(workbook["Participantes"])
            col_uorg_p = encontrar_coluna(cabs_p, exatos=("UORG",), default="B") or "B"
            col_status_p = encontrar_coluna(cabs_p, exatos=("Status",), default="F") or "F"

    for num_linha in range(2, planilha.max_row + 1):
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        for col_idx in range(1, planilha.max_column + 1):
            cel = planilha.cell(row=num_linha, column=col_idx)
            cel.fill = cor_fundo
            cel.border = sem_borda
            cel.alignment = alinhamento_esquerda() if get_column_letter(col_idx) == col_uorg_dest else alinhamento_central()

        if workbook is not None and "Participantes" in workbook.sheetnames:
            atribuir_formula_com_cache(
                planilha,
                planilha[f"{col_qtd}{num_linha}"],
                f'=COUNTIFS(\'Participantes\'!{col_uorg_p}:{col_uorg_p}, {col_uorg_dest}{num_linha}, \'Participantes\'!{col_status_p}:{col_status_p}, "Presente")',
                mapa_cacheados,
                number_format="0",
                centralizar=True,
            )
            if r_tot_ind:
                atribuir_formula_com_cache(
                    planilha,
                    planilha[f"{col_pct}{num_linha}"],
                    f"=IF(Indicadores!$B${r_tot_ind}>0, {col_qtd}{num_linha}/Indicadores!$B${r_tot_ind}, 0)",
                    mapa_cacheados,
                    number_format="0.0%",
                    centralizar=True,
                )

    _habilitar_ordenacao(planilha)
    aplicar_borda_externa_tabela(planilha)


def formatar_aba_custos_palestra(planilha, estilos, workbook=None, mapa_cacheados=None):
    """Formata a aba 'Custos' da Palestra com vínculos dinâmicos a Indicadores e cache XML."""
    planilha.row_dimensions[1].height = 28
    mapa_linhas = mapear_linhas_por_rotulo(planilha)

    if workbook is not None and "Indicadores" in workbook.sheetnames:
        mapa_ind = mapear_linhas_por_rotulo(workbook["Indicadores"])
        for rotulo in (
            "Convidados / inscritos",
            "Participantes totais",
            "Duração prevista",
            "Duração realizada",
            "Tempo médio de participação",
        ):
            if rotulo in mapa_linhas and rotulo in mapa_ind:
                atribuir_formula_com_cache(
                    planilha,
                    planilha.cell(row=mapa_linhas[rotulo], column=2),
                    f"=Indicadores!B{mapa_ind[rotulo]}",
                    mapa_cacheados,
                )

    r_conv = mapa_linhas.get("Convidados / inscritos")
    r_tot = mapa_linhas.get("Participantes totais") or mapa_linhas.get("Participantes válidos", 2)
    r_custo = mapa_linhas.get("Custo total", 3)
    r_dur_prev = mapa_linhas.get("Duração prevista", 4)
    r_dur_real = mapa_linhas.get("Duração realizada", 5)
    r_tm = mapa_linhas.get("Tempo médio de participação", 6)

    formulas_custos: Dict[str, str] = {
        "Custo por participante": f"=IF(B{r_tot}>0, B{r_custo}/B{r_tot}, 0)",
        "Custo por participante válido": f"=IF(B{r_tot}>0, B{r_custo}/B{r_tot}, 0)",
        "Custo por hora prevista": f"=IF(B{r_dur_prev}*24>0, B{r_custo}/(B{r_dur_prev}*24), 0)",
        "Custo por hora realizada": f"=IF(B{r_dur_real}*24>0, B{r_custo}/(B{r_dur_real}*24), IF(B{r_dur_prev}*24>0, B{r_custo}/(B{r_dur_prev}*24), 0))",
        "Custo por hora de participação média": f"=IF(B{r_tm}*24>0, B{r_custo}/(B{r_tm}*24), 0)",
    }
    if r_conv:
        formulas_custos["Custo por convidado"] = f"=IF(B{r_conv}>0, B{r_custo}/B{r_conv}, 0)"

    borda = borda_fina_cinza()
    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]
        cel_item = planilha.cell(row=num_linha, column=1)
        cel_val = planilha.cell(row=num_linha, column=2)
        aplicar_estilo_linha_chave_valor(cel_item, cel_val, cor_fundo, borda)

        item_nome = str(cel_item.value or "").strip()
        if item_nome in formulas_custos:
            atribuir_formula_com_cache(planilha, cel_val, formulas_custos[item_nome], mapa_cacheados)

        if "Custo" in item_nome:
            if not str(cel_val.value or "").startswith("="):
                num_moeda = converter_valor_numerico(cel_val.value, tokens_remover=("R$", "r$"))
                if num_moeda is not None:
                    cel_val.value = num_moeda
            cel_val.number_format = '"R$" #,##0.00'
            cel_val.font = Font(name="Calibri", size=11, bold=(item_nome == "Custo total"), color="000000")
        elif any(termo in item_nome for termo in ("Duração", "Tempo médio")):
            cel_val.number_format = "[h]:mm:ss"
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")
        else:
            cel_val.number_format = "0"
            cel_val.font = Font(name="Calibri", size=11, bold=False, color="000000")

    aplicar_borda_externa_tabela(planilha)
