"""Estilos base OpenPyXL, formatação geral do workbook, cache XML e exportação Excel."""

import io
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from core.caminhos import (
    abrir_arquivo,
    caminho_estendido,
    garantir_diretorio,
    sanitizar_nome_arquivo,
)
from core.presenca.abas_participacao import ID_PARTICIPANTE
from core.presenca.excel_abas import (
    formatar_aba_certificacao,
    formatar_aba_custos,
    formatar_aba_custos_palestra,
    formatar_aba_indicadores,
    formatar_aba_indicadores_palestra,
    formatar_aba_interacoes_encontro,
    formatar_aba_interacoes_participante,
    formatar_aba_participantes_palestra,
    formatar_aba_presencas,
    formatar_aba_uorg_palestra,
)
from core.presenca.excel_helpers import aplicar_borda_externa_tabela, borda_fina_cinza


def criar_estilos() -> Dict[str, Any]:
    """Estilos visuais do Excel idênticos aos definidos no notebook."""
    return {
        "cabecalho_fill": PatternFill(fill_type="solid", fgColor="1F4E78"),
        "cabecalho_font": Font(color="FFFFFF", bold=True),
        "linha_par": PatternFill(fill_type="solid", fgColor="F2F2F2"),
        "linha_impar": PatternFill(fill_type="solid", fgColor="FFFFFF"),
        "apto_fill": PatternFill(start_color="DCF5E3", end_color="DCF5E3", fill_type="solid"),
        "apto_fill_par": PatternFill(start_color="DCF5E3", end_color="DCF5E3", fill_type="solid"),
        "apto_fill_impar": PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid"),
        "apto_font": Font(color="168821", bold=True),
        "nao_apto_fill": PatternFill(start_color="FFD6DC", end_color="FFD6DC", fill_type="solid"),
        "nao_apto_fill_par": PatternFill(start_color="FFD6DC", end_color="FFD6DC", fill_type="solid"),
        "nao_apto_fill_impar": PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid"),
        "nao_apto_font": Font(color="C62828", bold=True),
    }


def alinhar_colunas(planilha):
    """Aplica alinhamentos e formatos de números (como %) nas células."""
    for celula in planilha[1]:
        celula.alignment = Alignment(horizontal="center", vertical="center")

    for num_linha in range(2, planilha.max_row + 1):
        for celula in planilha[num_linha]:
            nome_col = str(planilha.cell(row=1, column=celula.column).value)
            if (
                nome_col in (
                    "Presenças",
                    "Qtd Presenças",
                    "Quantidade de presenças",
                    "Câmera",
                    "Presenças com câmera",
                    "Microfone",
                    "Presenças com microfone",
                    "Mãos levantadas",
                    "Mãos",
                    "Total Reações",
                    "Quantidade de reações",
                    "ID",
                    "Data",
                    "Carga horária",
                    "Carga horária realizada",
                    "CH Realizada",
                    "Tempo médio de participação",
                    "Tempo Médio",
                    "Presentes",
                    "Ligou a câmera",
                    "Ligou o microfone",
                    "Levantou a mão",
                    "Reações",
                    "CH Total",
                    "Tempo",
                    "Tempo na Palestra",
                    "% Duração",
                    "% da Duração",
                    "Status",
                    "Convidado",
                    "Participantes totais",
                    "Participantes válidos",
                    "% do Total",
                )
                or nome_col.startswith("Encontro ")
                or nome_col.startswith("Comparecimento")
                or nome_col.startswith("Apto")
            ):
                celula.alignment = Alignment(horizontal="center", vertical="center")
                if nome_col in ("% Duração", "% da Duração"):
                    celula.number_format = "0.0%"
                elif nome_col == "% do Total":
                    celula.number_format = "0.0%"
                elif nome_col in ("Tempo", "Tempo na Palestra"):
                    celula.number_format = "[h]:mm:ss"
            elif nome_col == "% da CH Total":
                celula.alignment = Alignment(horizontal="center", vertical="center")
                celula.number_format = "0.00%"
            elif nome_col in ("% Câmera", "% Microfone", "Cobertura da câmera", "Cobertura do microfone"):
                celula.alignment = Alignment(horizontal="center", vertical="center")
                if isinstance(celula.value, (int, float)):
                    if (celula.value * 100).is_integer():
                        celula.number_format = "0%"
                    else:
                        celula.number_format = "0.0%"
                else:
                    try:
                        v = float(str(celula.value).replace("%", "").strip().replace(",", "."))
                        if v > 1.0:
                            v = v / 100.0
                        celula.value = v
                        celula.number_format = "0.0%"
                    except Exception:
                        pass
            elif nome_col in ("Configuração", "Valor", "Resultado"):
                celula.alignment = Alignment(horizontal="center", vertical="center")
            elif nome_col in ("Observação", "Indicador", "Item"):
                celula.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                celula.alignment = Alignment(horizontal="left", vertical="center")


def formatar_linhas(planilha, estilos):
    """Aplica cores, zebras e bordas."""
    colunas_apto = set()
    colunas_comparecimento = {}

    for celula in planilha[1]:
        nome = str(celula.value)
        if nome.startswith("Apto"):
            colunas_apto.add(celula.column)
        elif nome.startswith("Comparecimento "):
            num_encontro = nome.replace("Comparecimento ", "")
            for outra in planilha[1]:
                if outra.value in (f"Encontro {num_encontro}", f"Dia {num_encontro}"):
                    colunas_comparecimento[celula.column] = outra.column
                    break

    for num_linha, linha in enumerate(planilha.iter_rows(min_row=2), start=2):
        eh_par = num_linha % 2 == 0
        cor_linha = estilos["linha_par"] if eh_par else estilos["linha_impar"]
        for celula in linha:
            celula.fill = cor_linha
            if celula.column not in colunas_apto:
                continue

            if celula.value == "APTO":
                celula.fill = estilos.get("apto_fill_par" if eh_par else "apto_fill_impar", estilos["apto_fill"])
                celula.font = estilos["apto_font"]
            elif celula.value == "NÃO APTO":
                celula.fill = estilos.get("nao_apto_fill_par" if eh_par else "nao_apto_fill_impar", estilos["nao_apto_fill"])
                celula.font = estilos["nao_apto_font"]

    for num_linha in range(2, planilha.max_row + 1):
        for col_comp, col_encontro in colunas_comparecimento.items():
            cel_comp = planilha.cell(row=num_linha, column=col_comp)
            cel_encontro = planilha.cell(row=num_linha, column=col_encontro)
            if str(cel_comp.value).strip().upper() == "AUSENTE":
                cel_comp.font = Font(bold=True)
                cel_encontro.font = Font(bold=True)


def formatar_aba_informacoes(planilha, estilos):
    """Aplica formatação específica e refinada para a aba 'Informações do Curso'."""
    borda_celula = borda_fina_cinza()
    planilha.row_dimensions[1].height = 28

    for num_linha in range(2, planilha.max_row + 1):
        planilha.row_dimensions[num_linha].height = 24
        cor_fundo = estilos["linha_par"] if num_linha % 2 == 0 else estilos["linha_impar"]

        cel_item = planilha.cell(row=num_linha, column=1)
        cel_conf = planilha.cell(row=num_linha, column=2)
        cel_obs = planilha.cell(row=num_linha, column=3)

        for cel in (cel_item, cel_conf, cel_obs):
            cel.fill = cor_fundo
            cel.border = borda_celula

        cel_item.font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
        cel_item.alignment = Alignment(horizontal="left", vertical="center")

        item_nome = str(cel_item.value or "")

        # Formata porcentagens como número nativo do Excel com formatação percentual ("0%").
        # Isso elimina completamente o aviso do Excel:
        # "O número nesta célula é formatado como texto ou preenchido por um apóstrofo".
        if "Percentual" in item_nome:
            try:
                val_limpo = str(cel_conf.value or "").replace("%", "").strip().replace(",", ".")
                num_pct = float(val_limpo)
                if num_pct > 1.0:
                    num_pct = num_pct / 100.0
                cel_conf.value = num_pct
                if (num_pct * 100).is_integer():
                    cel_conf.number_format = "0%"
                else:
                    cel_conf.number_format = "0.0%"
            except (ValueError, TypeError):
                pass
        elif "Carga Horária" in item_nome or "Duração Prevista" in item_nome:
            try:
                val_limpo = str(cel_conf.value or "").replace("horas", "").replace("hora", "").strip().replace(",", ".")
                num_ch = float(val_limpo)
                cel_conf.value = int(num_ch) if num_ch.is_integer() else num_ch
                if num_ch == 1:
                    cel_conf.number_format = '0" hora"'
                elif num_ch.is_integer():
                    cel_conf.number_format = '0" horas"'
                else:
                    cel_conf.number_format = '0.0" horas"'
            except (ValueError, TypeError):
                pass

        cel_conf.alignment = Alignment(horizontal="center", vertical="center")
        cel_conf.font = Font(name="Calibri", size=11, bold=False, color="000000")

        cel_obs.font = Font(name="Calibri", size=10, italic=False, color="333333")
        cel_obs.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    aplicar_borda_externa_tabela(planilha)


def ajustar_largura_colunas(planilha):
    """Ajusta automaticamente a largura de cada coluna."""
    if planilha.title in ("Informações do Curso", "Informações da Palestra"):
        for coluna in planilha.columns:
            letra = coluna[0].column_letter
            maior = 0
            for c in coluna:
                if c.value is None:
                    continue
                # Se for porcentagem numérica (ex: 0.75), calcula o tamanho baseado na representação formatada (ex: '75%')
                rot_a = str(planilha.cell(row=c.row, column=1).value or "")
                if isinstance(c.value, float) and "Percentual" in rot_a:
                    tam = len(f"{int(c.value * 100)}%")
                elif isinstance(c.value, (int, float)) and ("Carga Horária" in rot_a or "Duração Prevista" in rot_a):
                    tam = len(f"{int(c.value)} horas")
                else:
                    tam = len(str(c.value))
                if tam > maior:
                    maior = tam

            if letra == "A":
                planilha.column_dimensions[letra].width = max(maior + 4, 38)
            elif letra == "B":
                # Adapta dinamicamente ao maior valor (ex: nome do curso longo), evitando corte de texto
                planilha.column_dimensions[letra].width = max(maior + 6, 32)
            elif letra == "C":
                planilha.column_dimensions[letra].width = min(max(maior + 4, 50), 75)
        return

    if planilha.title in ("Indicadores", "Custos", "Presenças"):
        if planilha.title in ("Indicadores", "Custos"):
            maior = max((len(str(c.value)) for c in planilha["A"] if c.value is not None), default=30)
            planilha.column_dimensions["A"].width = max(maior + 4, 38)
            planilha.column_dimensions["B"].width = 24
        return

    if planilha.title == "Participação por UORG":
        col_uorg = "B" if str(planilha.cell(1, 1).value or "").strip() == ID_PARTICIPANTE else "A"
        if col_uorg == "B":
            maior_id = max((len(str(c.value)) for c in planilha["A"] if c.value is not None), default=2)
            planilha.column_dimensions["A"].width = max(maior_id + 3, 6)
            planilha.column_dimensions["C"].width = 20
            planilha.column_dimensions["D"].width = 14
        else:
            planilha.column_dimensions["B"].width = 20
            planilha.column_dimensions["C"].width = 14
        maior_uorg = max((len(str(c.value)) for c in planilha[col_uorg] if c.value is not None), default=12)
        planilha.column_dimensions[col_uorg].width = min(max(maior_uorg + 3, 16), 55)
        return

    if planilha.title == "Participantes":
        ajustar_larguras_participantes_palestra(planilha)
        return

    for coluna in planilha.columns:
        cab = str(coluna[0].value or "").strip()
        maior = max((len(str(c.value)) for c in coluna if c.value is not None), default=0)
        letra = coluna[0].column_letter
        largura = min(maior + 3, 50)
        min_largura = 6 if cab == ID_PARTICIPANTE else 12
        planilha.column_dimensions[letra].width = max(largura, min_largura)


def ajustar_larguras_participantes_palestra(planilha) -> None:
    """
    Compacta horizontalmente a aba 'Participantes' da Palestra mantendo
    todos os títulos do cabeçalho em uma única linha (sem quebra de linha)
    e sem cortar informações das células.
    """
    alinh_cab = Alignment(horizontal="center", vertical="center", wrap_text=False)

    for col_idx in range(1, planilha.max_column + 1):
        cel_cab = planilha.cell(row=1, column=col_idx)
        cel_cab.alignment = alinh_cab
        cab = str(cel_cab.value or "").strip()
        letra = get_column_letter(col_idx)

        if cab in ("Tempo", "Tempo na Palestra"):
            maior_dado = 8  # formato "00:00:00"
        elif cab in ("% Duração", "% da Duração"):
            maior_dado = 6  # formato "100.0%"
        else:
            maior_dado = max(
                (len(str(planilha.cell(row=r, column=col_idx).value or "")) for r in range(2, planilha.max_row + 1)),
                default=0,
            )

        largura = min(max(len(cab) + 3.0, maior_dado + 2.5), 55.0)
        planilha.column_dimensions[letra].width = max(largura, 7.5)


def formatar_cabecalho(planilha, estilos):
    """Estiliza linha de cabeçalho."""
    for celula in planilha[1]:
        celula.fill = estilos["cabecalho_fill"]
        celula.font = estilos["cabecalho_font"]


def formatar_workbook(
    workbook,
    datas_encontros: Optional[List[str]] = None,
    mapa_valores_cacheados: Optional[Dict[str, Dict[str, Any]]] = None,
):
    """Aplica formatação a todas as abas da planilha na ordem correta de dependências."""
    estilos = criar_estilos()

    # 1. Aplica formatações gerais básicas (cabeçalho, linhas zebradas, alinhamento, larguras)
    for sheet in workbook.worksheets:
        formatar_cabecalho(sheet, estilos)
        formatar_linhas(sheet, estilos)
        alinhar_colunas(sheet)
        ajustar_largura_colunas(sheet)

    # 2. Formatações específicas por aba com vínculos e fórmulas dinâmicas
    if "Informações do Curso" in workbook.sheetnames:
        formatar_aba_informacoes(workbook["Informações do Curso"], estilos)

    if "Presenças" in workbook.sheetnames:
        formatar_aba_presencas(workbook["Presenças"], workbook, estilos, datas_encontros=datas_encontros)

    if "Certificação" in workbook.sheetnames:
        formatar_aba_certificacao(
            workbook["Certificação"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Interações por participante" in workbook.sheetnames:
        formatar_aba_interacoes_participante(
            workbook["Interações por participante"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Indicadores" in workbook.sheetnames:
        formatar_aba_indicadores(
            workbook["Indicadores"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Interações por encontro" in workbook.sheetnames:
        formatar_aba_interacoes_encontro(
            workbook["Interações por encontro"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Custos" in workbook.sheetnames:
        formatar_aba_custos(
            workbook["Custos"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    for sheet in workbook.worksheets:
        aplicar_borda_externa_tabela(sheet)


def injetar_valores_cacheados_xml(
    caminho_xlsx: Union[str, Path],
    mapa_celulas_valores: Dict[str, Dict[str, Any]],
):
    """
    Injeta valores pré-calculados pelo Python nas tags <v> do arquivo Excel (.xlsx),
    garantindo que bibliotecas que realizam leitura sem avaliar fórmulas (como pandas
    e openpyxl em modo data_only) leiam os resultados corretos sem quebrar o pipeline,
    ao mesmo tempo em que preserva as fórmulas dinâmicas para recálculo no Microsoft Excel.
    """
    if not mapa_celulas_valores:
        return

    try:
        with abrir_arquivo(caminho_xlsx, "rb") as f:
            conteudo = f.read()

        buf_in = io.BytesIO(conteudo)
        buf_out = io.BytesIO()

        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        ET.register_namespace("", ns)

        with zipfile.ZipFile(buf_in, "r") as zin, zipfile.ZipFile(buf_out, "w") as zout:
            wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
            sheets = wb_xml.findall(f".//{{{ns}}}sheet")
            mapa_abas = {}
            for idx, s in enumerate(sheets, start=1):
                mapa_abas[s.get("name")] = f"xl/worksheets/sheet{idx}.xml"

            for item in zin.infolist():
                data = zin.read(item.filename)
                for nome_aba, arq_xml in mapa_abas.items():
                    if item.filename == arq_xml and nome_aba in mapa_celulas_valores:
                        celulas = mapa_celulas_valores[nome_aba]
                        root = ET.fromstring(data)
                        modificado = False
                        for c in root.findall(f".//{{{ns}}}c"):
                            coord = c.get("r")
                            if coord in celulas:
                                val = celulas[coord]
                                if val is not None:
                                    is_num = isinstance(val, (int, float))
                                    if is_num:
                                        if "t" in c.attrib:
                                            del c.attrib["t"]
                                    else:
                                        c.set("t", "str")
                                    v_el = c.find(f"{{{ns}}}v")
                                    if v_el is None:
                                        v_el = ET.SubElement(c, f"{{{ns}}}v")
                                    v_el.text = str(val)
                                    modificado = True
                        if modificado:
                            data = ET.tostring(root, xml_declaration=True, encoding="utf-8")
                zout.writestr(item, data)

        with abrir_arquivo(caminho_xlsx, "wb") as f:
            f.write(buf_out.getvalue())
    except Exception:
        pass


def exportar_excel(
    relatorio: pd.DataFrame,
    caminho_saida: Any,
    df_presencas: Optional[pd.DataFrame] = None,
    df_informacoes: Optional[pd.DataFrame] = None,
    df_interacoes_participante: Optional[pd.DataFrame] = None,
    df_interacoes_encontro: Optional[pd.DataFrame] = None,
    df_indicadores: Optional[pd.DataFrame] = None,
    df_custos: Optional[pd.DataFrame] = None,
    datas_encontros: Optional[List[str]] = None,
):
    """
    Salva planilha formatada contendo:
    - Aba principal 'Certificação'
    - Aba detalhada 'Presenças'
    - Aba 'Interações por participante'
    - Aba 'Interações por encontro'
    - Aba 'Indicadores'
    - Aba 'Custos'
    - Aba informativa 'Informações do Curso'
    """
    if isinstance(caminho_saida, pd.DataFrame) and df_presencas is not None:
        aba_presencas = caminho_saida
        caminho_alvo = Path(df_presencas)
    elif isinstance(caminho_saida, (str, Path)):
        caminho_alvo = Path(caminho_saida)
        aba_presencas = df_presencas
    else:
        caminho_alvo = Path(caminho_saida)
        aba_presencas = None

    if datas_encontros is None and df_interacoes_encontro is not None and "Data" in df_interacoes_encontro.columns:
        datas = df_interacoes_encontro.sort_values("ID") if "ID" in df_interacoes_encontro else df_interacoes_encontro
        datas_encontros = [str(d).strip() if pd.notna(d) else "" for d in datas["Data"]]

    nome_seguro = sanitizar_nome_arquivo(caminho_alvo.stem) + caminho_alvo.suffix
    caminho_alvo = caminho_alvo.parent / nome_seguro
    garantir_diretorio(caminho_alvo.parent)

    def _gravar(caminho_final):
        mapa_valores_cacheados = {}
        with pd.ExcelWriter(caminho_final, engine="openpyxl") as writer:
            relatorio.to_excel(writer, sheet_name="Certificação", index=False)
            if aba_presencas is not None and not aba_presencas.empty:
                aba_presencas.to_excel(writer, sheet_name="Presenças", index=False)
            if df_interacoes_participante is not None and not df_interacoes_participante.empty:
                df_interacoes_participante.to_excel(writer, sheet_name="Interações por participante", index=False)
            if df_interacoes_encontro is not None and not df_interacoes_encontro.empty:
                df_interacoes_encontro.to_excel(writer, sheet_name="Interações por encontro", index=False)
            if df_indicadores is not None and not df_indicadores.empty:
                df_indicadores.to_excel(writer, sheet_name="Indicadores", index=False)
            if df_custos is not None and not df_custos.empty:
                df_custos.to_excel(writer, sheet_name="Custos", index=False)
            if df_informacoes is not None and not df_informacoes.empty:
                df_informacoes.to_excel(writer, sheet_name="Informações do Curso", index=False)
            formatar_workbook(
                writer.book,
                datas_encontros=datas_encontros,
                mapa_valores_cacheados=mapa_valores_cacheados,
            )

        # Injeta valores pré-calculados nas tags <v> do arquivo gerado
        injetar_valores_cacheados_xml(caminho_final, mapa_valores_cacheados)

    try:
        _gravar(caminho_alvo)
    except (FileNotFoundError, OSError):
        # Fallback para caminho estendido do Windows (\\?\) caso o caminho ultrapasse MAX_PATH
        caminho_ext = caminho_estendido(caminho_alvo)
        _gravar(caminho_ext)


def formatar_workbook_palestra(
    workbook,
    mapa_valores_cacheados: Optional[Dict[str, Dict[str, Any]]] = None,
):
    """Aplica formatação e fórmulas dinâmicas às abas do relatório de Palestra."""
    estilos = criar_estilos()

    for sheet in workbook.worksheets:
        formatar_cabecalho(sheet, estilos)
        formatar_linhas(sheet, estilos)
        alinhar_colunas(sheet)
        ajustar_largura_colunas(sheet)

    if "Informações da Palestra" in workbook.sheetnames:
        formatar_aba_informacoes(workbook["Informações da Palestra"], estilos)

    if "Participantes" in workbook.sheetnames:
        formatar_aba_participantes_palestra(
            workbook["Participantes"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Indicadores" in workbook.sheetnames:
        formatar_aba_indicadores_palestra(
            workbook["Indicadores"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Participação por UORG" in workbook.sheetnames:
        formatar_aba_uorg_palestra(
            workbook["Participação por UORG"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    if "Custos" in workbook.sheetnames:
        formatar_aba_custos_palestra(
            workbook["Custos"],
            estilos,
            workbook=workbook,
            mapa_cacheados=mapa_valores_cacheados,
        )

    for sheet in workbook.worksheets:
        aplicar_borda_externa_tabela(sheet)


def exportar_excel_palestra(
    caminho_saida: Union[str, Path],
    df_indicadores: pd.DataFrame,
    df_participantes: pd.DataFrame,
    df_uorg: Optional[pd.DataFrame] = None,
    df_custos: Optional[pd.DataFrame] = None,
    df_informacoes: Optional[pd.DataFrame] = None,
) -> Path:
    """Salva o relatório Excel formatado de uma Palestra com 4 a 5 abas e cache XML."""
    caminho_alvo = Path(caminho_saida)
    nome_seguro = sanitizar_nome_arquivo(caminho_alvo.stem) + caminho_alvo.suffix
    caminho_alvo = caminho_alvo.parent / nome_seguro
    garantir_diretorio(caminho_alvo.parent)

    def _gravar(caminho_final):
        mapa_valores_cacheados: Dict[str, Dict[str, Any]] = {}
        with pd.ExcelWriter(caminho_final, engine="openpyxl") as writer:
            df_participantes.to_excel(writer, sheet_name="Participantes", index=False)
            df_indicadores.to_excel(writer, sheet_name="Indicadores", index=False)
            if df_uorg is not None:
                df_uorg.to_excel(writer, sheet_name="Participação por UORG", index=False)
            if df_custos is not None and not df_custos.empty:
                df_custos.to_excel(writer, sheet_name="Custos", index=False)
            if df_informacoes is not None and not df_informacoes.empty:
                df_informacoes.to_excel(writer, sheet_name="Informações da Palestra", index=False)

            formatar_workbook_palestra(
                writer.book,
                mapa_valores_cacheados=mapa_valores_cacheados,
            )

        injetar_valores_cacheados_xml(caminho_final, mapa_valores_cacheados)

    try:
        _gravar(caminho_alvo)
    except (FileNotFoundError, OSError):
        _gravar(caminho_estendido(caminho_alvo))

    return caminho_alvo
