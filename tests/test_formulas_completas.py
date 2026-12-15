"""
Testes específicos para validação das fórmulas dinâmicas e formatação condicional
em todas as abas da planilha do relatório de presenças (modelo híbrido Python + Excel).
"""

import os
import unittest
from datetime import timedelta
from pathlib import Path
import tempfile
import pandas as pd
import openpyxl

from core.presenca import (
    criar_aba_presencas,
    criar_aba_informacoes_curso,
    criar_aba_interacoes_participante,
    criar_aba_interacoes_encontro,
    criar_aba_indicadores,
    criar_aba_custos,
    organizar_colunas,
    exportar_excel,
)
from core.certificados import carregar_relatorio_presenca, filtrar_aptos
from core.presenca.pipeline import carregar_matriz_presencas


class TestFormulasCompletas(unittest.TestCase):

    def setUp(self):
        temporario = tempfile.TemporaryDirectory()
        self.addCleanup(temporario.cleanup)
        self.temp_dir = Path(temporario.name)
        self.saida_excel = self.temp_dir / "Relatorio_Formulas_Teste.xlsx"

        self.config = {
            "NOME_DO_CURSO": "Curso de Teste Fórmulas",
            "CARGA_HORARIA": 10,
            "CUSTO_TOTAL_EM_REAIS": 2000.00,
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 20,
        }

        # 3 participantes:
        # 1. Ana: 2 encontros, 8h total -> APTO
        # 2. Beto: 1 encontro, 4h total -> NÃO APTO
        # 3. Caio: 0 encontros, 0h total -> NÃO APTO
        self.relatorio = pd.DataFrame({
            "Nome": ["Ana Silva", "Beto Souza", "Caio Lima"],
            "UORG": ["DIR", "SGP", "DITEC"],
            "Email": ["ana@teste.gov.br", "beto@teste.gov.br", "caio@teste.gov.br"],
            "Encontro 1": ["04:00:00", "04:00:00", "00:00:00"],
            "Comparecimento 1": ["Presente", "Presente", "Ausente"],
            "Encontro 2": ["04:00:00", "00:00:00", "00:00:00"],
            "Comparecimento 2": ["Presente", "Ausente", "Ausente"],
            "Presenças": [2, 1, 0],
            "CH Total": ["8:00:00", "4:00:00", "0:00:00"],
            "% da CH Total": [0.8, 0.4, 0.0],
            "Apto por CH": ["APTO", "NÃO APTO", "NÃO APTO"],
            "Apto por Presença": ["APTO", "NÃO APTO", "NÃO APTO"],
            "Apto em Ambos": ["APTO", "NÃO APTO", "NÃO APTO"],
        })

        self.relatorio["ID"] = [1, 2, 3]
        self.df_presencas = criar_aba_presencas(self.relatorio, quantidade_encontros=2)
        self.df_certificacao = organizar_colunas(self.relatorio, quantidade_encontros=2)

        # Dados sintéticos de interações
        df_int_e1 = pd.DataFrame({
            "Nome": ["Ana Silva", "Beto Souza", "Caio Lima"],
            "camera_ligou": [1, 0, 0],
            "microfone_ligou": [1, 0, 0],
            "maos_qtd": [2, 0, 0],
            "reacoes_qtd": [5, 0, 0],
        })
        df_int_e2 = pd.DataFrame({
            "Nome": ["Ana Silva", "Beto Souza", "Caio Lima"],
            "camera_ligou": [1, 0, 0],
            "microfone_ligou": [0, 0, 0],
            "maos_qtd": [1, 0, 0],
            "reacoes_qtd": [3, 0, 0],
        })
        df_res_e1 = pd.DataFrame({
            "Nome": ["Ana Silva", "Beto Souza", "Caio Lima"],
            "Compareceu": ["Presente", "Presente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "04:00:00", "00:00:00"],
        })
        df_res_e2 = pd.DataFrame({
            "Nome": ["Ana Silva", "Beto Souza", "Caio Lima"],
            "Compareceu": ["Presente", "Ausente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "00:00:00", "00:00:00"],
        })

        lista_int = [df_int_e1, df_int_e2]
        lista_res = [df_res_e1, df_res_e2]
        lista_resumos = [
            {"data": "10/09/2026", "duracao_segundos": 14400, "duracao_str": "04:00:00", "tempo_medio_segundos": 14400, "tempo_medio_str": "04:00:00"},
            {"data": "11/09/2026", "duracao_segundos": 14400, "duracao_str": "04:00:00", "tempo_medio_segundos": 14400, "tempo_medio_str": "04:00:00"},
        ]

        self.df_part = criar_aba_interacoes_participante(self.relatorio, lista_int, lista_res)
        self.df_enc = criar_aba_interacoes_encontro(3, lista_resumos, lista_int, lista_res, config=self.config)
        self.df_ind = criar_aba_indicadores(3, self.relatorio, self.df_part, self.df_enc, lista_resumos, lista_res)
        self.df_custos = criar_aba_custos(3, self.relatorio, 2, 10.0, lista_resumos, lista_res, config=self.config)
        self.df_info = criar_aba_informacoes_curso(self.config)

        exportar_excel(
            relatorio=self.df_certificacao,
            caminho_saida=self.saida_excel,
            df_presencas=self.df_presencas,
            df_informacoes=self.df_info,
            df_interacoes_participante=self.df_part,
            df_interacoes_encontro=self.df_enc,
            df_indicadores=self.df_ind,
            df_custos=self.df_custos,
            datas_encontros=["10/09/2026", "11/09/2026"],
        )

        self.wb = openpyxl.load_workbook(self.saida_excel)

    def test_filtros_tabelas_e_ids_iniciais(self):
        filtros = {"Presenças": "A1:F4", "Certificação": "A1:J4", "Interações por participante": "A1:I4",
                   "Interações por encontro": "A1:I3"}
        for aba in self.wb:
            self.assertEqual(aba.auto_filter.ref, filtros.get(aba.title))
            if aba.title in filtros:
                formulas = [r.formula[0] for faixa in aba.conditional_formatting for r in faixa.rules]
                for paridade in (0, 1):
                    self.assertIn(f"MOD(SUBTOTAL(103,$A$2:$A2)+1,2)={paridade}", formulas)
        botoes = self.wb["Presenças"].auto_filter.filterColumn
        self.assertEqual([c.colId for c in botoes if c.hiddenButton and not c.showButton], [2, 3, 4, 5])
        for nome in ("Certificação", "Presenças", "Interações por participante", "Interações por encontro"):
            aba = self.wb[nome]
            self.assertEqual(aba["A1"].value, "ID")
            self.assertFalse(aba.column_dimensions["A"].hidden)
            self.assertLessEqual(aba.column_dimensions["A"].width, 8.5)
        for nome in ("Certificação", "Presenças", "Interações por participante"):
            aba = self.wb[nome]
            self.assertEqual([c.value for c in aba["A"][1:]], [1, 2, 3])

    def test_matriz_usa_id_com_homonimos_e_ordens_diferentes(self):
        self.relatorio["Nome"] = ["Ágata Silva", "Ágata Silva", "Ana Lima"]
        self.relatorio.loc[1, "Comparecimento 1"] = "Justificado"
        cert = organizar_colunas(self.relatorio)
        pres = criar_aba_presencas(self.relatorio, 2).iloc[::-1]
        part = criar_aba_interacoes_participante(self.relatorio.iloc[[2, 1, 0]], [], [])
        self.assertEqual(part["ID"].tolist(), [2, 1, 3])
        exportar_excel(cert, self.saida_excel, df_presencas=pres, df_interacoes_participante=part,
                       df_custos=self.df_custos, df_informacoes=self.df_info)
        matriz = carregar_matriz_presencas(self.saida_excel)
        linhas = matriz["participantes"]
        self.assertEqual([p["email"] for p in linhas], cert["Email"].tolist())
        self.assertEqual([p["encontros"][0]["status"] for p in linhas], ["Presente", "Justificado", "Ausente"])
        self.assertEqual(len(matriz["titulos_encontros"]), 2)

    def test_encontros_preservam_ordem_da_base_e_datas_repetidas(self):
        datas = ["12/09/2026", "10/09/2026", "10/09/2026"]
        resumos = [{"data": data, "duracao_segundos": 3600} for data in datas]
        resultados = [pd.DataFrame({"Compareceu": ["Presente"] * n, "Duração da Reunião": ["01:00:00"] * n})
                      for n in (1, 2, 3)]
        encontros = criar_aba_interacoes_encontro(3, resumos, [pd.DataFrame()] * 3, resultados)
        self.assertEqual(encontros["Data"].tolist(), datas)
        self.assertEqual(encontros["ID"].tolist(), [1, 2, 3])
        self.assertEqual(encontros["Presentes"].tolist(), ["1 de 3", "2 de 3", "3 de 3"])

    def test_rejeita_ids_duplicados_ou_inconsistentes_na_matriz(self):
        for ids in ([1, 1, 3], [1, 2, 4]):
            with self.subTest(ids=ids):
                pres = self.df_presencas.copy()
                pres["ID"] = ids
                exportar_excel(self.df_certificacao, self.saida_excel, df_presencas=pres)
                with self.assertRaisesRegex(ValueError, "Gere o relatório novamente"):
                    carregar_matriz_presencas(self.saida_excel)

    @unittest.skipUnless(os.getenv("TESTAR_EXCEL_COM") == "1", "Requer Excel Desktop e TESTAR_EXCEL_COM=1")
    def test_ordenacao_e_filtros_excel_real(self):
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        self.addCleanup(pythoncom.CoUninitialize)
        excel = win32.DispatchEx("Excel.Application")
        livro = None
        try:
            excel.DisplayAlerts = False
            livro = excel.Workbooks.Open(str(self.saida_excel))
            cert = livro.Worksheets("Certificação")
            self.assertEqual(cert.AutoFilter.Range.Address, "$A$1:$J$4")

            def conferir_cores(aba, linhas):
                for i, linha in enumerate(linhas):
                    cor = aba.Range(f"A{linha}").DisplayFormat.Interior.Color
                    self.assertEqual(cor, (0xF2F2F2, 0xFFFFFF)[i % 2], (aba.Name, linha))

            def conferir():
                excel.CalculateFull()
                for linha in cert.Range("A2:J4").Value2:
                    chave = int(linha[0])
                    self.assertEqual(linha[1], self.relatorio.iloc[chave - 1]["Nome"])
                    self.assertEqual(linha[4], 3 - chave)
                    self.assertAlmostEqual(linha[5] * 24, (3 - chave) * 4)
                    self.assertEqual(linha[7:10], ("APTO" if chave == 1 else "NÃO APTO",) * 3)
                for linha in livro.Worksheets("Interações por participante").Range("A2:I4").Value2:
                    self.assertEqual(linha[2], 3 - int(linha[0]))
                ws_enc = livro.Worksheets("Interações por encontro")
                for idx_linha, linha in enumerate(ws_enc.Range("A2:G3").Value2, start=2):
                    id_enc = int(linha[0])
                    self.assertEqual(int(linha[4]), 3 - id_enc)
                    self.assertEqual(ws_enc.Range(f"E{idx_linha}").Text, f"{3 - id_enc} de 3")
                    self.assertAlmostEqual(linha[3] * 24, 4)
                    self.assertIsInstance(linha[5], (int, float))
                    self.assertIsInstance(linha[6], (int, float))
                self.assertEqual(livro.Worksheets("Indicadores").Range("B4").Value2, 1)

            def ordenar(*criterios):
                ordenacao = cert.AutoFilter.Sort
                ordenacao.SortFields.Clear()
                for coluna, ordem in criterios:
                    ordenacao.SortFields.Add(cert.Range(f"{coluna}2:{coluna}4"), 0, ordem)
                ordenacao.Header = 1  # xlYes
                ordenacao.Apply()
                conferir()

            conferir()
            for col in "ABCDEFGHIJ":
                for ordem in (2, 1):
                    ordenar((col, ordem))
                    valores = [r[0] for r in cert.Range(f"{col}2:{col}4").Value2]
                    self.assertEqual(valores, sorted(valores, reverse=ordem == 2))
            ordenar(("C", 1), ("B", 1))
            conferir_cores(cert, [2, 3, 4])
            for nome, inicio, fim, colunas in (("Presenças", 2, 4, "AB"),
                                               ("Interações por participante", 2, 4, "AB"),
                                               ("Interações por encontro", 2, 3, "AEFG")):
                aba = livro.Worksheets(nome)
                for coluna in colunas:
                    chave = aba.Range(f"{coluna}{inicio}:{coluna}{fim}")
                    for ordem in (2, 1):
                        ordenacao = aba.AutoFilter.Sort
                        ordenacao.SortFields.Clear()
                        ordenacao.SortFields.Add(chave, 0, ordem)
                        ordenacao.Header = 1
                        ordenacao.Apply()
                        valores = [r[0] for r in chave.Value2]
                        self.assertEqual(valores, sorted(valores, reverse=ordem == 2))
                        conferir()
                        conferir_cores(aba, range(inicio, fim + 1))
            intervalo = cert.AutoFilter.Range
            intervalo.AutoFilter(3, "SGP")
            self.assertEqual(excel.WorksheetFunction.Subtotal(103, cert.Range("A2:A4")), 1)
            cert.ShowAllData()
            intervalo.AutoFilter(3, ("DIR", "SGP"), 7)
            self.assertEqual(excel.WorksheetFunction.Subtotal(103, cert.Range("A2:A4")), 2)
            conferir_cores(cert, [2, 4])
            self.assertEqual(cert.Range("H2").DisplayFormat.Interior.Color, 0xE3F5DC)
            self.assertEqual(cert.Range("H4").DisplayFormat.Interior.Color, 0xEEEBFF)
            intervalo.AutoFilter(8, "APTO")
            self.assertEqual(excel.WorksheetFunction.Subtotal(103, cert.Range("A2:A4")), 1)
            conferir()
            livro.Close(SaveChanges=True)
            livro = None
            livro = excel.Workbooks.Open(str(self.saida_excel))
            cert = livro.Worksheets("Certificação")
            conferir()
            self.assertTrue(cert.FilterMode)
            cert.ShowAllData()
            conferir()
        finally:
            if livro is not None:
                livro.Close(SaveChanges=False)
            excel.Quit()

        matriz = carregar_matriz_presencas(self.saida_excel)
        self.assertEqual(len(matriz["participantes"]), 3)
        self.assertEqual({p["nome"]: p["presencas"] for p in matriz["participantes"]},
                         {"Ana Silva": 2, "Beto Souza": 1, "Caio Lima": 0})
        aptos, demais = filtrar_aptos(carregar_relatorio_presenca(self.saida_excel))
        self.assertEqual(aptos["Nome"].tolist(), ["Ana Silva"])
        self.assertEqual(len(demais), 2)

    def test_formulas_aba_certificacao(self):
        ws = self.wb["Certificação"]

        # Linha 2 (Ana Silva)
        # Busca a linha pelo ID local, com intervalos absolutos na origem.
        linha = "INDEX('Presenças'!$C$2:$F$4,MATCH($A2,'Presenças'!$A$2:$A$4,0),0)"
        formula_pres = str(ws["E2"].value)
        self.assertEqual(formula_pres, f'=COUNTIFS({linha}, "?*", {linha}, "<>Ausente")')

        # CH Total: soma de durações via SUMIF no cabeçalho C1:F1
        self.assertEqual(ws["F2"].value, f"=SUMIF('Presenças'!$C$1:$F$1, \"Encontro*\", {linha})")
        self.assertEqual(ws["F2"].number_format, "[h]:mm:ss")

        # % da CH Total: (F2*24) / Informações do Curso!$B$3
        self.assertEqual(ws["G2"].value, "=IF('Informações do Curso'!$B$3>0, (F2*24)/'Informações do Curso'!$B$3, 0)")
        self.assertEqual(ws["G2"].number_format, "0.0%")

        # Apto por CH: IF(G2 >= Informações do Curso!$B$8)
        self.assertEqual(ws["H2"].value, '=IF(G2>=\'Informações do Curso\'!$B$8, "APTO", "NÃO APTO")')

        # Apto por Presença: IF(E2 >= MAX(1, ROUNDUP(Custos!$B$6 * Informações do Curso!$B$9, 0)))
        formula_apto_pres = str(ws["I2"].value)
        self.assertTrue(formula_apto_pres.startswith("=IF(E2>=MAX(1, ROUNDUP('Custos'!$B$6 * 'Informações do Curso'!$B$9, 0)), \"APTO\", \"NÃO APTO\")"))

        # Apto em Ambos: IF(AND(H2="APTO", I2="APTO"), "APTO", "NÃO APTO")
        self.assertEqual(ws["J2"].value, '=IF(AND(H2="APTO", I2="APTO"), "APTO", "NÃO APTO")')

    def test_formatacao_condicional_certificacao(self):
        ws = self.wb["Certificação"]
        # Zebra estática nas colunas comuns (par F2F2F2, ímpar FFFFFF) e nas colunas Apto sem borda branca
        self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:], "F2F2F2")
        self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "FFFFFF")
        self.assertEqual(ws["A4"].fill.fgColor.rgb[-6:], "F2F2F2")
        self.assertEqual(ws["H2"].fill.fgColor.rgb[-6:], "DCF5E3")
        self.assertEqual(ws["H3"].fill.fgColor.rgb[-6:], "FFEBEE")
        self.assertEqual(ws["H4"].fill.fgColor.rgb[-6:], "FFD6DC")
        for coord in ("H2", "I2", "H3"):
            borda = ws[coord].border
            for lado in (borda.left, borda.right, borda.top, borda.bottom):
                self.assertIsNone(lado.style if lado is not None else None)
        self.assertEqual(ws["J2"].border.right.style, "thin")
        self.assertEqual(ws["J2"].border.right.color.rgb[-6:], "D9D9D9")
        self.assertIsNone(ws["J2"].border.left.style)
        self.assertEqual(ws["H4"].border.bottom.style, "thin")
        self.assertEqual(ws["H4"].border.bottom.color.rgb[-6:], "D9D9D9")
        self.assertIsNone(ws["H4"].border.top.style)

        # Verifica se foram registradas regras de formatação condicional zebradas cobrindo H2:J4
        cf_regras = list(ws.conditional_formatting)
        self.assertGreater(len(cf_regras), 0)

        faixas = [str(r.sqref) for r in cf_regras]
        self.assertTrue(any("H2:J" in f for f in faixas))

        # Verifica as 4 regras zebradas (APTO e NÃO APTO para linhas pares e ímpares)
        regras = ws.conditional_formatting["H2:J4"]
        self.assertEqual(len(regras), 4)
        por_formula = {r.formula[0]: r.dxf for r in regras}
        for valor, cor_txt, fundo_par, fundo_impar in (
            ("APTO", "168821", "DCF5E3", "F0FDF4"),
            ("NÃO APTO", "C62828", "FFD6DC", "FFEBEE"),
        ):
            for paridade, fundo in enumerate((fundo_par, fundo_impar)):
                estilo = por_formula[f'AND(TRIM(H2)="{valor}",MOD(SUBTOTAL(103,$A$2:$A2)+1,2)={paridade})']
                self.assertEqual(estilo.fill.fill_type, "solid")
                self.assertEqual(estilo.fill.start_color.rgb[-6:], fundo)
                self.assertEqual(estilo.fill.end_color.rgb[-6:], fundo)
                self.assertEqual(estilo.font.color.rgb[-6:], cor_txt)
                self.assertTrue(estilo.font.bold)

    def test_formulas_aba_interacoes_participante(self):
        ws = self.wb["Interações por participante"]

        # Qtd Presenças vinculada à Certificação
        self.assertEqual(ws["C2"].value, "=INDEX('Certificação'!$E$2:$E$4,MATCH($A2,'Certificação'!$A$2:$A$4,0),0)")

        # % Câmera: IF(C2>0, D2/C2, 0)
        self.assertEqual(ws["E2"].value, "=IF(C2>0, D2/C2, 0)")
        self.assertEqual(ws["E2"].number_format, "0.0%")

        # % Microfone: IF(C2>0, F2/C2, 0)
        self.assertEqual(ws["G2"].value, "=IF(C2>0, F2/C2, 0)")
        self.assertEqual(ws["G2"].number_format, "0.0%")

    def test_formulas_aba_interacoes_encontro(self):
        ws = self.wb["Interações por encontro"]

        # Encontro 1 (linha 2): CH Realizada numérica [h]:mm:ss, Tempo Médio e Presentes
        self.assertEqual(ws["C2"].value, timedelta(hours=4))
        self.assertEqual(ws["C2"].number_format, "[h]:mm:ss")

        self.assertEqual(ws["D2"].value, '=IFERROR(AVERAGEIF(INDEX(\'Presenças\'!$C$2:$F$4,0,2*$A2-1), ">0"), 0)')
        self.assertEqual(ws["D2"].number_format, "[h]:mm:ss")

        formula_pres = str(ws["E2"].value)
        self.assertEqual(
            formula_pres,
            '=COUNTIFS(INDEX(\'Presenças\'!$C$2:$F$4,0,2*$A2), "<>Ausente", INDEX(\'Presenças\'!$C$2:$F$4,0,2*$A2), "<>")',
        )
        self.assertEqual(ws["E2"].number_format, '0" de 3"')

        # Colunas de câmera e microfone numéricas com total visível no formato
        self.assertEqual(ws["F2"].value, 1)
        self.assertEqual(ws["F2"].number_format, '0" de 2"')
        self.assertEqual(ws["G2"].value, 1)
        self.assertEqual(ws["G2"].number_format, '0" de 2"')
        self.assertFalse(str(ws["H2"].value).startswith("="))
        self.assertFalse(str(ws["I2"].value).startswith("="))

        wb_cache = openpyxl.load_workbook(self.saida_excel, data_only=True)
        try:
            self.assertEqual(wb_cache["Interações por encontro"]["E2"].value, 2)
        finally:
            wb_cache.close()

    def test_contagens_encontro_numericas_mantem_total_visivel(self):
        saida_dezena = self.temp_dir / "Relatorio_Dezenas.xlsx"
        df_enc = pd.DataFrame({
            "ID": [1, 2],
            "Data": ["10/09/2026", "11/09/2026"],
            "CH Realizada": [4 / 24, 4 / 24],
            "Tempo Médio": ["02:00:00", "02:00:00"],
            "Presentes": ["10 de 30", "2 de 30"],
            "Ligou a câmera": ["10 de 20", "2 de 15"],
            "Ligou o microfone": ["10 de 20", "2 de 15"],
            "Levantou a mão": [1, 2],
            "Reações": [3, 4],
        })
        exportar_excel(
            relatorio=self.df_certificacao,
            caminho_saida=saida_dezena,
            df_presencas=self.df_presencas,
            df_informacoes=self.df_info,
            df_interacoes_participante=self.df_part,
            df_interacoes_encontro=df_enc,
            df_indicadores=self.df_ind,
            df_custos=self.df_custos,
        )
        wb_f = openpyxl.load_workbook(saida_dezena, data_only=False)
        wb_v = openpyxl.load_workbook(saida_dezena, data_only=True)
        try:
            ws_f = wb_f["Interações por encontro"]
            ws_v = wb_v["Interações por encontro"]
            self.assertEqual(ws_v["E2"].value, 10)
            self.assertEqual(ws_v["E3"].value, 2)
            self.assertEqual(ws_f["E2"].number_format, '0" de 30"')
            self.assertEqual(ws_f["E3"].number_format, '0" de 30"')
            self.assertEqual(ws_f["F2"].value, 10)
            self.assertEqual(ws_f["F3"].value, 2)
            self.assertEqual(ws_f["F2"].number_format, '0" de 20"')
            self.assertEqual(ws_f["F3"].number_format, '0" de 15"')
            self.assertEqual(ws_f["G2"].value, 10)
            self.assertEqual(ws_f["G3"].value, 2)
            self.assertEqual(ws_f["G2"].number_format, '0" de 20"')
            self.assertEqual(ws_f["G3"].number_format, '0" de 15"')
        finally:
            wb_f.close()
            wb_v.close()

    @unittest.skipUnless(os.getenv("TESTAR_EXCEL_COM") == "1", "Requer Excel Desktop e TESTAR_EXCEL_COM=1")
    def test_ordenacao_numerica_contagens_encontro_excel_real(self):
        import pythoncom
        import win32com.client as win32

        saida_dezena = self.temp_dir / "Relatorio_Dezenas_COM.xlsx"
        df_enc = pd.DataFrame({
            "ID": [1, 2],
            "Data": ["10/09/2026", "11/09/2026"],
            "CH Realizada": [4 / 24, 4 / 24],
            "Tempo Médio": ["02:00:00", "02:00:00"],
            "Presentes": ["10 de 30", "2 de 30"],
            "Ligou a câmera": ["10 de 20", "2 de 15"],
            "Ligou o microfone": ["10 de 20", "2 de 15"],
            "Levantou a mão": [1, 2],
            "Reações": [3, 4],
        })
        exportar_excel(
            relatorio=self.df_certificacao,
            caminho_saida=saida_dezena,
            df_informacoes=self.df_info,
            df_interacoes_encontro=df_enc,
            df_indicadores=self.df_ind,
            df_custos=self.df_custos,
        )

        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        self.addCleanup(pythoncom.CoUninitialize)
        excel = win32.DispatchEx("Excel.Application")
        livro = None
        try:
            excel.DisplayAlerts = False
            livro = excel.Workbooks.Open(str(saida_dezena))
            ws = livro.Worksheets("Interações por encontro")
            esperados = {
                "E": ["2 de 30", "10 de 30"],
                "F": ["2 de 15", "10 de 20"],
                "G": ["2 de 15", "10 de 20"],
            }
            for col, textos_crescentes in esperados.items():
                chave = ws.Range(f"{col}2:{col}3")
                ordenacao = ws.AutoFilter.Sort
                ordenacao.SortFields.Clear()
                ordenacao.SortFields.Add(chave, 0, 1)  # xlAscending
                ordenacao.Header = 1
                ordenacao.Apply()
                self.assertEqual([int(r[0]) for r in chave.Value2], [2, 10])
                self.assertEqual([ws.Range(f"{col}2").Text, ws.Range(f"{col}3").Text], textos_crescentes)

                ordenacao.SortFields.Clear()
                ordenacao.SortFields.Add(chave, 0, 2)  # xlDescending
                ordenacao.Header = 1
                ordenacao.Apply()
                self.assertEqual([int(r[0]) for r in chave.Value2], [10, 2])
                self.assertEqual([ws.Range(f"{col}2").Text, ws.Range(f"{col}3").Text], list(reversed(textos_crescentes)))
        finally:
            if livro is not None:
                livro.Close(SaveChanges=False)
            excel.Quit()

    def test_formulas_indicadores_e_custos(self):
        ws_ind = self.wb["Indicadores"]
        mapa_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).value for r in range(2, ws_ind.max_row + 1)}
        fmt_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).number_format for r in range(2, ws_ind.max_row + 1)}

        # Tempo médio de participação com fórmula AVERAGEIF em Certificação
        self.assertEqual(mapa_ind["Tempo médio de participação"], '=IFERROR(AVERAGEIF(\'Certificação\'!F:F, ">0"), 0)')
        self.assertEqual(fmt_ind["Tempo médio de participação"], "[h]:mm:ss")
        # Carga horária realizada vinculada dinamicamente à soma de CH Realizada em Interações por encontro
        self.assertEqual(mapa_ind["Carga horária realizada"], "=SUM('Interações por encontro'!C:C)")
        self.assertEqual(fmt_ind["Carga horária realizada"], "[h]:mm:ss")

        ws_custos = self.wb["Custos"]
        mapa_custos = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).value for r in range(2, ws_custos.max_row + 1)}
        fmt_custos = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).number_format for r in range(2, ws_custos.max_row + 1)}

        # Carga horária vinculada a Informações do Curso
        self.assertEqual(mapa_custos["Carga horária"], "='Informações do Curso'!$B$3/24")
        self.assertEqual(fmt_custos["Carga horária"], "[h]:mm:ss")
        # Tempo médio de participação realizado vinculado a Indicadores
        self.assertEqual(mapa_custos["Tempo médio de participação realizado"], "=Indicadores!B6")
        self.assertEqual(fmt_custos["Tempo médio de participação realizado"], "[h]:mm:ss")
        # Carga horária realizada vinculada a Indicadores (que soma Interações por encontro)
        self.assertEqual(mapa_custos["Carga horária realizada"], "=Indicadores!B5")
        self.assertEqual(fmt_custos["Carga horária realizada"], "[h]:mm:ss")

        # Cache XML coerente em data_only=True
        wb_cache = openpyxl.load_workbook(self.saida_excel, data_only=True)
        try:
            self.assertEqual(wb_cache["Indicadores"]["B5"].value, timedelta(hours=8))
            self.assertEqual(wb_cache["Custos"]["B8"].value, timedelta(hours=8))
            self.assertAlmostEqual(float(wb_cache["Custos"]["B14"].value), 200.0, places=2)
            self.assertAlmostEqual(float(wb_cache["Custos"]["B15"].value), 250.0, places=2)
        finally:
            wb_cache.close()

    def test_duracoes_acima_de_24h_formato_e_custo_hora_realizada(self):
        """Valida formato [h]:mm:ss, cache XML e custo/hora para cursos >= 24h (ex.: 30h)."""
        saida_30h = self.temp_dir / "Relatorio_30h.xlsx"
        cfg_30h = {
            "NOME_DO_CURSO": "Curso 30h",
            "CARGA_HORARIA": 30,
            "CUSTO_TOTAL_EM_REAIS": 3000.0,
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 30,
        }
        rel_30h = pd.DataFrame({
            "Nome": ["Ana Silva"],
            "UORG": ["DIR"],
            "Email": ["ana@teste.gov.br"],
            "Encontro 1": ["08:00:00"],
            "Comparecimento 1": ["Presente"],
            "Encontro 2": ["08:00:00"],
            "Comparecimento 2": ["Presente"],
            "Encontro 3": ["08:00:00"],
            "Comparecimento 3": ["Presente"],
            "Encontro 4": ["06:00:00"],
            "Comparecimento 4": ["Presente"],
            "Presenças": [4],
            "CH Total": ["30:00:00"],
            "% da CH Total": [1.0],
            "Apto por CH": ["APTO"],
            "Apto por Presença": ["APTO"],
            "Apto em Ambos": ["APTO"],
        })
        rel_30h["ID"] = [1]
        df_pres = criar_aba_presencas(rel_30h, quantidade_encontros=4)
        df_cert = organizar_colunas(rel_30h, quantidade_encontros=4)
        lista_int = [
            pd.DataFrame({"Nome": ["Ana Silva"], "camera_ligou": [1], "microfone_ligou": [1], "maos_qtd": [0], "reacoes_qtd": [0]})
            for _ in range(4)
        ]
        lista_res = [
            pd.DataFrame({"Nome": ["Ana Silva"], "Compareceu": ["Presente"], "Duração da Reunião": [dur]})
            for dur in ("08:00:00", "08:00:00", "08:00:00", "06:00:00")
        ]
        lista_resumos = [
            {"data": f"0{i}/09/2026", "duracao_segundos": seg, "tempo_medio_segundos": seg}
            for i, seg in enumerate((28800, 28800, 28800, 21600), start=1)
        ]
        df_part = criar_aba_interacoes_participante(rel_30h, lista_int, lista_res)
        df_enc = criar_aba_interacoes_encontro(1, lista_resumos, lista_int, lista_res, config=cfg_30h, carga_horaria_horas=30.0)
        df_ind = criar_aba_indicadores(1, rel_30h, df_part, df_enc, lista_resumos, lista_res, config=cfg_30h, carga_horaria_horas=30.0)
        df_custos = criar_aba_custos(1, rel_30h, 4, 30.0, lista_resumos, lista_res, config=cfg_30h)
        df_info = criar_aba_informacoes_curso(cfg_30h)

        exportar_excel(
            relatorio=df_cert,
            caminho_saida=saida_30h,
            df_presencas=df_pres,
            df_informacoes=df_info,
            df_interacoes_participante=df_part,
            df_interacoes_encontro=df_enc,
            df_indicadores=df_ind,
            df_custos=df_custos,
        )

        wb_f = openpyxl.load_workbook(saida_30h, data_only=False)
        wb_v = openpyxl.load_workbook(saida_30h, data_only=True)
        try:
            self.assertEqual(wb_f["Presenças"]["C2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Certificação"]["F2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Interações por encontro"]["C2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Interações por encontro"]["D2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Indicadores"]["B5"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Indicadores"]["B6"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Custos"]["B7"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Custos"]["B8"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Custos"]["B9"].number_format, "[h]:mm:ss")

            self.assertEqual(wb_f["Indicadores"]["B5"].value, "=SUM('Interações por encontro'!C:C)")
            self.assertEqual(wb_f["Custos"]["B8"].value, "=Indicadores!B5")

            # Sem truncamento módulo 24h (30h == 1 dia + 6h)
            self.assertEqual(wb_v["Indicadores"]["B5"].value, timedelta(hours=30))
            self.assertEqual(wb_v["Custos"]["B8"].value, timedelta(hours=30))
            self.assertAlmostEqual(float(wb_v["Custos"]["B14"].value), 100.0, places=2)
            self.assertAlmostEqual(float(wb_v["Custos"]["B15"].value), 100.0, places=2)
        finally:
            wb_f.close()
            wb_v.close()

    def test_bordas_externas_todas_as_abas(self):
        """Valida contorno externo fino cinza (#D9D9D9) em todas as abas e ausência de grade interna nas tabelas listadas."""
        abas_sem_grade = {
            "Certificação",
            "Presenças",
            "Interações por participante",
            "Interações por encontro",
        }
        abas_com_grade = {"Indicadores", "Custos", "Informações do Curso"}
        self.assertEqual(set(self.wb.sheetnames), abas_sem_grade | abas_com_grade)

        for nome in self.wb.sheetnames:
            ws = self.wb[nome]
            max_r, max_c = ws.max_row, ws.max_column
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    b = ws.cell(row=r, column=c).border
                    if r == 1:
                        self.assertEqual(b.top.style, "thin", f"{nome} ({r},{c}) top")
                        self.assertEqual(b.top.color.rgb[-6:], "D9D9D9")
                    if r == max_r:
                        self.assertEqual(b.bottom.style, "thin", f"{nome} ({r},{c}) bottom")
                        self.assertEqual(b.bottom.color.rgb[-6:], "D9D9D9")
                    if c == 1:
                        self.assertEqual(b.left.style, "thin", f"{nome} ({r},{c}) left")
                        self.assertEqual(b.left.color.rgb[-6:], "D9D9D9")
                    if c == max_c:
                        self.assertEqual(b.right.style, "thin", f"{nome} ({r},{c}) right")
                        self.assertEqual(b.right.color.rgb[-6:], "D9D9D9")

                    if nome in abas_sem_grade:
                        eh_mesclada_topo_dir = nome == "Presenças" and r == 1 and c == max_c - 1
                        if r > 1:
                            self.assertIsNone(b.top.style if b.top else None, f"{nome} ({r},{c}) inner top")
                        if r < max_r:
                            self.assertIsNone(b.bottom.style if b.bottom else None, f"{nome} ({r},{c}) inner bottom")
                        if c > 1:
                            self.assertIsNone(b.left.style if b.left else None, f"{nome} ({r},{c}) inner left")
                        if c < max_c and not eh_mesclada_topo_dir:
                            self.assertIsNone(b.right.style if b.right else None, f"{nome} ({r},{c}) inner right")
                    elif r >= 2:
                        for lado_nome in ("top", "bottom", "left", "right"):
                            lado = getattr(b, lado_nome)
                            self.assertEqual(lado.style, "thin", f"{nome} ({r},{c}) {lado_nome}")
                            self.assertEqual(lado.color.rgb[-6:], "D9D9D9")

    def test_leitura_hibrida_sem_excel(self):
        # Valida que o pipeline carrega o arquivo recém-gerado sem abrir no Excel
        # e reconhece perfeitamente os participantes aptos graças ao cache XML e fallbacks
        df_rel = carregar_relatorio_presenca(self.saida_excel)
        aptos, nao_aptos = filtrar_aptos(df_rel)

        self.assertEqual(len(aptos), 1)
        self.assertEqual(aptos.iloc[0]["Nome"], "Ana Silva")
        self.assertEqual(len(nao_aptos), 2)


if __name__ == "__main__":
    unittest.main()

