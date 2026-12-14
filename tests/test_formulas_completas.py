"""
Testes específicos para validação das fórmulas dinâmicas e formatação condicional
em todas as abas da planilha do relatório de presenças (modelo híbrido Python + Excel).
"""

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


class TestFormulasCompletas(unittest.TestCase):

    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp())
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

    def test_formulas_aba_certificacao(self):
        ws = self.wb["Certificação"]

        # Linha 2 (Ana Silva)
        # Presenças: COUNTIFS dinâmico no intervalo B2:E2
        formula_pres = str(ws["D2"].value)
        self.assertEqual(formula_pres, '=COUNTIFS(\'Presenças\'!B2:E2, "?*", \'Presenças\'!B2:E2, "<>Ausente")')

        # CH Total: soma de durações via SUMIF no cabeçalho B1:E1
        self.assertEqual(ws["E2"].value, "=SUMIF('Presenças'!$B$1:$E$1, \"Encontro*\", 'Presenças'!B2:E2)")
        self.assertEqual(ws["E2"].number_format, "[h]:mm:ss")

        # % da CH Total: (E2*24) / Informações do Curso!$B$3
        self.assertEqual(ws["F2"].value, "=IF('Informações do Curso'!$B$3>0, (E2*24)/'Informações do Curso'!$B$3, 0)")
        self.assertEqual(ws["F2"].number_format, "0.0%")

        # Apto por CH: IF(F2 >= Informações do Curso!$B$8)
        self.assertEqual(ws["G2"].value, '=IF(F2>=\'Informações do Curso\'!$B$8, "APTO", "NÃO APTO")')

        # Apto por Presença: IF(D2 >= MAX(1, ROUNDUP(Custos!$B$6 * Informações do Curso!$B$9, 0)))
        formula_apto_pres = str(ws["H2"].value)
        self.assertTrue(formula_apto_pres.startswith("=IF(D2>=MAX(1, ROUNDUP('Custos'!$B$6 * 'Informações do Curso'!$B$9, 0)), \"APTO\", \"NÃO APTO\")"))

        # Apto em Ambos: IF(AND(G2="APTO", H2="APTO"), "APTO", "NÃO APTO")
        self.assertEqual(ws["I2"].value, '=IF(AND(G2="APTO", H2="APTO"), "APTO", "NÃO APTO")')

    def test_formatacao_condicional_certificacao(self):
        ws = self.wb["Certificação"]
        # Zebra estática nas colunas comuns (par F2F2F2, ímpar FFFFFF) e nas colunas Apto sem borda branca
        self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:], "F2F2F2")
        self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "FFFFFF")
        self.assertEqual(ws["A4"].fill.fgColor.rgb[-6:], "F2F2F2")
        self.assertEqual(ws["G2"].fill.fgColor.rgb[-6:], "DCF5E3")
        self.assertEqual(ws["G3"].fill.fgColor.rgb[-6:], "FFEBEE")
        self.assertEqual(ws["G4"].fill.fgColor.rgb[-6:], "FFD6DC")
        for coord in ("G2", "H2", "G3"):
            borda = ws[coord].border
            for lado in (borda.left, borda.right, borda.top, borda.bottom):
                self.assertIsNone(lado.style if lado is not None else None)
        self.assertEqual(ws["I2"].border.right.style, "thin")
        self.assertEqual(ws["I2"].border.right.color.rgb[-6:], "D9D9D9")
        self.assertIsNone(ws["I2"].border.left.style)
        self.assertEqual(ws["G4"].border.bottom.style, "thin")
        self.assertEqual(ws["G4"].border.bottom.color.rgb[-6:], "D9D9D9")
        self.assertIsNone(ws["G4"].border.top.style)

        # Verifica se foram registradas regras de formatação condicional zebradas cobrindo G2:I4
        cf_regras = list(ws.conditional_formatting)
        self.assertGreater(len(cf_regras), 0)

        faixas = [str(r.sqref) for r in cf_regras]
        self.assertTrue(any("G2:I" in f for f in faixas))

        # Verifica as 4 regras zebradas (APTO e NÃO APTO para linhas pares e ímpares)
        regras = [r for cf in cf_regras for r in cf.rules]
        self.assertEqual(len(regras), 4)
        por_formula = {r.formula[0]: r.dxf for r in regras}
        for valor, cor_txt, fundo_par, fundo_impar in (
            ("APTO", "168821", "DCF5E3", "F0FDF4"),
            ("NÃO APTO", "C62828", "FFD6DC", "FFEBEE"),
        ):
            for paridade, fundo in enumerate((fundo_par, fundo_impar)):
                estilo = por_formula[f'AND(TRIM(G2)="{valor}",MOD(ROW(),2)={paridade})']
                self.assertEqual(estilo.fill.fill_type, "solid")
                self.assertEqual(estilo.fill.start_color.rgb[-6:], fundo)
                self.assertEqual(estilo.fill.end_color.rgb[-6:], fundo)
                self.assertEqual(estilo.font.color.rgb[-6:], cor_txt)
                self.assertTrue(estilo.font.bold)

    def test_formulas_aba_interacoes_participante(self):
        ws = self.wb["Interações por participante"]

        # Qtd Presenças vinculada à Certificação
        self.assertEqual(ws["B2"].value, "='Certificação'!D2")

        # % Câmera: IF(B2>0, C2/B2, 0)
        self.assertEqual(ws["D2"].value, "=IF(B2>0, C2/B2, 0)")
        self.assertEqual(ws["D2"].number_format, "0.0%")

        # % Microfone: IF(B2>0, E2/B2, 0)
        self.assertEqual(ws["F2"].value, "=IF(B2>0, E2/B2, 0)")
        self.assertEqual(ws["F2"].number_format, "0.0%")

    def test_formulas_aba_interacoes_encontro(self):
        ws = self.wb["Interações por encontro"]

        # Encontro 1 (linha 2): CH Realizada numérica [h]:mm:ss, Tempo Médio e Presentes
        self.assertEqual(ws["C2"].value, timedelta(hours=4))
        self.assertEqual(ws["C2"].number_format, "[h]:mm:ss")

        self.assertEqual(ws["D2"].value, '=IFERROR(AVERAGEIF(\'Presenças\'!B:B, ">0"), 0)')
        self.assertEqual(ws["D2"].number_format, "[h]:mm:ss")

        formula_pres = str(ws["E2"].value)
        self.assertTrue(formula_pres.startswith("=COUNTIFS('Presenças'!C:C, \"<>Ausente\""))
        self.assertIn("de", formula_pres)
        self.assertIn("Indicadores!$B$2", formula_pres)

        # Colunas de câmera, microfone, mãos e reações SEM fórmulas (pré-calculadas)
        self.assertFalse(str(ws["F2"].value).startswith("="))
        self.assertFalse(str(ws["G2"].value).startswith("="))
        self.assertFalse(str(ws["H2"].value).startswith("="))
        self.assertFalse(str(ws["I2"].value).startswith("="))

    def test_formulas_indicadores_e_custos(self):
        ws_ind = self.wb["Indicadores"]
        mapa_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).value for r in range(2, ws_ind.max_row + 1)}
        fmt_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).number_format for r in range(2, ws_ind.max_row + 1)}

        # Tempo médio de participação com fórmula AVERAGEIF em Certificação
        self.assertEqual(mapa_ind["Tempo médio de participação"], '=IFERROR(AVERAGEIF(\'Certificação\'!E:E, ">0"), 0)')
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
            self.assertEqual(wb_f["Presenças"]["B2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_f["Certificação"]["E2"].number_format, "[h]:mm:ss")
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

