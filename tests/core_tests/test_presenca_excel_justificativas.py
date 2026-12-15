"""Testes de exportação Excel, fórmulas, formatação e fluxo de justificativas."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest

import pandas as pd

from tests._fixtures import TempDirTestCase
from core.cursos_repo import (
    criar_curso,
    definir_modelo_global,
    definir_servidores_global,
    importar_convidados,
    importar_listas_presenca,
    salvar_justificativa,
)
from core.validator import validar_estrutura_curso
from core.certificados import carregar_relatorio_presenca
from core.presenca import (
    aplicar_justificativas,
    carregar_matriz_presencas,
    gerar_relatorio,
    criar_aba_indicadores,
    criar_aba_custos,
    exportar_excel,
    formatar_workbook,
)


class TestPresencaExcelJustificativas(TempDirTestCase):

    def test_largura_dinamica_e_porcentagem_nativa_excel(self):
        import openpyxl
        from core.presenca import criar_aba_informacoes_curso, formatar_workbook

        config = {
            "NOME_DO_CURSO": "Curso com Nome Extremamente Longo para Teste de Largura da Coluna de Configuração no Excel",
            "CARGA_HORARIA": 40,
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": "75%",
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 30,
        }

        df_info = criar_aba_informacoes_curso(config)
        saida_teste = self.temp_dir / "teste_largura.xlsx"

        with pd.ExcelWriter(saida_teste, engine="openpyxl") as writer:
            df_info.to_excel(writer, sheet_name="Informações do Curso", index=False)
            formatar_workbook(writer.book)

        wb = openpyxl.load_workbook(saida_teste)
        ws = wb["Informações do Curso"]

        # 1. Verifica se a largura da coluna B adaptou ao nome longo do curso (muito maior que 35)
        largura_b = ws.column_dimensions["B"].width
        self.assertGreater(largura_b, 70)

        # 2. Verifica se as células de porcentagem foram gravadas como número float com formato nativo 0%
        # evitando o erro de "número armazenado como texto"
        for row in range(2, ws.max_row + 1):
            item = str(ws.cell(row=row, column=1).value or "")
            if "Percentual" in item:
                cel_conf = ws.cell(row=row, column=2)
                self.assertIsInstance(cel_conf.value, float)
                self.assertEqual(cel_conf.value, 0.75)
                self.assertIn("%", cel_conf.number_format)
        # 3. Verifica se o nome do curso e demais configurações estão centralizados
        for row in range(2, ws.max_row + 1):
            cel_conf = ws.cell(row=row, column=2)
            self.assertEqual(cel_conf.alignment.horizontal, "center")

    def test_exportacao_e_formatacao_estilos_openpyxl(self):
        import openpyxl
        relatorio = pd.DataFrame({
            "Nome": ["ALICE SILVA"],
            "Presenças": [1],
            "Apto por CH": ["APTO"],
        })
        df_aba1 = pd.DataFrame({
            "Participante": ["ALICE SILVA"],
            "Qtd Presenças": [1],
            "Câmera": [1],
            "% Câmera": [1.0],
            "Microfone": [1],
            "% Microfone": [1.0],
            "Mãos levantadas": [2],
            "Total Reações": [5],
        })
        df_aba2 = pd.DataFrame({
            "ID": [1],
            "Data": ["14/09/2026"],
            "Carga horária": ["04:00:00"],
            "Presentes": ["1 de 1"],
            "Ligou a câmera": ["1 de 1"],
            "Ligou o microfone": ["1 de 1"],
            "Levantou a mão": [2],
            "Reações": [5],
        })
        df_aba3 = pd.DataFrame([
            {"Indicador": "Convidados a participar", "Resultado": 1},
            {"Indicador": "Taxa de certificação", "Resultado": 1.0},
        ])

        saida = self.temp_dir / "teste_formatacao_completa.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_interacoes_participante=df_aba1,
            df_interacoes_encontro=df_aba2,
            df_indicadores=df_aba3,
        )

        wb = openpyxl.load_workbook(saida)
        self.assertIn("Interações por participante", wb.sheetnames)
        self.assertIn("Interações por encontro", wb.sheetnames)
        self.assertIn("Indicadores", wb.sheetnames)

        # Valida formatação de porcentagem na Aba 1
        ws1 = wb["Interações por participante"]
        cel_cob_cam = ws1.cell(row=2, column=4)
        self.assertIn("%", cel_cob_cam.number_format)
        self.assertEqual(cel_cob_cam.value, "=IF(B2>0, C2/B2, 0)")

        # Valida formatação de porcentagem na Aba 3
        ws3 = wb["Indicadores"]
        cel_taxa = ws3.cell(row=3, column=2)
        self.assertIn("%", cel_taxa.number_format)
        self.assertEqual(cel_taxa.value, 1.0)

    def test_gerar_relatorio_com_emails_ignorados(self):
        """Testa se gerar_relatorio exclui integralmente os e-mails ignorados de todas as abas."""
        from core.presenca import gerar_relatorio
        import openpyxl

        # 1. Servidores
        caminho_servidores = self.temp_dir / "servidores_ign.xlsx"
        df_serv = pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "ORGANIZADOR UM", "BRUNO SOUZA"],
            "UORG": ["SGP", "DIR", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "organizador1@exemplo.gov.br", "bruno@anm.gov.br"],
        })
        df_serv.to_excel(caminho_servidores, index=False)

        # 2. Convocados
        caminho_conv = self.temp_dir / "convocados_ign.csv"
        caminho_conv.write_text(
            "Relatório de Convocados\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "ORGANIZADOR UM <organizador1@exemplo.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8"
        )

        # 3. Presença Teams
        caminho_pres = self.temp_dir / "presenca_ign.csv"
        caminho_pres.write_text(
            "1. Resumo da Reunião\n"
            "Total de participantes\t3\n"
            "Hora de início\t9/14/26,8:01:54 AM\n"
            "Duração da reunião\t2h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\tPapel\tCompromisso: Câmera Ligada\tCompromisso: Desativar Mudo\tCompromisso: Levantar as mãos\tEnvolvimento: Reação - Aplauso\n"
            "ALICE SILVA\talice@anm.gov.br\t2h 0m 0s\tParticipante\t1\t1\t1\t1\n"
            "ORGANIZADOR UM\torganizador1@exemplo.gov.br\t2h 0m 0s\tParticipante\t1\t1\t1\t1\n"
            "BRUNO SOUZA\tbruno@anm.gov.br\t2h 0m 0s\tParticipante\t0\t0\t0\t0\n"
            "3. Atividades em Reunião\n",
            encoding="utf-8"
        )

        caminho_saida = self.temp_dir / "Relatorio_Ignorados.xlsx"
        config = {
            "NOME_DO_CURSO": "Curso Teste Ignorados",
            "CARGA_HORARIA": 2.0,
            "CUSTO_TOTAL_EM_REAIS": 1000.0,
            "DATA_INICIO": "14/09/2026",
            "DATA_FIM": "14/09/2026",
            "DATA_EMISSAO": "14/09/2026",
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 30,
            "IGNORAR_EMAILS": ["organizador1@exemplo.gov.br"],
        }

        df_rel = gerar_relatorio(
            caminho_servidores=caminho_servidores,
            caminho_convocados=caminho_conv,
            arquivos_presenca=[caminho_pres],
            caminho_saida_excel=caminho_saida,
            carga_horaria_horas=2.0,
            tempo_comparecimento_minutos=30,
            config=config,
        )

        # Organizador Um não deve constar no relatório principal
        self.assertEqual(len(df_rel), 2)
        self.assertNotIn("ORGANIZADOR UM", list(df_rel["Nome"]))

        # Verifica as abas do Excel
        wb = openpyxl.load_workbook(caminho_saida)
        for sname in ["Certificação", "Presenças", "Interações por participante"]:
            ws = wb[sname]
            nomes_na_aba = [str(ws.cell(row=r, column=1).value) for r in range(2, ws.max_row + 1)]
            self.assertNotIn("ORGANIZADOR UM", nomes_na_aba)

        # Aba Custos: total_convidados deve ser 2 e não 3
        ws_custos = wb["Custos"]
        mapa_c = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).value for r in range(2, ws_custos.max_row + 1)}
        self.assertEqual(mapa_c["Convidados a participar"], "=Indicadores!B2")
        self.assertEqual(wb["Indicadores"]["B2"].value, "=MAX(0, COUNTA('Certificação'!B:B) - 1)")
        self.assertEqual(mapa_c["Custo por convidado"], "=IF(B2>0, B5/B2, 0)")

    def test_formatar_aba_presencas_mesclagem_titulos(self):
        """Testa mesclagem de títulos 'Encontro n' e 'Comparecimento n' com ID e data na aba Presenças."""
        import openpyxl
        from core.presenca import formatar_aba_presencas, criar_estilos

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Presenças"
        ws.append(["Nome", "Encontro 1", "Comparecimento 1", "Encontro 2", "Comparecimento 2"])
        ws.append(["Alice Silva", "04:00:00", "Presente", "04:00:00", "Presente"])
        ws.append(["Carlos Pereira", "00:00:00", "Ausente", "04:00:00", "Presente"])

        estilos = criar_estilos()
        datas = ["14/09/2026", "15/09/2026"]
        formatar_aba_presencas(ws, wb, estilos, datas_encontros=datas)

        # Valida faixas mescladas
        merged = {str(r) for r in ws.merged_cells.ranges}
        self.assertIn("B1:C1", merged)
        self.assertIn("D1:E1", merged)

        # Valida novos títulos unificados com ID e data
        self.assertEqual(ws["B1"].value, "Encontro 1 — 14/09/2026")
        self.assertIsNone(ws["C1"].value)
        self.assertEqual(ws["D1"].value, "Encontro 2 — 15/09/2026")
        self.assertIsNone(ws["E1"].value)

        self.assertEqual(ws["A1"].value, "Nome")
        self.assertEqual(ws["A2"].value, "Alice Silva")
        self.assertEqual(ws["C2"].value, "Presente")
        # Valida alinhamento e formatação de 'Ausente'
        self.assertEqual(ws["B2"].alignment.horizontal, "center")
        self.assertEqual(ws["C2"].alignment.horizontal, "center")
        for faixa, coluna in (("B2:C3", "C"), ("D2:E3", "E")):
            regras = ws.conditional_formatting[faixa]
            self.assertEqual(len(regras), 6)
            por_formula = {regra.formula[0]: regra.dxf for regra in regras}
            for valor, texto, par, impar in (
                ("Presente", "168821", "DCF5E3", "F0FDF4"),
                ("Ausente", "C62828", "FFD6DC", "FFEBEE"),
                ("Justificado", "9C6500", "FDE9A4", "FEF3C7"),
            ):
                for paridade, fundo in enumerate((par, impar)):
                    estilo = por_formula[f'AND(TRIM(${coluna}2)="{valor}",MOD(SUBTOTAL(103,$A$2:$A2)+1,2)={paridade})']
                    self.assertEqual(estilo.font.color.rgb[-6:], texto)
                    self.assertEqual(estilo.fill.fgColor.rgb[-6:], fundo)

        # Valida largura das colunas calculada com base no título mesclado
        self.assertEqual(ws.column_dimensions["B"].width + ws.column_dimensions["C"].width, 26)
        self.assertEqual(ws.column_dimensions["B"].width, 13)
        self.assertEqual(ws.column_dimensions["C"].width, 13)
        self.assertEqual(ws.column_dimensions["A"].width, 17)

    def test_formatar_aba_certificacao_efeito_zebrado(self):
        """Testa efeito zebrado estático e condicional (APTO / NÃO APTO) sem borda branca na aba Certificação."""
        import openpyxl
        from core.presenca import criar_estilos, formatar_aba_certificacao, formatar_linhas

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Certificação"
        ws.append(["Nome", "Presenças", "CH Total", "% da CH Total", "Apto por CH", "Apto por Presença", "Apto em Ambos"])
        ws.append(["Alice Silva", 2, "08:00:00", 1.0, "APTO", "APTO", "APTO"])
        ws.append(["Bruno Souza", 2, "08:00:00", 1.0, "APTO", "NÃO APTO", "NÃO APTO"])
        ws.append(["Carlos Lima", 0, "00:00:00", 0.0, "NÃO APTO", "NÃO APTO", "NÃO APTO"])

        estilos = criar_estilos()
        self.assertNotIn("borda_branca", estilos)
        formatar_linhas(ws, estilos)
        formatar_aba_certificacao(ws, estilos, workbook=wb)

        # Zebra nas colunas comuns
        self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:], "F2F2F2")
        self.assertEqual(ws["A3"].fill.fgColor.rgb[-6:], "FFFFFF")
        self.assertEqual(ws["A4"].fill.fgColor.rgb[-6:], "F2F2F2")

        # Zebra nas colunas Apto (linhas pares x ímpares) e sem borda branca
        self.assertEqual(ws["E2"].fill.fgColor.rgb[-6:], "DCF5E3")  # APTO par
        self.assertEqual(ws["E3"].fill.fgColor.rgb[-6:], "F0FDF4")  # APTO ímpar
        self.assertEqual(ws["F3"].fill.fgColor.rgb[-6:], "FFEBEE")  # NÃO APTO ímpar
        self.assertEqual(ws["E4"].fill.fgColor.rgb[-6:], "FFD6DC")  # NÃO APTO par
        for coord in ("E2", "F3"):
            borda = ws[coord].border
            for lado in (borda.left, borda.right, borda.top, borda.bottom):
                self.assertIsNone(lado.style if lado is not None else None)
        borda_canto = ws["G4"].border
        self.assertIsNone(borda_canto.left.style if borda_canto.left is not None else None)
        self.assertIsNone(borda_canto.top.style if borda_canto.top is not None else None)
        self.assertEqual(borda_canto.right.style, "thin")
        self.assertEqual(borda_canto.right.color.rgb[-6:], "D9D9D9")
        self.assertEqual(borda_canto.bottom.style, "thin")
        self.assertEqual(borda_canto.bottom.color.rgb[-6:], "D9D9D9")

        regras = ws.conditional_formatting["E2:G4"]
        self.assertEqual(len(regras), 4)
        por_formula = {regra.formula[0]: regra.dxf for regra in regras}
        for valor, texto, par, impar in (
            ("APTO", "168821", "DCF5E3", "F0FDF4"),
            ("NÃO APTO", "C62828", "FFD6DC", "FFEBEE"),
        ):
            for paridade, fundo in enumerate((par, impar)):
                estilo = por_formula[f'AND(TRIM(E2)="{valor}",MOD(SUBTOTAL(103,$A$2:$A2)+1,2)={paridade})']
                self.assertEqual(estilo.font.color.rgb[-6:], texto)
                self.assertEqual(estilo.fill.fgColor.rgb[-6:], fundo)

    def test_formulas_dinamicas_indicadores_e_custos(self):
        """Testa a injeção correta de fórmulas dinâmicas do Excel nas abas Indicadores e Custos."""
        import openpyxl
        from core.presenca import (
            criar_aba_indicadores,
            criar_aba_custos,
            exportar_excel,
        )

        relatorio = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Santos", "Carlos Souza"],
            "Presenças": [2, 1, 0],
            "Apto por CH": ["APTO", "APTO", "NÃO APTO"],
        })
        df_part = pd.DataFrame({
            "Participante": ["Alice Silva", "Bruno Santos", "Carlos Souza"],
            "Qtd Presenças": [2, 1, 0],
            "Câmera": [2, 0, 0],
            "Microfone": [1, 1, 0],
            "Total Reações": [5, 2, 0],
            "Mãos levantadas": [1, 2, 0],
        })
        df_enc = pd.DataFrame({
            "ID": [1, 2],
            "Data": ["14/09/2026", "15/09/2026"],
            "CH Realizada": ["04:00:00", "04:00:00"],
            "Tempo Médio": ["03:00:00", "03:00:00"],
        })
        lista_resumos = [
            {"duracao_segundos": 14400, "tempo_medio_segundos": 10800},
            {"duracao_segundos": 14400, "tempo_medio_segundos": 10800},
        ]
        lista_res = [
            pd.DataFrame({"Nome": ["Alice Silva", "Bruno Santos"]}),
            pd.DataFrame({"Nome": ["Alice Silva", "Bruno Santos"]}),
        ]
        df_ind = criar_aba_indicadores(3, relatorio, df_part, df_enc, lista_resumos, lista_res)
        df_custos = criar_aba_custos(
            total_convidados=3,
            relatorio=relatorio,
            quantidade_encontros=2,
            carga_horaria_horas=10.0,
            lista_resumos=lista_resumos,
            lista_resultados_encontros=lista_res,
            config={"CUSTO_TOTAL_EM_REAIS": 3000.0},
        )

        saida = self.temp_dir / "teste_formulas_dinamicas.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_interacoes_participante=df_part,
            df_interacoes_encontro=df_enc,
            df_indicadores=df_ind,
            df_custos=df_custos,
        )

        wb = openpyxl.load_workbook(saida)
        ws_ind = wb["Indicadores"]
        mapa_ind = {str(ws_ind.cell(row=r, column=1).value): ws_ind.cell(row=r, column=2).value for r in range(2, ws_ind.max_row + 1)}

        # Fórmulas na aba Indicadores
        self.assertEqual(mapa_ind["Convidados a participar"], "=MAX(0, COUNTA('Certificação'!A:A) - 1)")
        self.assertEqual(mapa_ind["Participantes totais"], '=COUNTIF(\'Certificação\'!B:B, ">=1")')
        self.assertEqual(mapa_ind["Participantes certificados"], '=COUNTIF(\'Certificação\'!C:C, "APTO")')
        self.assertEqual(mapa_ind["Carga horária realizada"], "=SUM('Interações por encontro'!C:C)")
        self.assertEqual(mapa_ind["Tempo médio de participação"], "06:00:00")
        self.assertEqual(mapa_ind["Taxa de certificação"], "=IF(B2>0, B4/B2, 0)")
        self.assertEqual(mapa_ind["Participações com Câmera"], '=IF(B3>0, COUNTIF(\'Interações por participante\'!C:C, ">=1")/B3, 0)')
        self.assertEqual(mapa_ind["Participações com Microfone"], '=IF(B3>0, COUNTIF(\'Interações por participante\'!D:D, ">=1")/B3, 0)')
        self.assertEqual(mapa_ind["Total de reações"], "=SUM('Interações por participante'!E:E)")
        self.assertEqual(mapa_ind["Total de mãos levantadas"], "=SUM('Interações por participante'!F:F)")

        # Fórmulas na aba Custos
        ws_custos = wb["Custos"]
        mapa_custos = {str(ws_custos.cell(row=r, column=1).value): ws_custos.cell(row=r, column=2).value for r in range(2, ws_custos.max_row + 1)}

        self.assertEqual(mapa_custos["Convidados a participar"], "=Indicadores!B2")
        self.assertEqual(mapa_custos["Participantes totais"], "=Indicadores!B3")
        self.assertEqual(mapa_custos["Participantes certificados"], "=Indicadores!B4")
        self.assertEqual(mapa_custos["Custo total"], 3000.0)
        self.assertEqual(mapa_custos["Quantidade de encontros"], "=MAX(0, COUNTA('Interações por encontro'!A:A) - 1)")
        self.assertEqual(mapa_custos["Carga horária"], "10:00:00")
        self.assertEqual(mapa_custos["Carga horária realizada"], "=Indicadores!B5")
        self.assertEqual(mapa_custos["Tempo médio de participação realizado"], "=Indicadores!B6")
        self.assertEqual(mapa_custos["Custo por convidado"], "=IF(B2>0, B5/B2, 0)")
        self.assertEqual(mapa_custos["Custo por participante"], "=IF(B3>0, B5/B3, 0)")
        self.assertEqual(mapa_custos["Custo por certificado"], "=IF(B4>0, B5/B4, 0)")
        self.assertEqual(mapa_custos["Custo por encontro"], "=IF(B6>0, B5/B6, 0)")
        self.assertEqual(mapa_custos["Custo por hora prevista"], "=IF(B7*24>0, B5/(B7*24), 0)")
        self.assertEqual(mapa_custos["Custo por hora realizada"], "=IF(B8*24>0, B5/(B8*24), IF(B7*24>0, B5/(B7*24), 0))")
        self.assertEqual(mapa_custos["Custo por hora de participação média"], "=IF(B9*24>0, B5/(B9*24), 0)")
        wb.close()

        from datetime import timedelta
        wb_v = openpyxl.load_workbook(saida, data_only=True)
        try:
            self.assertEqual(wb_v["Indicadores"]["B5"].value, timedelta(hours=8))
            self.assertEqual(wb_v["Custos"]["B8"].value, timedelta(hours=8))
        finally:
            wb_v.close()

    def test_horarios_individuais_justificativas_callbacks_e_matriz(self):
        from core.config import obter_configuracao
        from core.validator import validar_estrutura_curso

        raiz = self.temp_dir / "raiz_just"
        staging = self.temp_dir / "staging_just"
        staging.mkdir(parents=True)

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv, index=False)
        definir_servidores_global(arq_serv, raiz=raiz)

        from pptx import Presentation
        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(arq_mod)
        definir_modelo_global(arq_mod, raiz=raiz)

        pasta_curso, _ = criar_curso("Curso Horários Variáveis", raiz=raiz)
        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8",
        )
        importar_convidados(pasta_curso, arq_conv)

        # Encontro 1 (manhã: 08:00 - 12:00), Encontro 2 (tarde: 14:00 - 18:00)
        enc1 = staging / "enc_1.csv"
        enc1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "Bruno Souza\tbruno@anm.gov.br\t4h 0m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/10/26, 8:00:00 AM\t8/10/26, 12:00:00 PM\t4h 0m 0s\talice@anm.gov.br\tParticipante\n"
            "Bruno Souza\t8/10/26, 8:00:00 AM\t8/10/26, 12:00:00 PM\t4h 0m 0s\tbruno@anm.gov.br\tParticipante\n",
            encoding="utf-16",
        )
        enc2 = staging / "enc_2.csv"
        enc2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 2:00:00 PM\n"
            "Hora de término\t8/11/26, 6:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de Saída\tDuração\tEmail\tFunção\n"
            "Alice Silva\t8/11/26, 2:00:00 PM\t8/11/26, 6:00:00 PM\t4h 0m 0s\talice@anm.gov.br\tParticipante\n",
            encoding="utf-16",
        )
        importar_listas_presenca(pasta_curso, [enc1, enc2])

        # Bruno faltou no Encontro 2 -> inicialmente NÃO APTO; após justificativa -> APTO
        salvar_justificativa(
            pasta_curso,
            nome="BRUNO SOUZA",
            email="bruno@anm.gov.br",
            arquivo_encontro="enc_2.csv",
            tempo_abonado_segundos=14400,
            motivo="Missão institucional",
        )

        auditoria = validar_estrutura_curso(pasta_curso)
        config = obter_configuracao(pasta_curso)
        logs = []
        progressos = []

        saida_excel = pasta_curso / "saida" / "relatorio_presencas" / "Relatorio_Just.xlsx"
        df_cert = gerar_relatorio(
            caminho_servidores=auditoria["arquivos"]["servidores"],
            caminho_convocados=auditoria["arquivos"]["convidados"],
            arquivos_presenca=auditoria["arquivos"]["presencas"],
            caminho_saida_excel=saida_excel,
            carga_horaria_horas=config["CARGA_HORARIA"],
            tempo_comparecimento_minutos=config["TEMPO_MINIMO_PRESENCA_MINUTOS"],
            percentual_minimo_carga=config["PERCENTUAL_MINIMO_CARGA"],
            percentual_minimo_encontros=config["PERCENTUAL_MINIMO_ENCONTROS"],
            config=config,
            on_log=lambda nivel, msg: logs.append((nivel, msg)),
            on_progress=lambda a, t, d: progressos.append((a, t, d)),
        )

        self.assertGreater(len(logs), 0)
        self.assertGreater(len(progressos), 0)
        self.assertEqual(progressos[-1][0], progressos[-1][1])

        # Ambos aptos na leitura sem abrir Excel
        df_lido = carregar_relatorio_presenca(saida_excel)
        bruno_lido = df_lido[df_lido["Nome"] == "BRUNO SOUZA"].iloc[0]
        self.assertEqual(bruno_lido["Presenças"], 2)
        self.assertEqual(bruno_lido["Apto por CH"], "APTO")
        self.assertEqual(bruno_lido["Apto em Ambos"], "APTO")

        # Matriz interativa para GUI
        matriz = carregar_matriz_presencas(saida_excel)
        self.assertEqual(len(matriz["titulos_encontros"]), 2)
        bruno_m = next(p for p in matriz["participantes"] if p["nome"] == "BRUNO SOUZA")
        self.assertEqual(bruno_m["encontros"][0]["status"], "Presente")
        self.assertEqual(bruno_m["encontros"][1]["status"], "Justificado")
        self.assertEqual(bruno_m["encontros"][1]["duracao"], "04:00:00")

        # Aba Informações do Curso preserva 11 linhas e indica horários variáveis
        df_info = pd.read_excel(saida_excel, sheet_name="Informações do Curso")
        self.assertEqual(len(df_info), 11)
        mapa_info = dict(zip(df_info["Item"], df_info["Configuração"]))
        self.assertEqual(mapa_info["Horário de Início"], "Variável por encontro")
        self.assertEqual(mapa_info["Horário de Fim"], "Variável por encontro")

    def test_abonar_complementar_carga_em_encontro_com_presenca_parcial(self):
        """Permite abonar tempo adicional em encontro onde o servidor já consta 'Presente' (saída parcial)."""
        df = pd.DataFrame([
            {
                "Nome": "SERVIDORA PARCIAL",
                "Email": "parcial@anm.gov.br",
                "UORG": "SGP",
                "Encontro 1": "01:00:00",
                "Comparecimento 1": "Presente",
                "Presenças": 1,
            }
        ])
        res = aplicar_justificativas(
            df,
            [Path("dia_1.csv")],
            justificativas=[
                {
                    "nome": "SERVIDORA PARCIAL",
                    "email": "parcial@anm.gov.br",
                    "arquivo_encontro": "dia_1.csv",
                    "tempo_abonado_segundos": 14400,
                    "motivo": "Saída antecipada em demanda urgente",
                }
            ],
        )
        self.assertEqual(res.at[0, "Comparecimento 1"], "Justificado")
        self.assertEqual(res.at[0, "Encontro 1"], "4:00:00")
        self.assertEqual(res.at[0, "Presenças"], 1)

        # Mesmo com tempo informado menor que a presença real, preserva a presença registrada
        res_menor = aplicar_justificativas(
            df,
            [Path("dia_1.csv")],
            justificativas=[
                {
                    "nome": "SERVIDORA PARCIAL",
                    "email": "parcial@anm.gov.br",
                    "arquivo_encontro": "dia_1.csv",
                    "tempo_abonado_segundos": 1800,
                }
            ],
        )
        self.assertEqual(res_menor.at[0, "Comparecimento 1"], "Justificado")
        self.assertEqual(res_menor.at[0, "Encontro 1"], "1:00:00")

    def test_aplicar_borda_externa_tabela_casos_limite(self):
        """Valida contorno externo em tabelas 1x1, 1 linha, 1 coluna e preservação de bordas internas."""
        import openpyxl
        from core.presenca.excel_helpers import aplicar_borda_externa_tabela, borda_fina_cinza

        # 1. Tabela 1x1 (célula única recebe os 4 lados)
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        ws1.append(["Única"])
        aplicar_borda_externa_tabela(ws1)
        b1 = ws1["A1"].border
        for lado in (b1.left, b1.right, b1.top, b1.bottom):
            self.assertEqual(lado.style, "thin")
            self.assertEqual(lado.color.rgb[-6:], "D9D9D9")

        # 2. Tabela com 1 linha e 3 colunas (sem grade vertical interna)
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.append(["Col A", "Col B", "Col C"])
        aplicar_borda_externa_tabela(ws2)
        self.assertEqual(ws2["A1"].border.left.style, "thin")
        self.assertIsNone(ws2["A1"].border.right.style)
        self.assertEqual(ws2["B1"].border.top.style, "thin")
        self.assertEqual(ws2["B1"].border.bottom.style, "thin")
        self.assertIsNone(ws2["B1"].border.left.style)
        self.assertIsNone(ws2["B1"].border.right.style)
        self.assertEqual(ws2["C1"].border.right.style, "thin")

        # 3. Tabela preservando borda interna existente em célula de borda
        wb3 = openpyxl.Workbook()
        ws3 = wb3.active
        ws3.append(["Item", "Valor"])
        ws3.append(["Chave", 10])
        ws3["A2"].border = borda_fina_cinza()
        ws3["B2"].border = borda_fina_cinza()
        aplicar_borda_externa_tabela(ws3)
        for coord in ("A2", "B2"):
            b = ws3[coord].border
            for lado in (b.left, b.right, b.top, b.bottom):
                self.assertEqual(lado.style, "thin")
                self.assertEqual(lado.color.rgb[-6:], "D9D9D9")
        self.assertEqual(ws3["A1"].border.top.style, "thin")
        self.assertEqual(ws3["A1"].border.left.style, "thin")
        self.assertEqual(ws3["B1"].border.top.style, "thin")
        self.assertEqual(ws3["B1"].border.right.style, "thin")


if __name__ == "__main__":
    unittest.main()
