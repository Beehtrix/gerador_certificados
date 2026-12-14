"""Testes unitários de regras de presença, aptidão e construção de abas do relatório."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest

import pandas as pd

from tests._fixtures import TempDirTestCase
from core.presenca import (
    calcular_encontros_minimos,
    criar_dados_do_encontro,
    adicionar_encontros_presenca,
    criar_aba_presencas,
    organizar_colunas,
    adicionar_aptidao,
    criar_aba_interacoes_participante,
    criar_aba_interacoes_encontro,
    criar_aba_indicadores,
    criar_aba_custos,
    exportar_excel,
)


class TestPresencaRegrasAbas(TempDirTestCase):

    def test_calcular_encontros_minimos(self):
        # Curso de 1 encontro com 75% deve exigir 1 encontro de presença (não 0!)
        self.assertEqual(calcular_encontros_minimos(1, 0.75), 1)
        # Curso de 2 encontros com 75% exige 2 encontros (1.5 arredonda para cima)
        self.assertEqual(calcular_encontros_minimos(2, 0.75), 2)
        # Curso de 4 encontros com 75% exige 3 encontros
        self.assertEqual(calcular_encontros_minimos(4, 0.75), 3)
        # Curso de 5 encontros com 75% exige 4 encontros (3.75 arredonda para cima)
        self.assertEqual(calcular_encontros_minimos(5, 0.75), 4)
        # Sem exigência de presença
        self.assertEqual(calcular_encontros_minimos(1, 0.0), 0)

    def test_aptidao_encontros_curso_um_dia(self):
        # Simula relatório com 1 encontro de curso:
        # Pessoa A esteve presente (Presenças = 1)
        # Pessoa B esteve ausente (Presenças = 0)
        df_simulado = pd.DataFrame({
            "Nome": ["Pessoa A", "Pessoa B"],
            "Presenças": [1, 0],
        })
        carga_segundos = pd.Series([7200, 0])  # 2h e 0h
        resultado = adicionar_aptidao(
            relatorio=df_simulado,
            carga_segundos=carga_segundos,
            quantidade_encontros=1,
            carga_horaria_horas=2.0,
            percentual_minimo_carga=0.75,
            percentual_minimo_encontros=0.75,
        )

        apto_a = resultado[resultado["Nome"] == "Pessoa A"].iloc[0]
        apto_b = resultado[resultado["Nome"] == "Pessoa B"].iloc[0]

        # Pessoa A esteve presente no único encontro -> APTO
        self.assertEqual(apto_a["Apto por Presença"], "APTO")
        self.assertEqual(apto_a["Apto por Encontros"], "APTO")
        self.assertEqual(apto_a["Apto em Ambos"], "APTO")

        # Pessoa B NÃO esteve presente -> NÃO APTO
        self.assertEqual(apto_b["Apto por Presença"], "NÃO APTO")
        self.assertEqual(apto_b["Apto por Encontros"], "NÃO APTO")
        self.assertEqual(apto_b["Apto em Ambos"], "NÃO APTO")

    def test_colunas_encontros_e_organizar_colunas(self):
        df_res = pd.DataFrame({
            "Nome": ["Alice"],
            "Email": ["alice@anm.gov.br"],
            "Duração da Reunião": ["01:30:00"],
            "Compareceu": ["Presente"],
        })
        encontro1 = criar_dados_do_encontro(df_res, 1)
        self.assertIn("Encontro 1", encontro1.columns)
        self.assertIn("Comparecimento 1", encontro1.columns)

        convocados = pd.DataFrame({"Nome": ["Alice"], "UORG": ["SGP"], "Email": ["alice@anm.gov.br"], "Presenças": [1]})
        rel = adicionar_encontros_presenca(convocados, [encontro1])
        self.assertEqual(rel.iloc[0]["Encontro 1"], "1:30:00")
        self.assertEqual(rel.iloc[0]["Comparecimento 1"], "Presente")

        rel["CH Total"] = "01:30:00"
        rel["% da CH Total"] = 1.0
        rel["Apto por CH"] = "APTO"
        rel["Apto por Presença"] = "APTO"
        rel["Apto em Ambos"] = "APTO"

        organizado = organizar_colunas(rel, 1)
        self.assertEqual(
            list(organizado.columns),
            ["Nome", "UORG", "Email", "Presenças", "CH Total", "% da CH Total", "Apto por CH", "Apto por Presença", "Apto em Ambos"]
        )
        self.assertNotIn("Encontro 1", organizado.columns)
        self.assertNotIn("Comparecimento 1", organizado.columns)

        aba_presencas = criar_aba_presencas(rel, 1)
        self.assertEqual(
            list(aba_presencas.columns),
            ["Nome", "Encontro 1", "Comparecimento 1"]
        )

    def test_formatar_valor_configuracao(self):
        from core.presenca import formatar_valor_configuracao

        config = {
            "NOME_DO_CURSO": "Segurança de Barragens",
            "DATA_INICIO": "17/08/2026",
            "DATA_FIM": "",
        }

        # Carga horária
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", 20, config), "20 horas")
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", 1, config), "1 hora")
        self.assertEqual(formatar_valor_configuracao("CARGA_HORARIA", "16,5", config), "16.5 horas")

        # Percentuais
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_CARGA", 0.75, config), "75%")
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_ENCONTROS", "75%", config), "75%")
        self.assertEqual(formatar_valor_configuracao("PERCENTUAL_MINIMO_CARGA", 0.8, config), "80%")

        # Tempo de permanência
        self.assertEqual(formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", 30, config), "30 minutos")
        self.assertEqual(formatar_valor_configuracao("TEMPO_MINIMO_PRESENCA_MINUTOS", 1, config), "1 minuto")

        # Data de fim vazia (curso de 1 dia)
        self.assertIn("Curso de 1 dia", formatar_valor_configuracao("DATA_FIM", "", config))

        # Assunto do email com renderização centralizada dos marcadores do curso (preservando {nome_participante})
        cfg_assunto = {**config, "CARGA_HORARIA": 20}
        self.assertEqual(
            formatar_valor_configuracao(
                "ASSUNTO_EMAIL",
                "Certificado - Curso {nome_curso} ({carga_horaria}, {periodo}) - {nome_participante}",
                cfg_assunto,
            ),
            "Certificado - Curso Segurança de Barragens (20 horas, 17 de agosto de 2026) - {nome_participante}",
        )

    def test_criar_aba_informacoes_curso_estrutura(self):
        from core.presenca import criar_aba_informacoes_curso

        config = {
            "NOME_DO_CURSO": "Ambientação ANM",
            "CARGA_HORARIA": 24,
            "DATA_INICIO": "01/09/2026",
            "DATA_FIM": "05/09/2026",
            "LOCAL_EMISSAO": "Brasília — DF",
            "DATA_EMISSAO": "05/09/2026",
            "PERCENTUAL_MINIMO_CARGA": 0.75,
            "PERCENTUAL_MINIMO_ENCONTROS": 0.75,
            "TEMPO_MINIMO_PRESENCA_MINUTOS": 45,
        }

        df_info = criar_aba_informacoes_curso(config)

        # 3 colunas amigáveis: Item, Configuração, Observação
        self.assertEqual(list(df_info.columns), ["Item", "Configuração", "Observação"])
        self.assertEqual(len(df_info), 11)

        # Todas as observações devem estar preenchidas com explicações
        for obs in df_info["Observação"]:
            self.assertTrue(len(obs) > 10)

        # Valores e itens devem estar devidamente formatados e amigáveis (sem parênteses com tags)
        for item in df_info["Item"]:
            self.assertNotIn("(", item)
            self.assertNotIn(")", item)
            self.assertNotIn("EMAIL", item.upper())

        mapa = dict(zip(df_info["Item"], df_info["Configuração"]))
        self.assertEqual(mapa["Carga Horária"], "24 horas")
        self.assertEqual(mapa["Tempo Mínimo de Permanência na Reunião"], "45 minutos")
        self.assertIn(mapa["Percentual Mínimo de Carga Horária"], (0.75, "75%"))

    def test_construcao_e_calculos_das_tres_novas_abas(self):
        # 1. Base consolidada
        relatorio = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br", "carlos@anm.gov.br", "daniel@anm.gov.br"],
            "Presenças": [2, 1, 1, 0],
            "Apto por CH": ["APTO", "NÃO APTO", "NÃO APTO", "NÃO APTO"],
        })

        # Encontro 1
        res_e1 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Compareceu": ["Presente", "Presente", "Ausente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "04:00:00", "00:00:00", "00:00:00"],
        })
        int_e1 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA"],
            "Email": ["alice@anm.gov.br", "bruno@anm.gov.br"],
            "camera_qtd": [1, 0],
            "camera_ligou": [1, 0],
            "microfone_qtd": [2, 0],
            "microfone_ligou": [1, 0],
            "maos_qtd": [1, 0],
            "reacoes_qtd": [4, 0],
        })
        resumo_e1 = {
            "data": "14/09/2026",
            "duracao_str": "4h 2m 32s",
            "duracao_segundos": 14552,
            "tempo_medio_str": "3h 0m 0s",
            "tempo_medio_segundos": 10800,
        }

        # Encontro 2
        res_e2 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "BRUNO SOUZA", "CARLOS PEREIRA", "DANIEL LIMA"],
            "Compareceu": ["Presente", "Ausente", "Presente", "Ausente"],
            "Duração da Reunião": ["04:00:00", "00:00:00", "04:00:00", "00:00:00"],
        })
        int_e2 = pd.DataFrame({
            "Nome": ["ALICE SILVA", "CARLOS PEREIRA"],
            "Email": ["alice@anm.gov.br", "carlos@anm.gov.br"],
            "camera_qtd": [1, 1],
            "camera_ligou": [1, 1],
            "microfone_qtd": [1, 0],
            "microfone_ligou": [1, 0],
            "maos_qtd": [2, 0],
            "reacoes_qtd": [3, 1],
        })
        resumo_e2 = {
            "data": "15/09/2026",
            "duracao_str": "4h 2m 32s",
            "duracao_segundos": 14552,
            "tempo_medio_str": "3h 0m 0s",
            "tempo_medio_segundos": 10800,
        }

        lista_int = [int_e1, int_e2]
        lista_res = [res_e1, res_e2]
        lista_resumos = [resumo_e1, resumo_e2]

        # Geração da Aba 1 (Interações por participante)
        df_aba1 = criar_aba_interacoes_participante(relatorio, lista_int, lista_res)
        self.assertEqual(
            list(df_aba1.columns),
            [
                "Participante",
                "Qtd Presenças",
                "Câmera",
                "% Câmera",
                "Microfone",
                "% Microfone",
                "Mãos levantadas",
                "Total Reações",
            ]
        )
        # Alice: 2 presenças, ligou câmera nos 2 (100%), ligou mic nos 2 (100%), 3 mãos, 7 reações
        alice_aba1 = df_aba1[df_aba1["Participante"] == "ALICE SILVA"].iloc[0]
        self.assertEqual(alice_aba1["Qtd Presenças"], 2)
        self.assertEqual(alice_aba1["Câmera"], 2)
        self.assertEqual(alice_aba1["% Câmera"], 1.0)
        self.assertEqual(alice_aba1["Microfone"], 2)
        self.assertEqual(alice_aba1["% Microfone"], 1.0)
        self.assertEqual(alice_aba1["Mãos levantadas"], 3)
        self.assertEqual(alice_aba1["Total Reações"], 7)

        # Daniel: 0 presenças -> cobertura 0.0 sem ZeroDivisionError
        daniel_aba1 = df_aba1[df_aba1["Participante"] == "DANIEL LIMA"].iloc[0]
        self.assertEqual(daniel_aba1["Qtd Presenças"], 0)
        self.assertEqual(daniel_aba1["Câmera"], 0)
        self.assertEqual(daniel_aba1["% Câmera"], 0.0)

        # Geração da Aba 2 (Interações por encontro)
        df_aba2 = criar_aba_interacoes_encontro(4, lista_resumos, lista_int, lista_res)
        self.assertEqual(
            list(df_aba2.columns),
            ["ID", "Data", "CH Realizada", "Tempo Médio", "Presentes", "Ligou a câmera", "Ligou o microfone", "Levantou a mão", "Reações"]
        )
        self.assertEqual(len(df_aba2), 2)
        e1 = df_aba2.iloc[0]
        self.assertEqual(e1["ID"], 1)
        self.assertEqual(e1["Data"], "14/09/2026")
        self.assertAlmostEqual(e1["CH Realizada"], 14552 / 86400.0, places=6)
        self.assertEqual(e1["Tempo Médio"], "03:00:00")
        self.assertEqual(e1["Presentes"], "2 de 4")
        self.assertEqual(e1["Ligou a câmera"], "1 de 2")
        self.assertEqual(e1["Ligou o microfone"], "1 de 2")
        self.assertEqual(e1["Levantou a mão"], 1)
        self.assertEqual(e1["Reações"], 4)

        # Geração da Aba 3 (Indicadores)
        df_aba3 = criar_aba_indicadores(4, relatorio, df_aba1, df_aba2, lista_resumos, lista_res)
        self.assertEqual(list(df_aba3.columns), ["Indicador", "Resultado"])
        mapa_ind = dict(zip(df_aba3["Indicador"], df_aba3["Resultado"]))
        self.assertEqual(mapa_ind["Convidados a participar"], 4)
        self.assertEqual(mapa_ind["Participantes totais"], 3)  # Alice, Bruno, Carlos
        self.assertEqual(mapa_ind["Participantes certificados"], 1)  # Alice
        self.assertAlmostEqual(mapa_ind["Carga horária realizada"], 29104 / 86400.0, places=6)
        self.assertEqual(mapa_ind["Tempo médio de participação"], "06:00:00")
        self.assertEqual(mapa_ind["Taxa de certificação"], 1 / 4)
        self.assertEqual(mapa_ind["Participações com Câmera"], 2 / 3)  # Alice e Carlos
        self.assertEqual(mapa_ind["Participações com Microfone"], 1 / 3)  # Alice
        self.assertEqual(mapa_ind["Total de reações"], 8)
        self.assertEqual(mapa_ind["Total de mãos levantadas"], 3)

    def test_criar_aba_custos_e_formatacao(self):
        """Testa geração da aba Custos e sua formatação no Excel."""
        import openpyxl

        relatorio = pd.DataFrame({
            "Nome": ["Alice", "Bruno", "Carlos", "Diana", "Eduardo"],
            "Presenças": [2, 1, 0, 2, 1],
            "Apto por CH": ["APTO", "APTO", "NÃO APTO", "APTO", "NÃO APTO"],
        })
        lista_resumos = [
            {"duracao_segundos": 7200, "tempo_medio_segundos": 3600},  # 2 horas duracao, 1 hora tempo medio
            {"duracao_segundos": 7200, "tempo_medio_segundos": 3600},  # 2 horas -> total 4h duracao, 2h tempo medio
        ]
        lista_resultados = [
            pd.DataFrame({"Nome": ["Alice", "Bruno"]}),
            pd.DataFrame({"Nome": ["Alice", "Diana"]}),
        ]
        config = {
            "CUSTO_TOTAL_EM_REAIS": 4000.0,
            "CARGA_HORARIA": 10.0,
        }

        df_custos = criar_aba_custos(
            total_convidados=5,
            relatorio=relatorio,
            quantidade_encontros=2,
            carga_horaria_horas=10.0,
            lista_resumos=lista_resumos,
            lista_resultados_encontros=lista_resultados,
            config=config,
        )

        self.assertEqual(len(df_custos), 15)
        mapa = dict(zip(df_custos["Item"], df_custos["Valor"]))
        self.assertEqual(mapa["Convidados a participar"], 5)
        self.assertEqual(mapa["Participantes totais"], 4)  # Alice, Bruno, Diana, Eduardo
        self.assertEqual(mapa["Participantes certificados"], 3)  # Alice, Bruno, Diana
        self.assertEqual(mapa["Custo total"], 4000.0)
        self.assertEqual(mapa["Quantidade de encontros"], 2)
        self.assertEqual(mapa["Carga horária"], "10:00:00")
        self.assertAlmostEqual(mapa["Carga horária realizada"], 14400 / 86400.0, places=6)
        self.assertEqual(mapa["Tempo médio de participação realizado"], "02:00:00")
        self.assertEqual(mapa["Custo por convidado"], 800.0)
        self.assertEqual(mapa["Custo por participante"], 1000.0)
        self.assertAlmostEqual(mapa["Custo por certificado"], 4000.0 / 3)
        self.assertEqual(mapa["Custo por encontro"], 2000.0)
        self.assertEqual(mapa["Custo por hora prevista"], 400.0)  # 4000 / 10h previstas
        self.assertEqual(mapa["Custo por hora realizada"], 1000.0)  # 4000 / 4h realizadas
        self.assertEqual(mapa["Custo por hora de participação média"], 2000.0)  # 4000 / 2h tempo medio

        # Valida exportação e openpyxl
        saida = self.temp_dir / "teste_aba_custos.xlsx"
        exportar_excel(
            relatorio=relatorio,
            caminho_saida=saida,
            df_custos=df_custos,
        )

        wb = openpyxl.load_workbook(saida)
        self.assertIn("Custos", wb.sheetnames)
        ws = wb["Custos"]
        self.assertGreaterEqual(ws.column_dimensions["A"].width, 36)
        self.assertEqual(ws.column_dimensions["B"].width, 24)

        # Checa células de custo com formatação de moeda R$ #,##0.00
        for r in range(2, ws.max_row + 1):
            item = str(ws.cell(row=r, column=1).value)
            cel = ws.cell(row=r, column=2)
            if "Custo" in item:
                self.assertIn("R$", cel.number_format)
                if item == "Custo total":
                    self.assertIsInstance(cel.value, (int, float))
                else:
                    self.assertTrue(str(cel.value).startswith("=IF("))

    def test_calcular_duracao_realizada_recorte_bilateral_unilateral_e_teto_previsto(self):
        from datetime import datetime
        from core.presenca import (
            calcular_duracao_realizada_encontro_segundos,
            calcular_duracoes_realizadas_encontros,
        )

        resumo = {
            "datetime": datetime(2026, 9, 15, 8, 0, 0),
            "datetime_fim": datetime(2026, 9, 15, 12, 0, 0),
            "duracao_segundos": 14400,  # 4h sala aberta
        }
        # Recorte bilateral 09:00-11:00 -> 2h
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(resumo, horario_inicio="09:00", horario_fim="11:00"),
            7200,
        )
        # Recorte unilateral só início 09:00 -> 09:00-12:00 = 3h
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(resumo, horario_inicio="09:00", horario_fim=None),
            10800,
        )
        # Recorte unilateral só fim 11:00 -> 08:00-11:00 = 3h
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(resumo, horario_inicio=None, horario_fim="11:00"),
            10800,
        )
        # Fallback para limites da Seção 3 quando Seção 1 não tem timestamps
        df_ativ = pd.DataFrame({
            "Nome": ["Alice", "Bruno"],
            "Horário de entrada": ["9/15/26, 8:00:00 AM", "9/15/26, 8:15:00 AM"],
            "Horário de Saída": ["9/15/26, 11:30:00 AM", "9/15/26, 12:00:00 PM"],
        })
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(
                {"duracao_segundos": 14400},
                df_atividades=df_ativ,
                horario_inicio="09:00",
                horario_fim=None,
            ),
            10800,
        )
        # Sem timestamps, recorte bilateral limita pela largura da janela
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(
                {"duracao_segundos": 14400},
                horario_inicio="09:00",
                horario_fim="11:00",
            ),
            7200,
        )
        # Sem recorte configurado, não ultrapassa o tempo previsto
        self.assertEqual(
            calcular_duracao_realizada_encontro_segundos(resumo, duracao_prevista_seg=7200),
            7200,
        )
        # Múltiplos encontros sem recorte respeitam teto da carga horária prevista
        durs = calcular_duracoes_realizadas_encontros(
            lista_resumos=[{"duracao_segundos": 16200}, {"duracao_segundos": 16200}],
            carga_horaria_horas=8.0,
        )
        self.assertEqual(durs, [14400, 14400])


if __name__ == "__main__":
    unittest.main()
