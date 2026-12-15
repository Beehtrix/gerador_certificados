"""Testes unitários de configuração, validação, repositório e relatório Excel de Palestras."""

from datetime import datetime
import os
from pathlib import Path
import sys
import unittest

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import openpyxl
import pandas as pd

from core.config import (
    TIPO_EVENTO_CURSO,
    TIPO_EVENTO_PALESTRA,
    ConfigValidationError,
    CursoConfig,
    EncontroConfig,
    carregar_curso_json,
    salvar_curso_json,
    validar_curso_config,
)
from core.cursos_repo import (
    criar_curso,
    criar_palestra,
    excluir_palestra,
    importar_convidados,
    importar_listas_presenca,
    listar_cursos,
    listar_palestras,
    obter_palestra,
)
from core.presenca import (
    UORG_EXTERNO,
    carregar_relatorio_palestra,
    gerar_relatorio_palestra,
)
from core.validator import ValidationError, validar_estrutura_palestra
from tests._fixtures import TempDirTestCase


class TestPalestrasCore(TempDirTestCase):

    def _criar_csv_teams_palestra(
        self,
        caminho: Path,
        data_us: str = "9/15/26",
        duracao_str: str = "2h 0m 0s",
        tempo_medio_str: str = "1h 30m 0s",
    ) -> Path:
        conteudo = (
            "1. Resumo\n"
            f"Hora de início\t{data_us}, 2:00:00 PM\n"
            f"Hora de término\t{data_us}, 4:00:00 PM\n"
            f"Duração da reunião\t{duracao_str}\n"
            f"Tempo médio de participação\t{tempo_medio_str}\n"
            "2. Participantes\n"
            "Nome\tPrimeira entrada\tÚltima saída\tDuração da Reunião\tEmail\t"
            "Compromisso: Câmera Ligada\tCompromisso: Desativar Mudo\t"
            "Compromisso: Levantar as mãos\tEnvolvimento: Reação - Curtir\n"
            f"Alice Silva\t{data_us}, 2:00:00 PM\t{data_us}, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\t2\t3\t1\t4\n"
            f"Convidado Externo\t{data_us}, 2:05:00 PM\t{data_us}, 3:35:00 PM\t1h 30m 0s\texterno@empresa.com\t0\t1\t0\t2\n"
            f"Visitante Rapido\t{data_us}, 2:10:00 PM\t{data_us}, 2:20:00 PM\t10m 0s\trapido@anm.gov.br\t0\t0\t0\t1\n"
            f"Palestrante Oficial\t{data_us}, 1:55:00 PM\t{data_us}, 4:05:00 PM\t2h 10m 0s\tpalestrante@anm.gov.br\t1\t5\t0\t0\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de saída\tDuração\tEmail\n"
            f"Alice Silva\t{data_us}, 2:00:00 PM\t{data_us}, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\n"
            f"Convidado Externo\t{data_us}, 2:05:00 PM\t{data_us}, 3:35:00 PM\t1h 30m 0s\texterno@empresa.com\n"
            f"Visitante Rapido\t{data_us}, 2:10:00 PM\t{data_us}, 2:20:00 PM\t10m 0s\trapido@anm.gov.br\n"
            f"Palestrante Oficial\t{data_us}, 1:55:00 PM\t{data_us}, 4:05:00 PM\t2h 10m 0s\tpalestrante@anm.gov.br\n"
        )
        caminho.write_text(conteudo, encoding="utf-16")
        return caminho

    def test_repositorio_listagem_separada_e_substituicao_unica_presenca(self):
        raiz = self.temp_dir / "raiz"
        staging = self.temp_dir / "staging"
        staging.mkdir()

        pasta_c, cfg_c = criar_curso("Curso Regular ANM", raiz=raiz)
        pasta_p, cfg_p = criar_palestra("Palestra Integridade", raiz=raiz)

        self.assertEqual(cfg_c.tipo_evento, TIPO_EVENTO_CURSO)
        self.assertEqual(cfg_p.tipo_evento, TIPO_EVENTO_PALESTRA)
        self.assertTrue(cfg_p.id_curso.startswith(f"p_{datetime.now().year}_"))
        self.assertFalse((pasta_p / "saida" / "certificados_pdf").exists())
        self.assertTrue((pasta_p / "saida" / "relatorio_presencas").is_dir())

        cursos = listar_cursos(raiz=raiz)
        palestras = listar_palestras(raiz=raiz)
        self.assertEqual([c["id_curso"] for c in cursos], [cfg_c.id_curso])
        self.assertEqual([p["id_curso"] for p in palestras], [cfg_p.id_curso])

        # Importar primeira lista e depois segunda lista deve SUBSTITUIR (apenas 1 encontro)
        csv_1 = self._criar_csv_teams_palestra(staging / "palestra_v1.csv", data_us="9/10/26", duracao_str="1h 30m 0s")
        csv_2 = self._criar_csv_teams_palestra(staging / "palestra_v2.csv", data_us="9/15/26", duracao_str="2h 0m 0s")

        cfg_1 = importar_listas_presenca(pasta_p, [csv_1])
        self.assertEqual(len(cfg_1.encontros), 1)
        self.assertEqual(cfg_1.encontros[0].arquivo, "palestra_v1.csv")
        self.assertEqual(cfg_1.carga_horaria, 1.5)
        self.assertEqual(cfg_1.data_inicio, "10/09/2026")
        self.assertEqual(cfg_1.data_emissao, "")

        cfg_2 = importar_listas_presenca(pasta_p, [csv_2])
        self.assertEqual(len(cfg_2.encontros), 1)
        self.assertEqual(cfg_2.encontros[0].arquivo, "palestra_v2.csv")
        self.assertFalse((pasta_p / "entrada" / "presencas" / "palestra_v1.csv").exists())
        self.assertEqual(cfg_2.carga_horaria, 2)
        self.assertEqual(cfg_2.data_inicio, "15/09/2026")

        _, carregada = obter_palestra(cfg_p.id_curso, raiz=raiz)
        self.assertTrue(carregada.eh_palestra)
        excluir_palestra(pasta_p)
        self.assertEqual(listar_palestras(raiz=raiz), [])
        self.assertEqual(len(listar_cursos(raiz=raiz)), 1)

    def test_validacao_config_e_estrutura_palestra(self):
        # Valida sem data_emissao, local_emissao e corpo_email
        cfg_ok = CursoConfig(
            id_curso="p_2026_001",
            nome_do_curso="Palestra de Teste",
            tipo_evento=TIPO_EVENTO_PALESTRA,
            palestrante="Dra. Ana",
            observacoes="Tema IA",
            carga_horaria=2.0,
            data_inicio="15/09/2026",
            tempo_minimo_presenca_minutos=30,
            corpo_email="",
        )
        norm = validar_curso_config(cfg_ok)
        self.assertEqual(norm["TIPO_EVENTO"], TIPO_EVENTO_PALESTRA)
        self.assertEqual(norm["PALESTRANTE"], "Dra. Ana")
        self.assertEqual(norm["OBSERVACOES"], "Tema IA")
        self.assertEqual(norm["DATA_EMISSAO"], "")

        # Retrocompatibilidade: JSON antigo sem tipo_evento continua sendo curso
        arq_legado = self.temp_dir / "curso_legado.json"
        salvar_curso_json(arq_legado, CursoConfig(id_curso="c_2026_001", nome_do_curso="Legado"))
        raw = arq_legado.read_text(encoding="utf-8")
        arq_legado.write_text(raw.replace('"tipo_evento": "curso",', ""), encoding="utf-8")
        self.assertFalse(carregar_curso_json(arq_legado).eh_palestra)

        # Erros quando falta nome, duração ou data
        with self.assertRaises(ConfigValidationError) as ctx:
            validar_curso_config(CursoConfig(tipo_evento=TIPO_EVENTO_PALESTRA, nome_do_curso="", carga_horaria=0, data_inicio=""))
        msgs = "\n".join(ctx.exception.errors)
        self.assertIn("Nome da palestra", msgs)
        self.assertIn("Duração prevista", msgs)
        self.assertIn("Data da palestra", msgs)

        # Validação estrutural: falha sem presença, passa sem convidados, servidores e pptx
        raiz = self.temp_dir / "raiz_val"
        pasta_p, _ = criar_palestra("Palestra Estrutural", raiz=raiz)
        with self.assertRaises(ValidationError):
            validar_estrutura_palestra(pasta_p, raiz_dados=raiz)

        csv_p = self._criar_csv_teams_palestra(self.temp_dir / "pres.csv")
        importar_listas_presenca(pasta_p, [csv_p])
        aud = validar_estrutura_palestra(pasta_p, raiz_dados=raiz)
        self.assertIsNone(aud["arquivos"]["servidores"])
        self.assertIsNone(aud["arquivos"]["convidados"])
        self.assertIsNone(aud["arquivos"]["modelo_ppt"])
        self.assertEqual(aud["arquivos"]["presenca"].name, "pres.csv")

    def test_relatorio_palestra_completo_com_convidados_servidores_e_custos(self):
        raiz = self.temp_dir / "raiz_full"
        staging = self.temp_dir / "staging_full"
        staging.mkdir()

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "VISITANTE RAPIDO"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "rapido@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "CONVIDADO EXTERNO <externo@empresa.com>\n"
            "VISITANTE RAPIDO <rapido@anm.gov.br>\n"
            "AUSENTE CONVIDADO <ausente@anm.gov.br>\n"
            "PALESTRANTE OFICIAL <palestrante@anm.gov.br>\n",
            encoding="utf-8",
        )

        pasta_p, cfg_p = criar_palestra("Palestra Governança", raiz=raiz)
        importar_convidados(pasta_p, arq_conv)
        csv_p = self._criar_csv_teams_palestra(staging / "palestra.csv")
        cfg_p = importar_listas_presenca(pasta_p, [csv_p])
        cfg_p.palestrante = "Palestrante Oficial"
        cfg_p.observacoes = "Evento SGP"
        cfg_p.custo_total_em_reais = 1000.0
        cfg_p.tempo_minimo_presenca_minutos = 30
        cfg_p.ignorar_emails = ["palestrante@anm.gov.br"]
        salvar_curso_json(pasta_p / "curso.json", cfg_p)

        cfg_val = validar_curso_config(cfg_p)
        saida_xlsx = pasta_p / "saida" / "relatorio_presencas" / "Relatório de Palestra - Palestra Governança.xlsx"
        res = gerar_relatorio_palestra(
            arquivo_presenca=pasta_p / "entrada" / "presencas" / "palestra.csv",
            caminho_saida_excel=saida_xlsx,
            duracao_prevista_horas=cfg_val["CARGA_HORARIA"],
            tempo_comparecimento_minutos=cfg_val["TEMPO_MINIMO_PRESENCA_MINUTOS"],
            caminho_servidores=arq_serv,
            caminho_convocados=pasta_p / "entrada" / "convidados" / "convidados.csv",
            config=cfg_val,
        )

        self.assertTrue(res["caminho_saida"].is_file())
        self.assertEqual(UORG_EXTERNO, "Externo")
        wb_f = openpyxl.load_workbook(res["caminho_saida"], data_only=False)
        self.assertEqual(
            wb_f.sheetnames,
            ["Participantes", "Indicadores", "Participação por UORG", "Custos", "Informações da Palestra"],
        )

        # Verifica larguras compactas sem quebra de linha no cabeçalho e sem corte de texto na aba Participantes
        ws_part_f = wb_f["Participantes"]
        self.assertIsNone(ws_part_f.row_dimensions[1].height)
        widths_part = {}
        for col_idx in range(1, ws_part_f.max_column + 1):
            cel_cab = ws_part_f.cell(row=1, column=col_idx)
            self.assertFalse(bool(cel_cab.alignment.wrap_text))
            cab_txt = str(cel_cab.value)
            letra = openpyxl.utils.get_column_letter(col_idx)
            w = float(ws_part_f.column_dimensions[letra].width)
            widths_part[cab_txt] = w
            self.assertGreaterEqual(w, len(cab_txt) + 3.0)
            if cab_txt in ("Nome", "UORG", "E-mail", "Status", "Convidado"):
                maior_val = max(
                    len(str(ws_part_f.cell(row=r, column=col_idx).value or ""))
                    for r in range(2, ws_part_f.max_row + 1)
                )
                self.assertGreater(w, maior_val)
        self.assertLessEqual(widths_part["ID"], 8.5)
        self.assertLessEqual(widths_part["Tempo"], 11.0)
        self.assertLessEqual(widths_part["% Duração"], 12.5)
        self.assertLessEqual(widths_part["Câmera"], 9.5)
        self.assertLessEqual(widths_part["Reações"], 10.5)
        self.assertLessEqual(widths_part["Mãos"], 8.0)
        self.assertEqual(ws_part_f["A1"].value, "ID")
        self.assertEqual([ws_part_f.cell(r, 1).value for r in range(2, 6)], [1, 2, 3, 4])

        # Verifica fórmulas na aba Indicadores e Custos
        ws_ind_f = wb_f["Indicadores"]
        formulas_ind = {ws_ind_f.cell(r, 1).value: ws_ind_f.cell(r, 2).value for r in range(2, ws_ind_f.max_row + 1)}
        self.assertTrue(str(formulas_ind["Convidados / inscritos"]).startswith("=COUNTIF("))
        self.assertTrue(str(formulas_ind["Participantes totais"]).startswith("=COUNTIF("))
        self.assertTrue(str(formulas_ind["Participantes não convidados"]).startswith("=COUNTIFS("))
        self.assertTrue(str(formulas_ind["Taxa de comparecimento"]).startswith("=IF("))
        self.assertIn("COUNTA('Participantes'!", str(formulas_ind["Taxa de comparecimento"]))
        self.assertTrue(str(formulas_ind["Taxa média de retenção"]).startswith("=IF("))

        ws_cust_f = wb_f["Custos"]
        formulas_cust = {ws_cust_f.cell(r, 1).value: ws_cust_f.cell(r, 2).value for r in range(2, ws_cust_f.max_row + 1)}
        self.assertTrue(str(formulas_cust["Custo por participante"]).startswith("=IF("))
        self.assertNotIn("Custo por certificado", formulas_cust)

        ws_uorg_f = wb_f["Participação por UORG"]
        for r in range(1, ws_uorg_f.max_row + 1):
            self.assertIsNone(ws_uorg_f.row_dimensions[r].height)

        self.assertEqual(ws_part_f.auto_filter.ref, f"A1:L{ws_part_f.max_row}")
        self.assertEqual(ws_uorg_f.auto_filter.ref, f"A1:D{ws_uorg_f.max_row}")
        self.assertEqual(ws_uorg_f["A1"].value, "ID")
        self.assertEqual([ws_uorg_f.cell(r, 1).value for r in range(2, 4)], [1, 2])
        self.assertIsNone(wb_f["Indicadores"].auto_filter.ref)
        self.assertIsNone(wb_f["Custos"].auto_filter.ref)
        self.assertIsNone(wb_f["Informações da Palestra"].auto_filter.ref)
        for aba_cf in (ws_part_f, ws_uorg_f):
            formulas_cf = [r.formula[0] for faixa in aba_cf.conditional_formatting for r in faixa.rules]
            for paridade in (0, 1):
                self.assertIn(f"MOD(SUBTOTAL(103,$A$2:$A2)+1,2)={paridade}", formulas_cf)

        abas_sem_grade = {"Participantes", "Participação por UORG"}
        abas_com_grade = {"Indicadores", "Custos", "Informações da Palestra"}
        for nome_aba in wb_f.sheetnames:
            ws_aba = wb_f[nome_aba]
            max_r, max_c = ws_aba.max_row, ws_aba.max_column
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    b = ws_aba.cell(row=r, column=c).border
                    if r == 1:
                        self.assertEqual(b.top.style, "thin", f"{nome_aba} ({r},{c}) top")
                        self.assertEqual(b.top.color.rgb[-6:], "D9D9D9")
                    if r == max_r:
                        self.assertEqual(b.bottom.style, "thin", f"{nome_aba} ({r},{c}) bottom")
                        self.assertEqual(b.bottom.color.rgb[-6:], "D9D9D9")
                    if c == 1:
                        self.assertEqual(b.left.style, "thin", f"{nome_aba} ({r},{c}) left")
                        self.assertEqual(b.left.color.rgb[-6:], "D9D9D9")
                    if c == max_c:
                        self.assertEqual(b.right.style, "thin", f"{nome_aba} ({r},{c}) right")
                        self.assertEqual(b.right.color.rgb[-6:], "D9D9D9")

                    if nome_aba in abas_sem_grade:
                        if r > 1:
                            self.assertIsNone(b.top.style if b.top else None)
                        if r < max_r:
                            self.assertIsNone(b.bottom.style if b.bottom else None)
                        if c > 1:
                            self.assertIsNone(b.left.style if b.left else None)
                        if c < max_c:
                            self.assertIsNone(b.right.style if b.right else None)
                    elif nome_aba in abas_com_grade and r >= 2:
                        for lado_nome in ("top", "bottom", "left", "right"):
                            lado = getattr(b, lado_nome)
                            self.assertEqual(lado.style, "thin")
                            self.assertEqual(lado.color.rgb[-6:], "D9D9D9")

        ws_info_f = wb_f["Informações da Palestra"]
        itens_info = {ws_info_f.cell(r, 1).value for r in range(2, ws_info_f.max_row + 1)}
        self.assertNotIn("E-mails Ignorados", itens_info)
        self.assertNotIn("Lista de Convidados", itens_info)
        self.assertNotIn("Lista de Servidores", itens_info)
        wb_f.close()

        # Verifica leitura com data_only=True (cache XML) e carregador
        dados = carregar_relatorio_palestra(res["caminho_saida"])
        self.assertTrue(dados["tem_convidados"])
        ind = dados["indicadores"]
        self.assertEqual(ind["Convidados / inscritos"], 4)
        self.assertEqual(ind["Participantes totais"], 2)
        self.assertEqual(ind["Participantes não convidados"], 0)
        self.assertEqual(ind["Entradas abaixo do tempo mínimo"], 1)
        self.assertAlmostEqual(ind["Taxa de comparecimento"], 0.5, places=4)
        self.assertAlmostEqual(ind["Participações com Câmera"], 0.5, places=4)
        self.assertAlmostEqual(ind["Participações com Microfone"], 1.0, places=4)
        self.assertEqual(ind["Total de mãos levantadas"], 1)
        self.assertEqual(ind["Total de reações"], 7)

        por_nome = {p["nome"]: p for p in dados["participantes"]}
        self.assertNotIn("PALESTRANTE OFICIAL", por_nome)
        self.assertEqual(por_nome["ALICE SILVA"]["status"], "Presente")
        self.assertEqual(por_nome["ALICE SILVA"]["convidado"], "Sim")
        self.assertEqual(por_nome["ALICE SILVA"]["uorg"], "SGP")
        self.assertEqual(por_nome["CONVIDADO EXTERNO"]["status"], "Presente")
        self.assertEqual(por_nome["CONVIDADO EXTERNO"]["convidado"], "Sim")
        self.assertEqual(por_nome["CONVIDADO EXTERNO"]["uorg"], UORG_EXTERNO)
        self.assertEqual(por_nome["VISITANTE RAPIDO"]["status"], "Tempo insuficiente")
        self.assertEqual(por_nome["AUSENTE CONVIDADO"]["status"], "Ausente")

        uorgs = {u["uorg"]: u["validos"] for u in dados["por_uorg"]}
        self.assertEqual(uorgs["SGP"], 1)
        self.assertEqual(uorgs[UORG_EXTERNO], 1)
        self.assertNotIn("DITEC", uorgs)  # Visitante Rápido ficou com Tempo insuficiente

    def test_relatorio_palestra_inclui_nao_convidados_via_link(self):
        raiz = self.temp_dir / "raiz_link"
        staging = self.temp_dir / "staging_link"
        staging.mkdir()

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "SERVIDOR LINK", "CURIOSO LINK"],
            "UORG": ["SGP", "DITEC", "CGTI"],
            "EMAIL": ["alice@anm.gov.br", "servidor.link@anm.gov.br", "curioso@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "AUSENTE CONVIDADO <ausente@anm.gov.br>\n"
            "PALESTRANTE OFICIAL <palestrante@anm.gov.br>\n",
            encoding="utf-8",
        )

        arq_csv = staging / "palestra_link.csv"
        arq_csv.write_text(
            "1. Resumo\n"
            "Hora de início\t9/15/26, 2:00:00 PM\n"
            "Hora de término\t9/15/26, 4:00:00 PM\n"
            "Duração da reunião\t2h 0m 0s\n"
            "Tempo médio de participação\t1h 30m 0s\n"
            "2. Participantes\n"
            "Nome\tPrimeira entrada\tÚltima saída\tDuração da Reunião\tEmail\t"
            "Compromisso: Câmera Ligada\tCompromisso: Desativar Mudo\t"
            "Compromisso: Levantar as mãos\tEnvolvimento: Reação - Curtir\n"
            "Alice Silva\t9/15/26, 2:00:00 PM\t9/15/26, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\t1\t1\t1\t2\n"
            "Servidor Link\t9/15/26, 2:05:00 PM\t9/15/26, 3:45:00 PM\t1h 40m 0s\tservidor.link@anm.gov.br\t1\t0\t2\t3\n"
            "Externo Link\t9/15/26, 2:10:00 PM\t9/15/26, 3:30:00 PM\t1h 20m 0s\texterno.link@parceiro.org\t0\t1\t0\t1\n"
            "Curioso Link\t9/15/26, 2:12:00 PM\t9/15/26, 2:22:00 PM\t10m 0s\tcurioso@anm.gov.br\t0\t0\t0\t1\n"
            "Palestrante Oficial\t9/15/26, 1:55:00 PM\t9/15/26, 4:05:00 PM\t2h 10m 0s\tpalestrante@anm.gov.br\t1\t5\t0\t0\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de saída\tDuração\tEmail\n"
            "Alice Silva\t9/15/26, 2:00:00 PM\t9/15/26, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\n"
            "Servidor Link\t9/15/26, 2:05:00 PM\t9/15/26, 3:45:00 PM\t1h 40m 0s\tservidor.link@anm.gov.br\n"
            "Externo Link\t9/15/26, 2:10:00 PM\t9/15/26, 3:30:00 PM\t1h 20m 0s\texterno.link@parceiro.org\n"
            "Curioso Link\t9/15/26, 2:12:00 PM\t9/15/26, 2:22:00 PM\t10m 0s\tcurioso@anm.gov.br\n"
            "Palestrante Oficial\t9/15/26, 1:55:00 PM\t9/15/26, 4:05:00 PM\t2h 10m 0s\tpalestrante@anm.gov.br\n",
            encoding="utf-16",
        )

        pasta_p, cfg_p = criar_palestra("Palestra Link Compartilhado", raiz=raiz)
        importar_convidados(pasta_p, arq_conv)
        cfg_p = importar_listas_presenca(pasta_p, [arq_csv])
        cfg_p.custo_total_em_reais = 1200.0
        cfg_p.tempo_minimo_presenca_minutos = 30
        cfg_p.ignorar_emails = ["palestrante@anm.gov.br"]
        salvar_curso_json(pasta_p / "curso.json", cfg_p)

        cfg_val = validar_curso_config(cfg_p)
        saida_xlsx = pasta_p / "saida" / "relatorio_presencas" / "Relatório de Palestra - Palestra Link Compartilhado.xlsx"
        res = gerar_relatorio_palestra(
            arquivo_presenca=pasta_p / "entrada" / "presencas" / "palestra_link.csv",
            caminho_saida_excel=saida_xlsx,
            duracao_prevista_horas=cfg_val["CARGA_HORARIA"],
            tempo_comparecimento_minutos=cfg_val["TEMPO_MINIMO_PRESENCA_MINUTOS"],
            caminho_servidores=arq_serv,
            caminho_convocados=pasta_p / "entrada" / "convidados" / "convidados.csv",
            config=cfg_val,
        )

        dados = carregar_relatorio_palestra(res["caminho_saida"])
        self.assertTrue(dados["tem_convidados"])
        self.assertEqual(len(dados["participantes"]), 5)

        por_nome = {p["nome"]: p for p in dados["participantes"]}
        self.assertNotIn("PALESTRANTE OFICIAL", por_nome)
        self.assertEqual(por_nome["ALICE SILVA"]["convidado"], "Sim")
        self.assertEqual(por_nome["ALICE SILVA"]["status"], "Presente")
        self.assertEqual(por_nome["AUSENTE CONVIDADO"]["convidado"], "Sim")
        self.assertEqual(por_nome["AUSENTE CONVIDADO"]["status"], "Ausente")
        self.assertEqual(por_nome["SERVIDOR LINK"]["convidado"], "Não")
        self.assertEqual(por_nome["SERVIDOR LINK"]["status"], "Presente")
        self.assertEqual(por_nome["SERVIDOR LINK"]["uorg"], "DITEC")
        self.assertEqual(por_nome["EXTERNO LINK"]["convidado"], "Não")
        self.assertEqual(por_nome["EXTERNO LINK"]["status"], "Presente")
        self.assertEqual(por_nome["EXTERNO LINK"]["uorg"], UORG_EXTERNO)
        self.assertEqual(por_nome["CURIOSO LINK"]["convidado"], "Não")
        self.assertEqual(por_nome["CURIOSO LINK"]["status"], "Tempo insuficiente")

        ind = dados["indicadores"]
        self.assertEqual(ind["Convidados / inscritos"], 2)
        self.assertEqual(ind["Participantes totais"], 3)
        self.assertEqual(ind["Participantes não convidados"], 2)
        self.assertEqual(ind["Entradas abaixo do tempo mínimo"], 1)
        # Taxa de comparecimento considera o total de pessoas da união (3 presentes / 5 pessoas = 60%)
        self.assertAlmostEqual(ind["Taxa de comparecimento"], 0.6, places=4)
        self.assertEqual(ind["Total de mãos levantadas"], 3)
        self.assertEqual(ind["Total de reações"], 7)

        uorgs = {u["uorg"]: u for u in dados["por_uorg"]}
        self.assertEqual(set(uorgs.keys()), {"SGP", "DITEC", UORG_EXTERNO})
        self.assertEqual(sum(u["validos"] for u in dados["por_uorg"]), 3)
        self.assertAlmostEqual(sum(u["pct_total"] for u in dados["por_uorg"]), 1.0, places=4)

        wb_c = openpyxl.load_workbook(res["caminho_saida"], data_only=True)
        ws_cust = wb_c["Custos"]
        custos_vals = {ws_cust.cell(r, 1).value: ws_cust.cell(r, 2).value for r in range(2, ws_cust.max_row + 1)}
        wb_c.close()
        self.assertEqual(custos_vals["Convidados / inscritos"], 2)
        self.assertEqual(custos_vals["Participantes totais"], 3)
        self.assertAlmostEqual(float(custos_vals["Custo por convidado"]), 600.0, places=2)
        self.assertAlmostEqual(float(custos_vals["Custo por participante"]), 400.0, places=2)

    def test_relatorio_palestra_aberta_sem_convidados_sem_servidores_e_sem_custos(self):
        staging = self.temp_dir / "staging_aberta"
        staging.mkdir()
        csv_p = self._criar_csv_teams_palestra(staging / "aberta.csv")
        saida = self.temp_dir / "saida_aberta.xlsx"

        cfg_val = validar_curso_config(
            CursoConfig(
                id_curso="p_2026_002",
                nome_do_curso="Palestra Aberta",
                tipo_evento=TIPO_EVENTO_PALESTRA,
                carga_horaria=2.0,
                custo_total_em_reais=0.0,
                data_inicio="15/09/2026",
                tempo_minimo_presenca_minutos=30,
                ignorar_emails=["palestrante@anm.gov.br"],
            )
        )
        res = gerar_relatorio_palestra(
            arquivo_presenca=csv_p,
            caminho_saida_excel=saida,
            duracao_prevista_horas=2.0,
            tempo_comparecimento_minutos=30,
            caminho_servidores=None,
            caminho_convocados=None,
            config=cfg_val,
        )

        wb = openpyxl.load_workbook(res["caminho_saida"], data_only=True)
        self.assertEqual(wb.sheetnames, ["Participantes", "Indicadores", "Informações da Palestra"])
        self.assertNotIn("Custos", wb.sheetnames)
        self.assertNotIn("Participação por UORG", wb.sheetnames)
        wb.close()

        dados = carregar_relatorio_palestra(res["caminho_saida"])
        self.assertFalse(dados["tem_convidados"])
        self.assertNotIn("Convidados / inscritos", dados["indicadores"])
        self.assertNotIn("Taxa de comparecimento", dados["indicadores"])
        self.assertEqual(dados["indicadores"]["Participantes totais"], 2)
        self.assertEqual(dados["indicadores"]["Entradas abaixo do tempo mínimo"], 1)
        self.assertEqual(len(dados["participantes"]), 3)
        self.assertTrue(all(p["uorg"] == UORG_EXTERNO for p in dados["participantes"]))

    def test_palestra_duracao_realizada_recorte_bilateral_unilateral_e_sem_recorte(self):
        staging = self.temp_dir / "staging_recorte"
        staging.mkdir()

        # Sala ficou aberta por 4h (08:00 - 12:00)
        csv_p = staging / "palestra_4h.csv"
        csv_p.write_text(
            "1. Resumo\n"
            "Hora de início\t9/15/26, 8:00:00 AM\n"
            "Hora de término\t9/15/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t3h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tPrimeira entrada\tÚltima saída\tDuração da Reunião\tEmail\n"
            "Alice Silva\t9/15/26, 8:00:00 AM\t9/15/26, 12:00:00 PM\t4h 0m 0s\talice@anm.gov.br\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de saída\tDuração\tEmail\n"
            "Alice Silva\t9/15/26, 8:00:00 AM\t9/15/26, 12:00:00 PM\t4h 0m 0s\talice@anm.gov.br\n",
            encoding="utf-16",
        )

        # 1. Recorte bilateral 09:00-11:00 -> 02:00:00 e Custo/hora = 1000 / 2 = 500
        cfg_bi = validar_curso_config(
            CursoConfig(
                id_curso="p_2026_bi",
                nome_do_curso="Palestra Bilateral",
                tipo_evento=TIPO_EVENTO_PALESTRA,
                carga_horaria=2.0,
                custo_total_em_reais=1000.0,
                data_inicio="15/09/2026",
                tempo_minimo_presenca_minutos=30,
                encontros=[EncontroConfig(arquivo="palestra_4h.csv", horario_inicio="09:00", horario_fim="11:00")],
            )
        )
        res_bi = gerar_relatorio_palestra(
            arquivo_presenca=csv_p,
            caminho_saida_excel=self.temp_dir / "pal_bi.xlsx",
            duracao_prevista_horas=2.0,
            tempo_comparecimento_minutos=30,
            config=cfg_bi,
        )
        dados_bi = carregar_relatorio_palestra(res_bi["caminho_saida"])
        self.assertEqual(dados_bi["indicadores"]["Duração realizada"], "02:00:00")
        wb_bi = openpyxl.load_workbook(res_bi["caminho_saida"], data_only=True)
        try:
            cust_bi = {wb_bi["Custos"].cell(r, 1).value: wb_bi["Custos"].cell(r, 2).value for r in range(2, wb_bi["Custos"].max_row + 1)}
            self.assertAlmostEqual(float(cust_bi["Custo por hora realizada"]), 500.0, places=2)
        finally:
            wb_bi.close()

        # 2. Recorte unilateral só início 09:00 -> 09:00-12:00 = 03:00:00
        cfg_ini = validar_curso_config(
            CursoConfig(
                id_curso="p_2026_ini",
                nome_do_curso="Palestra Só Início",
                tipo_evento=TIPO_EVENTO_PALESTRA,
                carga_horaria=4.0,
                custo_total_em_reais=900.0,
                data_inicio="15/09/2026",
                tempo_minimo_presenca_minutos=30,
                encontros=[EncontroConfig(arquivo="palestra_4h.csv", horario_inicio="09:00", horario_fim="")],
            )
        )
        res_ini = gerar_relatorio_palestra(
            arquivo_presenca=csv_p,
            caminho_saida_excel=self.temp_dir / "pal_ini.xlsx",
            duracao_prevista_horas=4.0,
            tempo_comparecimento_minutos=30,
            config=cfg_ini,
        )
        dados_ini = carregar_relatorio_palestra(res_ini["caminho_saida"])
        self.assertEqual(dados_ini["indicadores"]["Duração realizada"], "03:00:00")
        wb_ini = openpyxl.load_workbook(res_ini["caminho_saida"], data_only=True)
        try:
            cust_ini = {wb_ini["Custos"].cell(r, 1).value: wb_ini["Custos"].cell(r, 2).value for r in range(2, wb_ini["Custos"].max_row + 1)}
            self.assertAlmostEqual(float(cust_ini["Custo por hora realizada"]), 300.0, places=2)
        finally:
            wb_ini.close()

        # 3. Recorte unilateral só fim 11:00 (via HORARIO_FIM global) -> 08:00-11:00 = 03:00:00
        cfg_fim = validar_curso_config(
            CursoConfig(
                id_curso="p_2026_fim",
                nome_do_curso="Palestra Só Fim",
                tipo_evento=TIPO_EVENTO_PALESTRA,
                carga_horaria=4.0,
                data_inicio="15/09/2026",
                tempo_minimo_presenca_minutos=30,
            )
        )
        cfg_fim["HORARIO_FIM"] = "11:00"
        res_fim = gerar_relatorio_palestra(
            arquivo_presenca=csv_p,
            caminho_saida_excel=self.temp_dir / "pal_fim.xlsx",
            duracao_prevista_horas=4.0,
            tempo_comparecimento_minutos=30,
            config=cfg_fim,
        )
        dados_fim = carregar_relatorio_palestra(res_fim["caminho_saida"])
        self.assertEqual(dados_fim["indicadores"]["Duração realizada"], "03:00:00")

        # 4. Sem recorte configurado -> limitado ao tempo previsto (2h)
        cfg_sem = validar_curso_config(
            CursoConfig(
                id_curso="p_2026_sem",
                nome_do_curso="Palestra Sem Recorte",
                tipo_evento=TIPO_EVENTO_PALESTRA,
                carga_horaria=2.0,
                custo_total_em_reais=1000.0,
                data_inicio="15/09/2026",
                tempo_minimo_presenca_minutos=30,
            )
        )
        res_sem = gerar_relatorio_palestra(
            arquivo_presenca=csv_p,
            caminho_saida_excel=self.temp_dir / "pal_sem.xlsx",
            duracao_prevista_horas=2.0,
            tempo_comparecimento_minutos=30,
            config=cfg_sem,
        )
        dados_sem = carregar_relatorio_palestra(res_sem["caminho_saida"])
        self.assertEqual(dados_sem["indicadores"]["Duração realizada"], "02:00:00")
        wb_sem = openpyxl.load_workbook(res_sem["caminho_saida"], data_only=False)
        try:
            self.assertEqual(wb_sem["Participantes"]["E2"].number_format, "[h]:mm:ss")
            self.assertEqual(wb_sem["Indicadores"]["B5"].number_format, "[h]:mm:ss")
        finally:
            wb_sem.close()

    @unittest.skipUnless(os.getenv("TESTAR_EXCEL_COM") == "1", "Requer Excel Desktop e TESTAR_EXCEL_COM=1")
    def test_palestra_ordenacao_e_filtros_excel_real(self):
        import pythoncom
        import win32com.client as win32

        raiz = self.temp_dir / "raiz_com"
        staging = self.temp_dir / "staging_com"
        staging.mkdir()

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "VISITANTE RAPIDO"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "rapido@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "CONVIDADO EXTERNO <externo@empresa.com>\n"
            "VISITANTE RAPIDO <rapido@anm.gov.br>\n"
            "AUSENTE CONVIDADO <ausente@anm.gov.br>\n",
            encoding="utf-8",
        )

        pasta_p, cfg_p = criar_palestra("Palestra COM", raiz=raiz)
        importar_convidados(pasta_p, arq_conv)
        csv_p = self._criar_csv_teams_palestra(staging / "palestra.csv")
        cfg_p = importar_listas_presenca(pasta_p, [csv_p])
        cfg_p.custo_total_em_reais = 1000.0
        cfg_p.tempo_minimo_presenca_minutos = 30
        cfg_p.ignorar_emails = ["palestrante@anm.gov.br"]
        salvar_curso_json(pasta_p / "curso.json", cfg_p)

        cfg_val = validar_curso_config(cfg_p)
        saida_xlsx = pasta_p / "saida" / "relatorio_presencas" / "Relatório de Palestra - Palestra COM.xlsx"
        res = gerar_relatorio_palestra(
            arquivo_presenca=pasta_p / "entrada" / "presencas" / "palestra.csv",
            caminho_saida_excel=saida_xlsx,
            duracao_prevista_horas=cfg_val["CARGA_HORARIA"],
            tempo_comparecimento_minutos=cfg_val["TEMPO_MINIMO_PRESENCA_MINUTOS"],
            caminho_servidores=arq_serv,
            caminho_convocados=pasta_p / "entrada" / "convidados" / "convidados.csv",
            config=cfg_val,
        )

        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        self.addCleanup(pythoncom.CoUninitialize)
        excel = win32.DispatchEx("Excel.Application")
        livro = None
        try:
            excel.DisplayAlerts = False
            livro = excel.Workbooks.Open(str(res["caminho_saida"]))
            ws_part = livro.Worksheets("Participantes")
            ws_uorg = livro.Worksheets("Participação por UORG")
            ws_ind = livro.Worksheets("Indicadores")

            def conferir_cores(aba, linhas):
                for i, linha in enumerate(linhas):
                    cor = aba.Range(f"A{linha}").DisplayFormat.Interior.Color
                    self.assertEqual(cor, (0xF2F2F2, 0xFFFFFF)[i % 2], (aba.Name, linha))

            for col in "ABCDEFGHIJKL":
                chave = ws_part.Range(f"{col}2:{col}5")
                for ordem in (2, 1):
                    ordenacao = ws_part.AutoFilter.Sort
                    ordenacao.SortFields.Clear()
                    ordenacao.SortFields.Add(chave, 0, ordem)
                    ordenacao.Header = 1
                    ordenacao.Apply()
                    excel.CalculateFull()
                    valores = [r[0] for r in chave.Value2]
                    self.assertEqual(valores, sorted(valores, reverse=ordem == 2))
                    conferir_cores(ws_part, [2, 3, 4, 5])
                    self.assertEqual(int(ws_ind.Range("B3").Value2), 2)

            for col in "ABCD":
                chave = ws_uorg.Range(f"{col}2:{col}3")
                for ordem in (1, 2):
                    ordenacao = ws_uorg.AutoFilter.Sort
                    ordenacao.SortFields.Clear()
                    ordenacao.SortFields.Add(chave, 0, ordem)
                    ordenacao.Header = 1
                    ordenacao.Apply()
                    excel.CalculateFull()
                    valores = [r[0] for r in chave.Value2]
                    self.assertEqual(valores, sorted(valores, reverse=ordem == 2))
                    conferir_cores(ws_uorg, [2, 3])
                    self.assertEqual(sum(int(r[0]) for r in ws_uorg.Range("C2:C3").Value2), 2)

            ws_part.AutoFilter.Range.AutoFilter(7, "Presente")
            self.assertEqual(excel.WorksheetFunction.Subtotal(103, ws_part.Range("A2:A5")), 2)
            visiveis = [r for r in range(2, 6) if not ws_part.Rows(r).Hidden]
            conferir_cores(ws_part, visiveis)
            ws_part.ShowAllData()
        finally:
            if livro is not None:
                livro.Close(SaveChanges=False)
            excel.Quit()


if __name__ == "__main__":
    unittest.main()
