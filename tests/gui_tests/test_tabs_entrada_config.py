"""Testes de interface para as Abas 1 e 2 (Arquivos/Horários e Configurações)."""

from pathlib import Path
import sys

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests.gui_tests._gui_fixtures import GuiTestCase

import unittest

from PySide6.QtCore import QPointF, Qt
from PySide6.QtWidgets import QApplication

from gui.main_window import MainWindow


class TestTabsEntradaConfig(GuiTestCase):

    def test_importacao_avisa_repetidas_e_conta_apenas_listas_novas(self):
        janela = MainWindow(raiz_dados=self.temp_dir / "dados")
        self.addCleanup(janela.close)
        janela.acao_novo_curso("Curso")
        aba = janela.tab_arquivos
        logs = []
        aba.log_solicitado.connect(lambda nivel, texto: logs.append((nivel, texto)))
        origem = self.temp_dir / "presenca.csv"
        origem.write_text("1. Resumo\nTempo médio de participação\t1h\n", encoding="utf-16")
        aba._ao_importar_presencas([str(origem), str(origem)])
        self.assertEqual(aba.tabela_encontros.rowCount(), 1)
        self.assertIn("1 repetida", aba.drop_presencas.lbl_status.text())
        self.assertTrue(any(n == "sucesso" and t.startswith("1 lista") for n, t in logs))
        logs.clear()
        aba._ao_importar_presencas([str(origem)])
        self.assertTrue(any(n == "aviso" and origem.name in t for n, t in logs))
        self.assertFalse(any(n == "sucesso" for n, _ in logs))

    def test_tab_arquivos_e_tab_config_autopreenchimento_e_edicao(self):
        from core.cursos_repo import obter_curso

        raiz = self.temp_dir / "raiz_etapa6"
        staging = self.temp_dir / "staging_etapa6"
        staging.mkdir()

        janela = MainWindow(raiz_dados=raiz)
        id_curso = janela.acao_novo_curso("Capacitação Licitações ANM")
        self.assertIsNotNone(id_curso)

        # 1. Importa lista de convidados e 2 listas de presença na Aba 1
        arq_conv = staging / "convocados_licitacoes.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE <alice@anm.gov.br>\n", encoding="utf-8")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        self.assertEqual(janela.tab_arquivos.drop_convidados.property("state"), "loaded")

        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t3h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 2:00:00 PM\n"
            "Hora de término\t8/11/26, 6:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 30m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        janela.tab_arquivos._ao_importar_presencas([str(arq_d2), str(arq_d1)])

        # 2. Tabela de encontros ordenada cronologicamente com horários extraídos do 1. Resumo
        tbl = janela.tab_arquivos.tabela_encontros
        self.assertEqual(tbl.rowCount(), 2)
        self.assertEqual(tbl.item(0, 1).text(), "dia_1.csv")
        self.assertEqual(tbl.item(0, 4).text(), "08:00")
        self.assertEqual(tbl.item(0, 5).text(), "12:00")
        self.assertEqual(tbl.item(1, 1).text(), "dia_2.csv")
        self.assertEqual(tbl.item(1, 4).text(), "14:00")
        self.assertEqual(tbl.item(1, 5).text(), "18:00")

        # 3. Aba 2 recebeu automaticamente soma de tempos médios (8h) e datas (10/08 a 11/08)
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 8.0)
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "10/08/2026")
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "11/08/2026")
        self.assertEqual(janela.tab_config.txt_data_emissao.text(), "11/08/2026")

        # 4. Edição individual de horário na célula da tabela persiste no curso.json
        tbl.item(0, 4).setText("08:30")
        _, cfg_pos_h = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_pos_h.encontros[0].horario_inicio, "08:30")

        # 5. Aplicar horário para todos
        janela.tab_arquivos.txt_todos_ini.setText("09:00")
        janela.tab_arquivos.txt_todos_fim.setText("12:00")
        janela.tab_arquivos._ao_aplicar_todos()
        self.assertEqual(tbl.item(1, 4).text(), "09:00")
        self.assertEqual(tbl.item(1, 5).text(), "12:00")

        # 6. Salvar custo/e-mails ignorados na Aba 2 NÃO trava campos auto-preenchidos
        janela.tab_config.spin_custo_total.setValue(4500.0)
        janela.tab_config.txt_ignorar_emails.setPlainText("apoio@anm.gov.br")
        self.assertTrue(janela.tab_config.salvar_configuracoes())
        _, cfg_salvo = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_salvo.custo_total_em_reais, 4500.0)
        self.assertEqual(cfg_salvo.ignorar_emails, ["apoio@anm.gov.br"])
        self.assertEqual(cfg_salvo.campos_editados_manualmente, [])

        # 7. Alterar carga horária manualmente marca campo e Recalcular pelos CSVs restaura
        janela.tab_config.spin_carga_horaria.setValue(12.0)
        self.assertTrue(janela.tab_config.salvar_configuracoes())
        _, cfg_manual = obter_curso(id_curso, raiz=raiz)
        self.assertIn("carga_horaria", cfg_manual.campos_editados_manualmente)

        janela.tab_config._ao_recalcular()
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 8.0)

        # 8. Remover uma lista atualiza tabela e campos derivados
        janela.tab_arquivos._ao_remover_presenca("dia_1.csv")
        self.assertEqual(tbl.rowCount(), 1)
        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 4.5)
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "11/08/2026")

        janela.close()

    def test_melhorias_horarios_flexiveis_calendario_validacao_e_corpo_expansivel(self):
        from datetime import time as dt_time
        from PySide6.QtCore import QDate
        from core.config import normalizar_data_flexivel, parse_time
        from core.cursos_repo import obter_curso

        # 1. Parsing flexível de horários e datas
        self.assertEqual(parse_time("8"), dt_time(8, 0))
        self.assertEqual(parse_time("14"), dt_time(14, 0))
        self.assertEqual(parse_time("830"), dt_time(8, 30))
        self.assertEqual(parse_time("0830"), dt_time(8, 30))
        self.assertEqual(parse_time("8h30"), dt_time(8, 30))
        self.assertEqual(parse_time("18h"), dt_time(18, 0))
        self.assertEqual(parse_time("14.45"), dt_time(14, 45))
        self.assertEqual(parse_time("8 AM"), dt_time(8, 0))
        self.assertEqual(parse_time("2 PM"), dt_time(14, 0))
        for inv in ("25:00", "08:60", "9999", "abc", ""):
            with self.assertRaises(ValueError):
                parse_time(inv)

        self.assertEqual(normalizar_data_flexivel("21092026"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel("21/9/26"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel("2026-09-21"), "21/09/2026")
        self.assertEqual(normalizar_data_flexivel(""), "")
        with self.assertRaises(ValueError):
            normalizar_data_flexivel("32/13/2026")

        raiz = self.temp_dir / "raiz_ux"
        staging = self.temp_dir / "staging_ux"
        staging.mkdir()
        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t9/21/26, 8:00:00 AM\n"
            "Hora de término\t9/21/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        id_curso = janela.acao_novo_curso("Curso Melhorias UX")
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1)])

        # 2. Aba 1: campos em lote e tabela formatam horários naturais automaticamente
        janela.tab_arquivos.txt_todos_ini.setText("830")
        janela.tab_arquivos._normalizar_campo_lote(janela.tab_arquivos.txt_todos_ini)
        janela.tab_arquivos.txt_todos_fim.setText("12h")
        janela.tab_arquivos._normalizar_campo_lote(janela.tab_arquivos.txt_todos_fim)
        self.assertEqual(janela.tab_arquivos.txt_todos_ini.text(), "08:30")
        self.assertEqual(janela.tab_arquivos.txt_todos_fim.text(), "12:00")

        tbl = janela.tab_arquivos.tabela_encontros
        tbl.item(0, 4).setText("9")
        tbl.item(0, 5).setText("1730")
        self.assertEqual(tbl.item(0, 4).text(), "09:00")
        self.assertEqual(tbl.item(0, 5).text(), "17:30")
        _, cfg_h = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_h.encontros[0].horario_inicio, "09:00")
        self.assertEqual(cfg_h.encontros[0].horario_fim, "17:30")

        # 3. Aba 2: calendário popup, digitação flexível de data e validação em tempo real
        janela.tabs.setCurrentIndex(1)
        janela.show()
        self.app.processEvents()

        janela.tab_config.txt_data_inicio.abrir_calendario()
        self.assertIsNotNone(janela.tab_config.txt_data_inicio._popup)
        self.assertTrue(janela.tab_config.txt_data_inicio._popup.isVisible())
        janela.tab_config.txt_data_inicio._ao_selecionar_no_calendario(QDate(2026, 9, 20))
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "20/09/2026")

        # Data Fim anterior a Data Início deve marcar erro visual em tempo real
        janela.tab_config.txt_data_fim.setText("15/09/2026")
        self.app.processEvents()
        self.assertEqual(janela.tab_config.txt_data_fim.line_edit.property("invalid"), "true")
        self.assertIn("anterior", janela.tab_config.lbl_validacao_gerais.text().lower())

        # Corrigindo via formato compacto e limpando via botão do calendário
        janela.tab_config.txt_data_fim.setText("25092026")
        janela.tab_config.txt_data_fim._ao_finalizar_edicao()
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "25/09/2026")
        self.assertEqual(janela.tab_config.txt_data_fim.line_edit.property("invalid"), "false")
        self.assertIn("válidos", janela.tab_config.lbl_validacao_gerais.text().lower())

        janela.tab_config.txt_data_fim.abrir_calendario()
        janela.tab_config.txt_data_fim._ao_limpar_data()
        self.assertEqual(janela.tab_config.txt_data_fim.text(), "")

        # 4. Aba 2 agora foca em Dados e Critérios; Corpo do e-mail fica na Aba 5 e cresce dinamicamente
        self.assertEqual(janela.tabs.tabText(1), "2. Dados e Critérios")
        self.assertFalse(hasattr(janela.tab_config, "txt_corpo_email"))
        janela.tabs.setCurrentIndex(4)
        self.app.processEvents()
        h_inicial = janela.tab_emails.txt_corpo_email.height()
        texto_longo = "\n".join([f"Linha complementar {i} sobre o certificado do curso." for i in range(1, 25)])
        janela.tab_emails.txt_corpo_email.setPlainText(texto_longo)
        self.app.processEvents()
        h_expandido = janela.tab_emails.txt_corpo_email.height()
        self.assertGreater(h_expandido, h_inicial + 150)

        janela.close()

    def test_tab_arquivos_tabela_cresce_com_encontros_sem_scroll_interno(self):
        raiz = self.temp_dir / "dados_aba1_auto_altura"
        pasta_csvs = self.temp_dir / "csvs_encontros"
        pasta_csvs.mkdir(parents=True, exist_ok=True)

        caminhos = []
        for idx in range(1, 11):
            arq = pasta_csvs / f"encontro_{idx:02d}.csv"
            arq.write_text(
                "1. Resumo\n"
                f"Hora de início\t9/{idx}/26, 8:00:00 AM\n"
                f"Hora de término\t9/{idx}/26, 12:00:00 PM\n"
                "Duração da reunião\t4h 0m 0s\n"
                "Tempo médio de participação\t3h 40m 0s\n"
                "2. Participantes\nNome\tEmail\tDuração da Reunião\n",
                encoding="utf-16",
            )
            caminhos.append(arq)

        janela = MainWindow(raiz_dados=raiz)
        janela.resize(1160, 740)
        janela.acao_novo_curso("Curso Tabela Expansível")
        janela.show()
        QApplication.processEvents()

        tbl = janela.tab_arquivos.tabela_encontros
        self.assertEqual(tbl.verticalScrollBarPolicy(), Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.assertFalse(tbl.verticalScrollBar().isVisible())

        janela.tab_arquivos._ao_importar_presencas([str(caminhos[0])])
        QApplication.processEvents()
        self.assertEqual(tbl.rowCount(), 1)
        alt_1 = tbl.height()

        janela.tab_arquivos._ao_importar_presencas([str(c) for c in caminhos[1:]])
        QApplication.processEvents()
        self.assertEqual(tbl.rowCount(), 10)
        alt_10 = tbl.height()

        soma_linhas = sum(tbl.rowHeight(r) for r in range(10))
        self.assertGreater(alt_10, alt_1 + 7 * 38)
        self.assertGreaterEqual(tbl.viewport().height(), soma_linhas)
        self.assertEqual(tbl.verticalScrollBar().maximum(), 0)
        self.assertFalse(tbl.verticalScrollBar().isVisible())
        self.assertTrue(janela.tab_arquivos.btn_avancar.isVisibleTo(janela.tab_arquivos))
        janela.close()

    def test_tab_config_separa_criterios_e_emails_ignorados_e_bloqueia_scroll_campos(self):
        from PySide6.QtCore import QPoint
        from PySide6.QtGui import QWheelEvent
        from PySide6.QtTest import QTest
        from gui.tabs.tab_config import TabConfigWidget
        from gui.widgets.time_input import CampoDuracaoTimeEdit

        tab = TabConfigWidget()
        tab.resize(900, 720)
        tab.show()
        QApplication.processEvents()

        # 1. Critérios de Aprovação e E-mails Ignorados ficam em cards distintos na mesma aba
        self.assertIsNot(tab.card_criterios, tab.card_ignorados)
        self.assertIs(tab.spin_pct_carga.parentWidget(), tab.card_criterios)
        for lbl_exp, trecho in (
            (tab.lbl_exp_carga, "carga horária"),
            (tab.lbl_exp_freq, "encontros"),
            (tab.lbl_exp_perm, "reunião"),
        ):
            self.assertIs(lbl_exp.parentWidget(), tab.card_criterios)
            self.assertTrue(lbl_exp.isVisibleTo(tab.card_criterios))
            self.assertIn(trecho, lbl_exp.text().lower())
        self.assertLess(tab.spin_pct_carga.y(), tab.lbl_exp_carga.y())
        self.assertLess(tab.spin_pct_encontros.y(), tab.lbl_exp_freq.y())
        self.assertLess(tab.spin_tempo_min.y(), tab.lbl_exp_perm.y())
        self.assertIs(tab.txt_ignorar_emails.parentWidget(), tab.card_ignorados)
        self.assertLess(tab.card_gerais.y(), tab.card_criterios.y())
        self.assertLess(tab.card_criterios.y(), tab.card_ignorados.y())

        # 2. Roda do mouse NÃO altera nenhum campo numérico nem duração, mas setas/teclas continuam funcionando
        tab.spin_carga_horaria.setValue(20.0)
        tab.spin_custo_total.setValue(1000.0)
        tab.spin_pct_carga.setValue(75)
        tab.spin_pct_encontros.setValue(80)
        tab.spin_tempo_min.setValue(30)

        campos_numericos = [
            (tab.spin_carga_horaria, 20.0, 21.0),
            (tab.spin_custo_total, 1000.0, 1001.0),
            (tab.spin_pct_carga, 75, 76),
            (tab.spin_pct_encontros, 80, 81),
            (tab.spin_tempo_min, 30, 31),
        ]
        for campo, val_ini, val_esperado_seta in campos_numericos:
            campo.setFocus()
            ev_wheel = QWheelEvent(
                QPointF(10, 10),
                QPointF(10, 10),
                QPoint(0, 120),
                QPoint(0, 120),
                Qt.MouseButton.NoButton,
                Qt.KeyboardModifier.NoModifier,
                Qt.ScrollPhase.NoScrollPhase,
                False,
            )
            QApplication.sendEvent(campo, ev_wheel)
            self.assertFalse(ev_wheel.isAccepted())
            self.assertEqual(campo.value(), val_ini)

            QTest.keyClick(campo, Qt.Key.Key_Up)
            self.assertEqual(campo.value(), val_esperado_seta)

        duracao = CampoDuracaoTimeEdit(segundos_iniciais=3600)
        duracao.show()
        duracao.setFocus()
        ev_wheel_dur = QWheelEvent(
            QPointF(10, 10),
            QPointF(10, 10),
            QPoint(0, 120),
            QPoint(0, 120),
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
            Qt.ScrollPhase.NoScrollPhase,
            False,
        )
        QApplication.sendEvent(duracao, ev_wheel_dur)
        self.assertFalse(ev_wheel_dur.isAccepted())
        self.assertEqual(duracao.obter_segundos(), 3600)
        duracao.stepUp()
        self.assertGreater(duracao.obter_segundos(), 3600)

        # 3. Card E-mails Ignorados cresce conforme a quantidade de pessoas, sem scroll na tabela
        ign_w = tab.txt_ignorar_emails
        self.assertEqual(ign_w.tabela.verticalScrollBarPolicy(), Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ign_w.definir_emails(["pessoa1@anm.gov.br"])
        for _ in range(4):
            QApplication.processEvents()
        alt_card_1 = tab.card_ignorados.height()
        alt_tbl_1 = ign_w.tabela.height()

        ign_w.definir_emails([f"pessoa{i}@anm.gov.br" for i in range(1, 9)])
        for _ in range(4):
            QApplication.processEvents()
        alt_card_8 = tab.card_ignorados.height()
        alt_tbl_8 = ign_w.tabela.height()

        soma_linhas_ign = sum(ign_w.tabela.rowHeight(r) for r in range(8))
        self.assertGreater(alt_tbl_8, alt_tbl_1 + 5 * 38)
        self.assertGreater(alt_card_8, alt_card_1 + 5 * 38)
        self.assertGreaterEqual(ign_w.tabela.viewport().height(), soma_linhas_ign)
        self.assertEqual(ign_w.tabela.verticalScrollBar().maximum(), 0)
        self.assertFalse(ign_w.tabela.verticalScrollBar().isVisible())

        duracao.close()
        tab.close()


if __name__ == "__main__":
    unittest.main()
