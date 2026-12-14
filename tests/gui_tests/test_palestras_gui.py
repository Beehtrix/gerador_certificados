"""Testes de interface gráfica para criação, configuração e relatório de desempenho de Palestras."""

from pathlib import Path
import sys
import unittest
from unittest.mock import patch

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import pandas as pd
from PySide6.QtWidgets import QApplication, QMessageBox

from gui.main_window import MainWindow
from tests.gui_tests._gui_fixtures import GuiTestCase


class TestPalestrasGui(GuiTestCase):

    def _criar_csv_palestra(self, caminho: Path, data_us: str = "9/15/26", duracao: str = "2h 0m 0s") -> Path:
        caminho.write_text(
            "1. Resumo\n"
            f"Hora de início\t{data_us}, 2:00:00 PM\n"
            f"Hora de término\t{data_us}, 4:00:00 PM\n"
            f"Duração da reunião\t{duracao}\n"
            "Tempo médio de participação\t1h 30m 0s\n"
            "2. Participantes\n"
            "Nome\tPrimeira entrada\tÚltima saída\tDuração da Reunião\tEmail\t"
            "Compromisso: Câmera Ligada\tCompromisso: Desativar Mudo\t"
            "Compromisso: Levantar as mãos\tEnvolvimento: Reação - Curtir\n"
            f"Alice Silva\t{data_us}, 2:00:00 PM\t{data_us}, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\t1\t2\t1\t3\n"
            f"Bruno Externo\t{data_us}, 2:05:00 PM\t{data_us}, 2:15:00 PM\t10m 0s\tbruno@externo.org\t0\t0\t0\t1\n"
            f"Daniela Link\t{data_us}, 2:08:00 PM\t{data_us}, 3:23:00 PM\t1h 15m 0s\tdaniela@externo.org\t1\t0\t0\t2\n"
            "3. Atividades em Reunião\n"
            "Nome\tHorário de entrada\tHorário de saída\tDuração\tEmail\n"
            f"Alice Silva\t{data_us}, 2:00:00 PM\t{data_us}, 3:50:00 PM\t1h 50m 0s\talice@anm.gov.br\n"
            f"Bruno Externo\t{data_us}, 2:05:00 PM\t{data_us}, 2:15:00 PM\t10m 0s\tbruno@externo.org\n"
            f"Daniela Link\t{data_us}, 2:08:00 PM\t{data_us}, 3:23:00 PM\t1h 15m 0s\tdaniela@externo.org\n",
            encoding="utf-16",
        )
        return caminho

    def test_fluxo_completo_palestra_3_abas_sidebar_e_alternancia_curso(self):
        from core.cursos_repo import obter_palestra
        from gui.tabs.painel_desempenho_palestra import DialogDesempenhoPalestraExpandido

        raiz = self.temp_dir / "raiz_gui_pal"
        staging = self.temp_dir / "staging_gui_pal"
        staging.mkdir()

        janela = MainWindow(raiz_dados=raiz)
        janela.show()
        QApplication.processEvents()

        # 1. Alterna para Palestras na sidebar: oculta drop_modelo e marca servidores como opcional
        janela.sidebar.definir_modo("palestra", emitir=True)
        QApplication.processEvents()
        self.assertTrue(janela.drop_modelo.isHidden())
        self.assertEqual(janela.drop_servidores.property("state"), "optional")
        self.assertIn("Opcional", janela.drop_servidores.lbl_status.text())
        self.assertEqual(janela.btn_vazia_acao.text(), "+ Criar Primeira Palestra")

        # 2. Cria palestra e valida fluxo enxuto em 3 abas
        id_pal = janela.acao_nova_palestra("Palestra Segurança de Barragens")
        self.assertIsNotNone(id_pal)
        QApplication.processEvents()
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_curso)
        self.assertEqual(janela.tabs.count(), 3)
        self.assertEqual(janela.tabs.tabText(0), "1. Arquivos")
        self.assertEqual(janela.tabs.tabText(1), "2. Configurações")
        self.assertEqual(janela.tabs.tabText(2), "3. Relatório de Desempenho")
        self.assertTrue(janela.tab_relatorio.btn_avancar.isHidden())
        self.assertTrue(janela.tab_arquivos.widget_lote.isHidden())
        self.assertEqual(janela.tab_arquivos.drop_convidados.property("state"), "optional")

        # 3. Importa 1ª lista de presença e depois 2ª lista (deve substituir, não acumular)
        csv_1 = self._criar_csv_palestra(staging / "palestra_1.csv", data_us="9/10/26", duracao="1h 0m 0s")
        csv_2 = self._criar_csv_palestra(staging / "palestra_2.csv", data_us="9/15/26", duracao="2h 0m 0s")
        janela.tab_arquivos._ao_importar_presencas([str(csv_1)])
        self.assertEqual(janela.tab_arquivos.tabela_encontros.rowCount(), 1)
        self.assertEqual(janela.tab_arquivos.tabela_encontros.item(0, 0).text(), "Palestra")

        janela.tab_arquivos._ao_importar_presencas([str(csv_2)])
        self.assertEqual(janela.tab_arquivos.tabela_encontros.rowCount(), 1)
        self.assertEqual(janela.tab_arquivos.tabela_encontros.item(0, 1).text(), "palestra_2.csv")

        # 4. Aba 2 simplificada: campos de certificação ocultos, palestrante e observações visíveis
        janela.tabs.setCurrentIndex(1)
        QApplication.processEvents()
        self.assertTrue(janela.tab_config.txt_local_emissao.isHidden())
        self.assertTrue(janela.tab_config.txt_data_fim.isHidden())
        self.assertTrue(janela.tab_config.txt_data_emissao.isHidden())
        self.assertTrue(janela.tab_config.spin_pct_carga.isHidden())
        self.assertTrue(janela.tab_config.spin_pct_encontros.isHidden())
        self.assertFalse(janela.tab_config.txt_palestrante.isHidden())
        self.assertFalse(janela.tab_config.txt_observacoes.isHidden())

        self.assertEqual(janela.tab_config.spin_carga_horaria.value(), 2.0)
        self.assertEqual(janela.tab_config.txt_data_inicio.text(), "15/09/2026")
        janela.tab_config.txt_palestrante.setText("Dra. Marina Costa")
        janela.tab_config.txt_observacoes.setText("Diretrizes SGP 2026")
        self.assertTrue(janela.tab_config.salvar_configuracoes())
        _, cfg_salvo = obter_palestra(id_pal, raiz=raiz)
        self.assertEqual(cfg_salvo.palestrante, "Dra. Marina Costa")
        self.assertEqual(cfg_salvo.observacoes, "Diretrizes SGP 2026")

        # 5. Aba 3: gera relatório SEM servidores.xlsx e SEM convidados.csv e SEM modelo.pptx
        janela.tabs.setCurrentIndex(2)
        QApplication.processEvents()
        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")), \
             patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

        painel = janela.tab_relatorio.painel_palestra
        self.assertEqual(painel.card_validos.lbl_valor.text(), "2")
        self.assertEqual(painel.card_insuf.lbl_valor.text(), "1")
        self.assertEqual(painel.card_comp.lbl_valor.text(), "Aberta")
        self.assertIn("Dur. 02:00:00", painel.card_retencao.lbl_sub.text())
        self.assertEqual(painel.tabela_participantes.rowCount(), 3)
        self.assertEqual(painel.tabela_participantes.columnCount(), 10)
        self.assertTrue(painel.cmb_filtro_origem.isHidden())
        self.assertIn("Câmera: 100.0%", painel.lbl_eng_camera.text())

        # Filtro por status
        idx_insuf = painel.cmb_filtro_status.findData("Tempo insuficiente")
        painel.cmb_filtro_status.setCurrentIndex(idx_insuf)
        QApplication.processEvents()
        self.assertEqual(painel.tabela_participantes.rowCount(), 1)
        self.assertEqual(painel.tabela_participantes.item(0, 0).text(), "BRUNO EXTERNO")
        painel.cmb_filtro_status.setCurrentIndex(0)

        # Expansão mantém estado e fecha limpa
        painel.txt_busca.setText("ALICE")
        with patch.object(DialogDesempenhoPalestraExpandido, "exec", return_value=1):
            painel.btn_expandir.click()
        painel.txt_busca.setText("")

        # 6. Importar lista de convidados + servidores depois marca relatório como desatualizado
        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ALICE SILVA"], "UORG": ["SGP"]}).to_excel(arq_serv, index=False)
        janela._ao_definir_servidores_global([str(arq_serv)])

        arq_conv = staging / "convidados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "CARLA AUSENTE <carla@anm.gov.br>\n",
            encoding="utf-8",
        )
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        self.assertFalse(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertEqual(janela.lbl_curso_status_badge.text(), "Relatório desatualizado")

        # Regerar relatório mantém convidados (Alice, Carla) E quem entrou via link (Bruno, Daniela)
        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")), \
             patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)
        self.assertTrue(janela.tab_relatorio.banner_desatualizado.isHidden())
        self.assertEqual(painel.card_validos.lbl_titulo.text(), "Participantes totais")
        self.assertEqual(painel.card_validos.lbl_valor.text(), "2")
        self.assertIn("1 conv.", painel.card_validos.lbl_sub.text())
        self.assertIn("1 não conv.", painel.card_validos.lbl_sub.text())
        self.assertEqual(painel.card_comp.lbl_valor.text(), "50.0%")
        self.assertEqual(painel.card_comp.lbl_sub.text(), "2 de 4 pessoas • 1 ausente(s)")
        self.assertEqual(painel.tabela_participantes.rowCount(), 4)
        self.assertEqual(painel.tabela_participantes.columnCount(), 11)
        self.assertEqual(painel.tabela_participantes.horizontalHeaderItem(6).text(), "Convidado")
        self.assertFalse(painel.cmb_filtro_origem.isHidden())
        self.assertIn("Convidados: 2", janela.tab_relatorio.lbl_resumo.text())
        self.assertIn("Participantes totais: 2", janela.tab_relatorio.lbl_resumo.text())
        self.assertIn("Participantes não convidados: 1", janela.tab_relatorio.lbl_resumo.text())

        # Filtro de origem exibe somente quem acessou via link
        idx_nao_conv = painel.cmb_filtro_origem.findData("Não")
        painel.cmb_filtro_origem.setCurrentIndex(idx_nao_conv)
        QApplication.processEvents()
        self.assertEqual(painel.tabela_participantes.rowCount(), 2)
        nomes_link = {painel.tabela_participantes.item(r, 0).text() for r in range(2)}
        self.assertEqual(nomes_link, {"BRUNO EXTERNO", "DANIELA LINK"})
        painel.cmb_filtro_origem.setCurrentIndex(0)

        # 7. Criar um Curso restaura 5 abas e drop_modelo na sidebar
        id_curso = janela.acao_novo_curso("Curso Completo")
        self.assertIsNotNone(id_curso)
        QApplication.processEvents()
        self.assertEqual(janela.tabs.count(), 5)
        self.assertFalse(janela.drop_modelo.isHidden())
        self.assertFalse(janela.tab_relatorio.btn_avancar.isHidden())

        # Voltar para Palestra via sidebar restaura 3 abas
        janela.sidebar.definir_modo("palestra", emitir=True)
        QApplication.processEvents()
        self.assertEqual(janela.tabs.count(), 3)
        self.assertTrue(janela.drop_modelo.isHidden())

        # Excluir palestra
        self.assertTrue(janela.acao_excluir_palestra(confirmar=False))
        self.assertEqual(janela.lista_palestras.count(), 0)
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_vazia)

        janela.close()


if __name__ == "__main__":
    unittest.main()
