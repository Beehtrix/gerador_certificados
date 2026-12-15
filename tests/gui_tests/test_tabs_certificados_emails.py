"""Testes de interface para as Abas 4 e 5 (Certificados, E-mails e fluxo E2E)."""

from pathlib import Path
import sys

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests.gui_tests._gui_fixtures import GuiTestCase

import unittest
from unittest.mock import MagicMock, patch

import pandas as pd
from PySide6.QtCore import QPointF, Qt
from PySide6.QtWidgets import QApplication, QMessageBox

from gui.main_window import MainWindow


class TestGeracaoIncompleta(GuiTestCase):
    def setUp(self):
        super().setUp()
        from core.app_paths import obter_pasta_saida_curso

        self.janela = MainWindow(raiz_dados=self.temp_dir / "dados")
        self.addCleanup(self.janela.close)
        self.janela.acao_novo_curso("Curso")
        self.certs = self.janela.tab_certificados
        self.emails = self.janela.tab_emails
        self.saida = obter_pasta_saida_curso(self.janela.curso_atual_pasta)
        self.rel = self.saida / "relatorio_presencas" / "relatorio.xlsx"
        self.rel.parent.mkdir(parents=True, exist_ok=True)
        pd.DataFrame({
            "Nome": ["Ana", "Bia"], "Email": ["ana@example.org", "bia@example.org"],
            "Apto por CH": ["APTO", "APTO"],
        }).to_excel(self.rel, index=False)
        self.pdf = self.saida / "certificados_pdf" / "CERT_ANA.pdf"
        self.pdf.parent.mkdir(parents=True, exist_ok=True)
        self.pdf.write_bytes(b"pdf")
        self.janela._ao_relatorio_atualizado()

    def test_falha_individual_cancelamento_e_excecao_atualizam_abas(self):
        modelo = self.temp_dir / "modelo.pptx"
        modelo.touch()
        for modo in ("individual", "cancelamento", "excecao"):
            def gerar(**kwargs):
                if modo == "excecao":
                    raise RuntimeError("PowerPoint indisponível")
                self.pdf.write_bytes(b"pdf")
                if modo == "cancelamento":
                    kwargs["cancel_event"].set()
                    return pd.DataFrame({"Status": ["OK"]})
                return pd.DataFrame({"Status": ["OK", "ERRO"]})

            with (
                self.subTest(modo=modo),
                patch("gui.tabs.tab_certificados.localizar_modelo_global", return_value=modelo),
                patch("gui.tabs.tab_certificados.obter_configuracao", return_value={}),
                patch.object(self.certs, "_verificar_prereq_certificados", return_value=True),
                patch("gui.tabs.tab_certificados.gerar_todos_certificados", side_effect=gerar),
                patch("gui.tabs.tab_certificados.registrar_geracao_certificados") as registrar,
                patch.object(QMessageBox, "warning") as aviso,
            ):
                self.certs.acao_executar()
                self._aguardar_worker(self.janela)
                registrar.assert_not_called()
                esperado = "0 de 2" if modo == "excecao" else "1 de 2"
                self.assertIn(esperado, self.certs.lbl_saidas.text())
                self.assertIn(esperado, aviso.call_args.args[2])
                self.assertIn("cancelada" if modo == "cancelamento" else "incompleta", aviso.call_args.args[1])
                self.assertFalse(self.certs.btn_abrir_pdf.isEnabled())
                self.assertEqual(self.emails.btn_enviar_todos.isEnabled(), modo != "excecao")
                self.assertNotEqual(self.janela.lbl_curso_status_badge.text(), "Certificados OK")

    def test_envio_parcial_reconfere_arquivos_e_limita_destinatarios(self):
        outro = self.pdf.with_name("CERT_BIA.pdf")
        outro.write_bytes(b"pdf")
        self.emails.atualizar_dados()
        outro.unlink()
        with (
            patch.object(self.emails, "_preparar_config_para_envio", return_value={}),
            patch.object(self.emails, "_executar_worker") as executar,
            patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No) as confirmar,
            patch.object(QMessageBox, "warning") as aviso,
        ):
            self.emails.acao_enviar_todos()
            executar.assert_not_called()
            self.assertIn("1 de 2", confirmar.call_args.args[2])
            self.assertIn("sem PDF: 1", confirmar.call_args.args[2])
            self.assertEqual(confirmar.call_args.args[-1], QMessageBox.StandardButton.No)
            confirmar.return_value = QMessageBox.StandardButton.Yes
            self.emails.acao_enviar_todos()
            worker = executar.call_args.args[0]
            self.assertEqual(worker._kwargs["df_aptos"]["Nome"].tolist(), ["Ana"])
            self.pdf.unlink()
            self.emails.acao_enviar_todos()
            executar.assert_called_once()
            aviso.assert_called_once()
            self.assertFalse(self.emails.btn_enviar_todos.isEnabled())

    def test_falha_relatorio_limpa_previa_e_abas_dependentes(self):
        aba = self.janela.tab_relatorio
        params = {
            "pasta_saida_rel": self.rel.parent, "caminho_saida": self.rel,
            "auditoria": {"arquivos": {"servidores": None, "convidados": None, "presencas": []}},
            "config": dict.fromkeys(["CARGA_HORARIA", "TEMPO_MINIMO_PRESENCA_MINUTOS",
                                     "PERCENTUAL_MINIMO_CARGA", "PERCENTUAL_MINIMO_ENCONTROS"], 1),
        }
        with (
            patch.object(aba, "_preparar_parametros_relatorio", return_value=params),
            patch("gui.tabs.tab_relatorio.gerar_relatorio", side_effect=RuntimeError("falha Excel")),
            patch.object(QMessageBox, "warning") as aviso,
        ):
            aba.acao_gerar_relatorio()
            self._aguardar_worker(self.janela)
            self.assertIn("falha Excel", aviso.call_args.args[2])
        self.assertFalse(aba.btn_abrir_excel.isEnabled())
        self.assertTrue(self.certs._df_aptos.empty)
        self.assertFalse(self.emails.btn_enviar_todos.isEnabled())


class TestTabsCertificadosEmails(GuiTestCase):

    def test_etapa7_fluxo_completo_relatorio_justificativa_certificados_e_emails(self):
        from pypdf import PdfWriter
        from pptx import Presentation
        from pptx.util import Inches
        from PySide6.QtWidgets import QDialog, QMessageBox
        import core.certificados as cert_mod
        from core.cursos_repo import obter_curso
        import core.emails as email_mod
        from gui.tabs.tab_relatorio import _DialogJustificativa

        raiz = self.temp_dir / "raiz_etapa7"
        staging = self.temp_dir / "staging_etapa7"
        staging.mkdir()

        # Prepara recursos globais: servidores.xlsx e modelo.pptx
        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA", "BRUNO SOUZA"],
            "UORG": ["SGP", "DITEC"],
            "EMAIL": ["alice@anm.gov.br", "bruno@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_modelo = staging / "modelo_anm.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tb.text_frame.text = "Certificado <<NOME>> - <<CURSO>>"
        prs.save(arq_modelo)

        janela = MainWindow(raiz_dados=raiz)
        self.assertEqual(janela.tabs.count(), 5)

        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_modelo)])

        id_curso = janela.acao_novo_curso("Treinamento Segurança de Barragens")
        self.assertIsNotNone(id_curso)

        # Importa convidados + 2 presenças (Alice presente nos 2 dias, Bruno ausente no dia 2)
        arq_conv = staging / "convocados.csv"
        arq_conv.write_text(
            "Relatório\nData\nNome\n"
            "ALICE SILVA <alice@anm.gov.br>\n"
            "BRUNO SOUZA <bruno@anm.gov.br>\n",
            encoding="utf-8",
        )
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])

        arq_d1 = staging / "dia_1.csv"
        arq_d1.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n"
            "Bruno Souza\tbruno@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 8:00:00 AM\n"
            "Hora de término\t8/11/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )
        janela.tab_arquivos._ao_importar_presencas([str(arq_d1), str(arq_d2)])

        # 1. Aba 3: Gera relatório inicial (Alice APTO, Bruno Ausente dia 2 / NÃO APTO)
        janela.tab_relatorio.acao_gerar_relatorio()
        with patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")), \
             patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")):
            self._aguardar_worker(janela)

            self.assertTrue(janela.tab_relatorio.btn_abrir_excel.isEnabled())
            self.assertIn("Aptos: 1", janela.tab_relatorio.lbl_resumo.text())
            self.assertIn("Não aptos: 1", janela.tab_relatorio.lbl_resumo.text())

            tbl_m = janela.tab_relatorio.tabela_matriz
            self.assertEqual(tbl_m.rowCount(), 2)
            self.assertEqual(tbl_m.item(0, 0).text(), "ALICE SILVA")
            self.assertIn("APTO", tbl_m.item(0, 7).text())
            self.assertEqual(tbl_m.item(1, 0).text(), "BRUNO SOUZA")
            self.assertIn("Ausente", tbl_m.item(1, 3).text())
            self.assertIn("NÃO APTO", tbl_m.item(1, 7).text())

            # Aba 4 já recebeu atualização automática (somente Alice apta)
            self.assertEqual(janela.tab_certificados.tabela.rowCount(), 1)
            self.assertEqual(janela.tab_certificados.tabela.item(0, 0).text(), "ALICE SILVA")

            # 2. Aba 3: Justifica falta do Bruno no encontro 2 via duplo clique simulando diálogo
            def _fake_exec_just(dlg_self):
                dlg_self.txt_motivo.setText("Atestado médico")
                dlg_self._ao_confirmar()
                return dlg_self.result()

            with patch.object(_DialogJustificativa, "exec", _fake_exec_just):
                janela.tab_relatorio.tabela_matriz.setCurrentCell(1, 3)
                janela.tab_relatorio._ao_clicar_justificar()
                self._aguardar_worker(janela)

            _, cfg_just = obter_curso(id_curso, raiz=raiz)
            self.assertEqual(len(cfg_just.justificativas), 1)
            self.assertEqual(cfg_just.justificativas[0].arquivo_encontro, "dia_2.csv")
            self.assertEqual(cfg_just.justificativas[0].tempo_abonado_segundos, 4 * 3600)

            self.assertIn("Aptos: 2", janela.tab_relatorio.lbl_resumo.text())
            self.assertIn("Justificado", tbl_m.item(1, 3).text())
            self.assertIn("APTO", tbl_m.item(1, 7).text())
            self.assertEqual(janela.tab_certificados.tabela.rowCount(), 2)

            # 3. Aba 4: Emissão unificada sem 3 rádios + visualização/download individual por pessoa
            self.assertFalse(hasattr(janela.tab_certificados, "rb_completo"))
            self.assertFalse(hasattr(janela.tab_certificados, "rb_individuais"))
            self.assertFalse(hasattr(janela.tab_certificados, "rb_juntar"))
            self.assertEqual(janela.tab_certificados.tabela.item(0, 6).text(), "Pendente")

            def _fake_gerar_pdf_pessoa(linha, **kwargs):
                out = Path(kwargs["pasta_pdf"]) / f"CERT_{cert_mod.nome_seguro_arquivo(linha['Nome'])}.pdf"
                out.parent.mkdir(parents=True, exist_ok=True)
                wr = PdfWriter()
                wr.add_blank_page(width=200, height=140)
                with open(out, "wb") as f:
                    wr.write(f)
                return out

            fake_ppt = MagicMock()
            fake_pres = MagicMock()
            fake_pres.Slides.Count = 1

            def _fake_save_as(caminho_dest, _fmt=24):
                p = Presentation()
                p.slides.add_slide(p.slide_layouts[6])
                p.save(caminho_dest)

            fake_pres.SaveAs.side_effect = _fake_save_as
            fake_ppt.Presentations.Open.return_value = fake_pres

            import core.diagnostico as diag_mod
            ok_ppt = diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "Pronto.")
            ok_rec = diag_mod.StatusItemDiagnostico("recursos", "Arquivos e Permissões", "OK", "Pronto.")
            with patch.object(cert_mod.win32, "Dispatch", return_value=fake_ppt), \
                 patch.object(cert_mod, "gerar_pdf_pessoa", side_effect=_fake_gerar_pdf_pessoa), \
                 patch("gui.tabs.tab_certificados.verificar_powerpoint", return_value=ok_ppt), \
                 patch("gui.tabs.tab_certificados.verificar_recursos_sistema", return_value=ok_rec):
                janela.tab_certificados.acao_executar()
                self._aguardar_worker(janela)

            self.assertTrue(janela.tab_certificados.btn_abrir_pdf.isEnabled())
            self.assertTrue(janela.tab_certificados.btn_abrir_ppt.isEnabled())
            self.assertTrue(janela.tab_certificados._caminho_pdf_junto.exists())
            self.assertTrue(janela.tab_certificados._caminho_ppt_junto.exists())

            acoes_alice = janela.tab_certificados.tabela.cellWidget(0, 6)
            self.assertIsNotNone(acoes_alice)
            self.assertEqual([b.text() for b in acoes_alice.botoes], ["Ver", "Baixar..."])

            import gui.tabs.tab_certificados as tab_cert_mod
            with patch.object(tab_cert_mod, "abrir_no_sistema") as mock_abrir, \
                 patch.object(tab_cert_mod, "salvar_copia_como") as mock_salvar:
                acoes_alice.botoes[0].click()
                janela.tab_certificados._ao_duplo_clique_linha(0, 0)
                acoes_alice.botoes[1].click()
                self.assertEqual(mock_abrir.call_count, 2)
                self.assertIn("CERT_ALICE_SILVA.pdf", str(mock_abrir.call_args[0][1]))
                mock_salvar.assert_called_once()
                self.assertIn("CERT_ALICE_SILVA.pdf", str(mock_salvar.call_args[0][1]))

            # 4. Aba 5: Teste Outlook + Disparo em Lote com mock COM Outlook
            self.assertEqual(janela.tab_emails.cmb_participante_teste.count(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.rowCount(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.item(0, 2).text(), "PRONTO")
            self.assertTrue(janela.tab_emails.btn_enviar_todos.isEnabled())
            self.assertTrue(janela.tab_emails.btn_teste_outlook.isEnabled())

            fake_outlook = MagicMock()
            fake_mail_itens = []

            def _criar_item(_tipo):
                m = MagicMock()
                fake_mail_itens.append(m)
                return m

            fake_outlook.CreateItem.side_effect = _criar_item

            with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
                janela.tab_emails.acao_teste_outlook()
                self._aguardar_worker(janela)
                self.assertEqual(len(fake_mail_itens), 1)
                fake_mail_itens[0].Display.assert_called_once()

                with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
                    janela.tab_emails.acao_enviar_todos()
                    self._aguardar_worker(janela)

            # 1 teste Display + 2 envios em lote
            self.assertEqual(len(fake_mail_itens), 3)
            fake_mail_itens[1].Send.assert_called_once()
            fake_mail_itens[2].Send.assert_called_once()
            self.assertEqual(janela.tab_emails.tabela_envio.rowCount(), 2)
            self.assertEqual(janela.tab_emails.tabela_envio.item(0, 2).text(), "ENVIADO")
            self.assertEqual(janela.tab_emails.tabela_envio.item(1, 2).text(), "ENVIADO")
            self.assertTrue(janela.tab_emails.btn_abrir_log.isEnabled())

        janela.close()

    def test_aba5_assunto_e_mensagem_antes_de_conferencia_previa_e_persiste_no_rascunho(self):
        from pptx import Presentation
        from PySide6.QtWidgets import QMessageBox
        from pypdf import PdfWriter
        import core.emails as email_mod
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import obter_curso

        raiz = self.temp_dir / "dados_aba5_email"
        staging = self.temp_dir / "staging_aba5"
        staging.mkdir(parents=True, exist_ok=True)

        arq_serv = staging / "servidores.xlsx"
        pd.DataFrame({
            "NOME SERVIDOR": ["ALICE SILVA"],
            "UORG": ["SGP"],
            "EMAIL": ["alice@anm.gov.br"],
        }).to_excel(arq_serv, index=False)

        arq_mod = staging / "modelo.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)

        arq_conv = staging / "conv.csv"
        arq_conv.write_text("Relatório\nData\nNome\nALICE SILVA <alice@anm.gov.br>\n", encoding="utf-8")

        arq_pres = staging / "dia_1.csv"
        arq_pres.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\nNome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t4h 0m 0s\n",
            encoding="utf-16",
        )

        janela = MainWindow(raiz_dados=raiz)
        janela.resize(1180, 780)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_mod)])
        id_curso = janela.acao_novo_curso("Curso Mensagem na Aba 5")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_pres)])
        with patch.object(QMessageBox, "warning", side_effect=lambda _p, t, m: self.fail(f"WARN: {t}: {m}")), \
             patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

        pasta_pdf = obter_pasta_saida_curso(janela.curso_atual_pasta) / "certificados_pdf"
        pasta_pdf.mkdir(parents=True, exist_ok=True)
        pdf_alice = pasta_pdf / "CERT_ALICE_SILVA.pdf"
        wr = PdfWriter()
        wr.add_blank_page(width=200, height=140)
        with open(pdf_alice, "wb") as f:
            wr.write(f)
        janela.tab_emails.atualizar_dados()

        janela.tabs.setCurrentIndex(4)
        janela.show()
        QApplication.processEvents()

        self.assertEqual(janela.tabs.tabText(1), "2. Dados e Critérios")
        self.assertEqual(janela.tab_arquivos.btn_avancar.text(), "Avançar para Dados e Critérios →")
        self.assertLess(janela.tab_emails.card_email.y(), janela.tab_emails.card_teste.y())
        self.assertLess(janela.tab_emails.card_teste.y(), janela.tab_emails.card_envio.y())

        # Corpo vazio bloqueia envio e conferência
        janela.tab_emails.txt_corpo_email.setPlainText("")
        self.assertFalse(janela.tab_emails.btn_salvar_email.isEnabled())
        self.assertFalse(janela.tab_emails.btn_teste_outlook.isEnabled())
        self.assertFalse(janela.tab_emails.btn_enviar_todos.isEnabled())
        self.assertTrue(janela.tab_emails.lbl_validacao_email.isVisibleTo(janela.tab_emails))

        # Edição direta na Aba 5 persiste automaticamente ao abrir rascunho de teste no Outlook
        janela.tab_emails.txt_assunto_email.setText("Certificado ANM - {nome_curso}")
        janela.tab_emails.txt_corpo_email.setPlainText(
            "Prezado(a) {nome_participante}, segue seu certificado do {nome_curso}."
        )
        self.assertTrue(janela.tab_emails.btn_salvar_email.isEnabled())
        self.assertTrue(janela.tab_emails.btn_teste_outlook.isEnabled())
        self.assertTrue(janela.tab_emails.btn_enviar_todos.isEnabled())

        fake_outlook = MagicMock()
        fake_mail = MagicMock()
        fake_outlook.CreateItem.return_value = fake_mail
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            janela.tab_emails.acao_teste_outlook()
            self._aguardar_worker(janela)

        self.assertEqual(fake_mail.Subject, "Certificado ANM - Curso Mensagem na Aba 5")
        self.assertEqual(fake_mail.Body, "Prezado(a) ALICE SILVA, segue seu certificado do Curso Mensagem na Aba 5.")
        _, cfg_salva = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_salva.assunto_email, "Certificado ANM - {nome_curso}")
        self.assertEqual(
            cfg_salva.corpo_email,
            "Prezado(a) {nome_participante}, segue seu certificado do {nome_curso}.",
        )

        # Alteração na Aba 5 também salva automaticamente ao trocar de aba
        janela.tab_emails.txt_assunto_email.setText("Assunto Atualizado - {nome_curso}")
        janela.tabs.setCurrentIndex(0)
        _, cfg_troca = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_troca.assunto_email, "Assunto Atualizado - {nome_curso}")
        janela.close()

    def test_tab_certificados_expandir_visualizacao_e_busca(self):
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import criar_curso
        from gui.tabs.tab_certificados import TabCertificadosWidget, _DialogCertificadosExpandido

        raiz = self.temp_dir / "dados_certs_expandido"
        pasta_curso, cfg = criar_curso("Curso Certificados Ampliado", raiz=raiz)
        pasta_saida = obter_pasta_saida_curso(pasta_curso)
        pasta_rel = pasta_saida / "relatorio_presencas"
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_rel.mkdir(parents=True, exist_ok=True)
        pasta_pdf.mkdir(parents=True, exist_ok=True)

        nomes = [f"Servidor Teste {i:02d}" for i in range(1, 13)]
        emails = [f"servidor{i:02d}@anm.gov.br" for i in range(1, 13)]
        aptos = ["APTO" if i <= 9 else "NÃO APTO" for i in range(1, 13)]
        df_rel = pd.DataFrame({
            "Nome": nomes,
            "UORG": ["SGP" if i % 2 == 0 else "DIF" for i in range(1, 13)],
            "Email": emails,
            "Presenças": ["3 de 3" if i <= 9 else "1 de 3" for i in range(1, 13)],
            "CH Total": ["12h 00m 00s" if i <= 9 else "04h 00m 00s" for i in range(1, 13)],
            "Apto por CH": aptos,
        })
        df_rel.to_excel(pasta_rel / "relatorio.xlsx", index=False)
        (pasta_pdf / "CERT_SERVIDOR_TESTE_01.pdf").write_text("pdf", encoding="utf-8")

        tab = TabCertificadosWidget(executar_worker_fn=lambda *a, **k: None, raiz_dados=raiz)
        self.assertFalse(tab.btn_expandir.isEnabled())
        tab.carregar_curso(pasta_curso, cfg)
        self.assertTrue(tab.btn_expandir.isEnabled())
        self.assertEqual(tab.cmb_filtro.currentIndex(), 0)
        self.assertEqual(tab.tabela.rowCount(), 9)
        self.assertEqual(tab.lbl_contagem.text(), "(9 de 12 exibidos)")

        # Aplica filtro "Todos" e busca específica antes de expandir
        tab.cmb_filtro.setCurrentIndex(2)
        self.assertEqual(tab.tabela.rowCount(), 12)
        self.assertEqual(tab.lbl_contagem.text(), "(12 participante(s))")
        tab.txt_busca.setText("Teste 01")
        self.assertEqual(tab.tabela.rowCount(), 1)
        self.assertEqual(tab.lbl_contagem.text(), "(1 de 12 exibidos)")

        import gui.tabs.tab_certificados as tab_cert_mod

        def _fake_exec_exp(dlg_self):
            self.assertEqual(dlg_self.painel.cmb_filtro.currentIndex(), 2)
            self.assertEqual(dlg_self.painel.txt_busca.text(), "Teste 01")
            self.assertEqual(dlg_self.painel.tabela.rowCount(), 1)
            acoes = dlg_self.painel.tabela.cellWidget(0, 6)
            self.assertIsNotNone(acoes)
            with patch.object(tab_cert_mod, "abrir_no_sistema") as mock_abrir, \
                 patch.object(tab_cert_mod, "salvar_copia_como") as mock_salvar:
                acoes.botoes[0].click()
                acoes.botoes[1].click()
                mock_abrir.assert_called_once()
                self.assertIs(mock_abrir.call_args[0][0], dlg_self)
                self.assertIn("CERT_SERVIDOR_TESTE_01.pdf", str(mock_abrir.call_args[0][1]))
                mock_salvar.assert_called_once()
                self.assertIs(mock_salvar.call_args[0][0], dlg_self)
                self.assertIn("CERT_SERVIDOR_TESTE_01.pdf", str(mock_salvar.call_args[0][1]))
            # Altera filtro/busca no diálogo expandido e confirma sincronização ao fechar
            dlg_self.painel.cmb_filtro.setCurrentIndex(1)
            dlg_self.painel.txt_busca.setText("")
            return 1

        with patch.object(_DialogCertificadosExpandido, "exec", _fake_exec_exp):
            tab.btn_expandir.click()

        self.assertEqual(tab.cmb_filtro.currentIndex(), 1)
        self.assertEqual(tab.txt_busca.text(), "")
        self.assertEqual(tab.tabela.rowCount(), 3)
        self.assertEqual(tab.lbl_contagem.text(), "(3 de 12 exibidos)")
        self.assertIsNone(tab._dlg_expandido)

        # Em janelas largas/maximizadas, a soma das colunas preenche toda a largura útil sem sobra à direita
        tab.resize(1560, 760)
        tab.show()
        self.app.processEvents()
        self.app.processEvents()
        soma_cols = sum(tab.tabela.columnWidth(c) for c in range(tab.tabela.columnCount()))
        self.assertGreaterEqual(soma_cols, tab.tabela.viewport().width() - 2)
        tab.close()

    def test_tab_emails_expandir_visualizacao_e_busca_disparo_massa(self):
        from core.app_paths import obter_pasta_saida_curso
        from core.cursos_repo import criar_curso
        from gui.tabs.tab_emails import TabEmailsWidget, _DialogEnvioExpandido

        raiz = self.temp_dir / "dados_emails_expandido"
        pasta_curso, cfg = criar_curso("Curso Envio Ampliado", raiz=raiz)
        pasta_saida = obter_pasta_saida_curso(pasta_curso)
        pasta_rel = pasta_saida / "relatorio_presencas"
        pasta_pdf = pasta_saida / "certificados_pdf"
        pasta_rel.mkdir(parents=True, exist_ok=True)
        pasta_pdf.mkdir(parents=True, exist_ok=True)

        pd.DataFrame({
            "Nome": ["Alice Oliveira", "Bruno Santos", "Camila Costa"],
            "UORG": ["SGP", "DIF", "SRM"],
            "Email": ["alice@anm.gov.br", "", "camila@anm.gov.br"],
            "Presenças": ["4", "4", "4"],
            "CH Total": ["16h", "16h", "16h"],
            "Apto por CH": ["APTO", "APTO", "APTO"],
        }).to_excel(pasta_rel / "relatorio.xlsx", index=False)
        (pasta_pdf / "CERT_ALICE_OLIVEIRA.pdf").write_text("pdf", encoding="utf-8")

        tab = TabEmailsWidget(executar_worker_fn=lambda *a, **k: None)
        self.assertFalse(tab.btn_expandir.isEnabled())
        tab.carregar_curso(pasta_curso, cfg)
        self.assertTrue(tab.btn_expandir.isEnabled())
        self.assertEqual(tab.tabela_envio.rowCount(), 3)
        self.assertEqual(tab.lbl_contagem_envio.text(), "(3 destinatário(s))")
        self.assertEqual(tab.tabela_envio.item(0, 2).text(), "PRONTO")
        self.assertEqual(tab.tabela_envio.item(1, 2).text(), "SEM E-MAIL")
        self.assertEqual(tab.tabela_envio.item(2, 2).text(), "SEM PDF")

        # Filtra "Pendências / Falhas" e busca "Bruno" antes de expandir
        tab.cmb_filtro_envio.setCurrentIndex(2)
        self.assertEqual(tab.tabela_envio.rowCount(), 2)
        tab.txt_busca_envio.setText("Bruno")
        self.assertEqual(tab.tabela_envio.rowCount(), 1)
        self.assertEqual(tab.lbl_contagem_envio.text(), "(1 de 3 exibidos)")

        def _fake_exec_exp(dlg_self):
            self.assertEqual(dlg_self.painel.cmb_filtro.currentIndex(), 2)
            self.assertEqual(dlg_self.painel.txt_busca.text(), "Bruno")
            self.assertEqual(dlg_self.painel.tabela_envio.rowCount(), 1)
            self.assertTrue(dlg_self.painel.btn_enviar_todos.isEnabled())
            dlg_self.painel.cmb_filtro.setCurrentIndex(1)
            dlg_self.painel.txt_busca.setText("")
            return 1

        with patch.object(_DialogEnvioExpandido, "exec", _fake_exec_exp):
            tab.btn_expandir.click()

        self.assertEqual(tab.cmb_filtro_envio.currentIndex(), 1)
        self.assertEqual(tab.txt_busca_envio.text(), "")
        self.assertEqual(tab.tabela_envio.rowCount(), 1)
        self.assertEqual(tab.tabela_envio.item(0, 0).text(), "Alice Oliveira")
        self.assertIsNone(tab._dlg_expandido)
        tab.close()

    def test_botoes_salvar_feedback_visual_tab_config_e_tab_emails(self):
        from core.cursos_repo import criar_curso, salvar_curso

        raiz = self.temp_dir / "dados_save_feedback"
        pasta_curso, cfg = criar_curso("Curso Teste Feedback Salvar", raiz=raiz)
        cfg.carga_horaria = 12
        cfg.data_inicio = "10/08/2026"
        cfg.data_fim = "12/08/2026"
        cfg.data_emissao = "12/08/2026"
        salvar_curso(pasta_curso, cfg)

        janela = MainWindow(raiz_dados=raiz, auto_verificar_com=False)
        janela._carregar_lista_cursos(id_preferido=pasta_curso.name)
        janela.show()
        self.app.processEvents()

        # Estado inicial limpo na Aba 2
        cfg_tab = janela.tab_config
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessOutlineButton")
        self.assertEqual(cfg_tab.btn_salvar.text(), "Salvar Configurações")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())

        # Ao editar campo de critérios ou custo, acende pendente ('sujo')
        cfg_tab.spin_pct_carga.setValue(80)
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessSolidButton")
        self.assertIn("*", cfg_tab.btn_salvar.text())
        self.assertFalse(cfg_tab.lbl_feedback_salvar.isHidden())
        self.assertEqual(cfg_tab.lbl_feedback_salvar.property("estado"), "sujo")
        self.assertIn("Alterações não salvas", cfg_tab.lbl_feedback_salvar.text())

        # Ao clicar em salvar, o indicativo de pendência some imediatamente e exibe confirmação breve '✓ Salvo!'
        cfg_tab.btn_salvar.click()
        self.assertEqual(cfg_tab.btn_salvar.text(), "✓ Salvo!")
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessSolidButton")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())
        self.assertIn("salvas", janela.log_panel.lbl_status.text().lower())

        # Ao expirar flash temporário, volta ao estado limpo tradicional sem horário ou badge residual
        cfg_tab._ctrl_salvar._ao_expirar_flash()
        self.assertEqual(cfg_tab.btn_salvar.text(), "Salvar Configurações")
        self.assertEqual(cfg_tab.btn_salvar.objectName(), "SuccessOutlineButton")
        self.assertTrue(cfg_tab.lbl_feedback_salvar.isHidden())

        # Mesmo comportamento na Aba 5 (Salvar Mensagem)
        em_tab = janela.tab_emails
        janela.tabs.setCurrentIndex(4)
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessOutlineButton")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())

        em_tab.txt_assunto_email.setText("Certificado Especial - {nome_curso}")
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessSolidButton")
        self.assertEqual(em_tab.lbl_feedback_salvar.property("estado"), "sujo")
        self.assertIn("Alterações não salvas", em_tab.lbl_feedback_salvar.text())

        em_tab.btn_salvar_email.click()
        self.assertEqual(em_tab.btn_salvar_email.text(), "✓ Salvo!")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())
        self.assertIn("salvos", janela.log_panel.lbl_status.text().lower())

        em_tab._ctrl_salvar_email._ao_expirar_flash()
        self.assertEqual(em_tab.btn_salvar_email.text(), "Salvar Mensagem")
        self.assertEqual(em_tab.btn_salvar_email.objectName(), "SuccessOutlineButton")
        self.assertTrue(em_tab.lbl_feedback_salvar.isHidden())

        # Em Conferência Prévia, roda do mouse NÃO altera o destinatário selecionado
        from PySide6.QtCore import QPoint
        from PySide6.QtGui import QWheelEvent
        from PySide6.QtTest import QTest

        em_tab.cmb_participante_teste.addItem("Alice <alice@anm.gov.br>", {"nome": "Alice", "email": "alice@anm.gov.br"})
        em_tab.cmb_participante_teste.addItem("Bruno <bruno@anm.gov.br>", {"nome": "Bruno", "email": "bruno@anm.gov.br"})
        em_tab.cmb_participante_teste.setCurrentIndex(0)
        em_tab.cmb_participante_teste.setFocus()
        ev_wheel = QWheelEvent(
            QPointF(10, 10),
            QPointF(10, 10),
            QPoint(0, -120),
            QPoint(0, -120),
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
            Qt.ScrollPhase.NoScrollPhase,
            False,
        )
        em_tab.cmb_participante_teste.wheelEvent(ev_wheel)
        self.assertFalse(ev_wheel.isAccepted())
        self.assertEqual(em_tab.cmb_participante_teste.currentIndex(), 0)
        QTest.keyClick(em_tab.cmb_participante_teste, Qt.Key.Key_Down)
        self.assertEqual(em_tab.cmb_participante_teste.currentIndex(), 1)
        janela.close()

    def test_aba5_marcadores_amigaveis_foco_aviso_preview_e_restaurar_padrao(self):
        from PySide6.QtCore import QEvent
        from PySide6.QtWidgets import QDialog, QLabel, QMessageBox, QPlainTextEdit
        from core.config import DEFAULT_ASSUNTO_EMAIL, DEFAULT_CORPO_EMAIL
        from core.cursos_repo import criar_curso, salvar_curso

        raiz = self.temp_dir / "raiz_aba5_ux"
        pasta_curso, cfg = criar_curso("Ética no Serviço Público", raiz=raiz)
        cfg.carga_horaria = 1
        cfg.data_inicio = "14/09/2026"
        cfg.data_fim = ""
        salvar_curso(pasta_curso, cfg)

        janela = MainWindow(raiz_dados=raiz)
        em_tab = janela.tab_emails
        janela.tabs.setCurrentIndex(4)
        janela.show()
        QApplication.processEvents()

        # 1. Chips amigáveis e tooltips
        esperados = {
            "{nome_participante}": "+ Nome do Participante",
            "{nome_curso}": "+ Nome do Curso",
            "{carga_horaria}": "+ Carga Horária",
            "{periodo}": "+ Período",
        }
        self.assertEqual(set(em_tab._botoes_marcadores.keys()), set(esperados.keys()))
        for marcador, rotulo in esperados.items():
            btn = em_tab._botoes_marcadores[marcador]
            self.assertEqual(btn.text(), rotulo)
            self.assertIn(marcador, btn.toolTip())

        # 2. Botão Restaurar Padrão inicia desabilitado quando texto é o padrão
        self.assertTrue(em_tab.esta_no_texto_padrao())
        self.assertFalse(em_tab.btn_restaurar_padrao.isEnabled())

        # 3. Inserção com fallback no Corpo (sem foco prévio em Assunto/Corpo)
        em_tab.txt_corpo_email.setPlainText("Olá , bom dia!")
        cursor_corpo = em_tab.txt_corpo_email.textCursor()
        cursor_corpo.setPosition(4)
        em_tab.txt_corpo_email.setTextCursor(cursor_corpo)
        em_tab._botoes_marcadores["{nome_participante}"].click()
        self.assertEqual(em_tab.txt_corpo_email.toPlainText(), "Olá {nome_participante}, bom dia!")

        # 4. Inserção na posição do cursor no Assunto após foco em txt_assunto_email
        em_tab.txt_assunto_email.setText("Certificado - ")
        em_tab.txt_assunto_email.setCursorPosition(len("Certificado - "))
        em_tab.txt_assunto_email.setFocus()
        QApplication.processEvents()
        em_tab._botoes_marcadores["{nome_curso}"].click()
        self.assertEqual(em_tab.txt_assunto_email.text(), "Certificado - {nome_curso}")

        # Alterna foco para o Corpo e insere {periodo} e {carga_horaria}
        em_tab.txt_corpo_email.setFocus()
        QApplication.processEvents()
        em_tab._botoes_marcadores["{periodo}"].click()
        em_tab._botoes_marcadores["{carga_horaria}"].click()
        self.assertIn("{periodo}", em_tab.txt_corpo_email.toPlainText())
        self.assertIn("{carga_horaria}", em_tab.txt_corpo_email.toPlainText())

        # 5. Aviso discreto de marcadores desconhecidos e remoção ao corrigir
        em_tab.txt_assunto_email.setText("Certificado {CURSO}")
        em_tab.txt_corpo_email.setPlainText("Olá {nome}, curso {nome_cursos} e {nome_participante}.")
        QApplication.processEvents()
        self.assertTrue(em_tab.lbl_aviso_marcadores.isVisibleTo(em_tab))
        aviso_txt = em_tab.lbl_aviso_marcadores.text()
        self.assertIn("{CURSO}", aviso_txt)
        self.assertIn("{nome}", aviso_txt)
        self.assertIn("{nome_cursos}", aviso_txt)
        # Marcadores inválidos não bloqueiam salvar
        self.assertTrue(em_tab.btn_salvar_email.isEnabled())

        # Corrigindo para marcadores válidos oculta o aviso
        em_tab.txt_assunto_email.setText("Certificado - {nome_curso} ({carga_horaria})")
        em_tab.txt_corpo_email.setPlainText(
            "Prezado(a) {nome_participante}, curso {nome_curso} em {periodo} ({carga_horaria})."
        )
        QApplication.processEvents()
        self.assertFalse(em_tab.lbl_aviso_marcadores.isVisibleTo(em_tab))

        # 6. Pré-visualização renderiza os 4 marcadores (inclusive curso de 1 dia / 1 hora)
        em_tab.cmb_participante_teste.addItem(
            "Maria Clara <maria@anm.gov.br>",
            {"nome": "Maria Clara", "email": "maria@anm.gov.br"},
        )
        em_tab.cmb_participante_teste.setCurrentIndex(0)
        capturado = {}

        def _fake_exec_preview(dlg_self):
            labels = [lbl.text() for lbl in dlg_self.findChildren(QLabel)]
            edits = dlg_self.findChildren(QPlainTextEdit)
            lbl_valor = dlg_self.findChild(QLabel, "PreviewAssuntoValor")
            capturado["tem_titulo_assunto"] = "Assunto:" in labels
            capturado["tem_titulo_mensagem"] = "Mensagem:" in labels
            capturado["assunto"] = lbl_valor.text() if lbl_valor is not None else ""
            capturado["corpo"] = edits[0].toPlainText() if edits else ""
            return QDialog.DialogCode.Accepted

        with patch.object(QDialog, "exec", _fake_exec_preview):
            for btn in em_tab.card_email.findChildren(type(em_tab.btn_salvar_email)):
                if btn.text() == "Pré-visualizar E-mail":
                    btn.click()
                    break

        self.assertTrue(capturado["tem_titulo_assunto"])
        self.assertTrue(capturado["tem_titulo_mensagem"])
        self.assertEqual(capturado["assunto"], "Certificado - Ética no Serviço Público (1 hora)")
        self.assertEqual(
            capturado["corpo"],
            "Prezado(a) Maria Clara, curso Ética no Serviço Público em 14 de setembro de 2026 (1 hora).",
        )

        # 7. Restaurar Padrão: habilitado quando editado; cancelar mantém texto; confirmar restaura
        self.assertTrue(em_tab.btn_restaurar_padrao.isEnabled())
        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No):
            em_tab.btn_restaurar_padrao.click()
        self.assertEqual(em_tab.txt_assunto_email.text(), "Certificado - {nome_curso} ({carga_horaria})")

        with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes):
            em_tab.btn_restaurar_padrao.click()
        self.assertEqual(em_tab.txt_assunto_email.text(), DEFAULT_ASSUNTO_EMAIL)
        self.assertEqual(em_tab.txt_corpo_email.toPlainText(), DEFAULT_CORPO_EMAIL)
        self.assertTrue(em_tab.esta_no_texto_padrao())
        self.assertFalse(em_tab.btn_restaurar_padrao.isEnabled())

        janela.close()


if __name__ == "__main__":
    unittest.main()
