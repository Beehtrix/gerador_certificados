"""Testes unitários e de integração de certificados PowerPoint/PDF e e-mails."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest
from unittest.mock import MagicMock, PropertyMock, patch

import pandas as pd
from pypdf import PdfWriter

from tests._fixtures import DIRETORIO_RAIZ as diretorio_raiz, TempDirTestCase
import core.certificados as cert_mod
from core.config import DEFAULT_ASSUNTO_EMAIL, DEFAULT_CORPO_EMAIL
from core.certificados import (
    formatar_carga_horaria,
    periodo_por_extenso,
    nome_seguro_arquivo,
    juntar_certificados_pdf,
    carregar_relatorio_presenca,
)
from core.emails import (
    criar_corpo_email,
    encontrar_marcadores_desconhecidos,
    renderizar_assunto_email,
)


class TestSessaoPowerPoint(TempDirTestCase):
    def setUp(self):
        super().setUp()
        self.aptos = pd.DataFrame([{"Nome": "Ana"}])
        self.modelo = self.temp_dir / "modelo.pptx"
        self.saida = self.temp_dir / "todos.pptx"
        self.ppt = MagicMock(Visible=0, DisplayAlerts=2)
        self.ppt.Presentations.Count = 0
        self.copia = self.ppt.Presentations.Open.return_value
        self.copia.Slides.Count = 1
        self.copia.SaveAs.side_effect = lambda destino, formato: Path(destino).touch()
        dispatch = patch.object(cert_mod.win32, "Dispatch", return_value=self.ppt)
        dispatch.start()
        self.addCleanup(dispatch.stop)
        processos = patch.object(cert_mod, "listar_processos_em_execucao", return_value={"python.exe"})
        self.processos = processos.start()
        self.addCleanup(processos.stop)

    def test_lote_preserva_powerpoint_ja_aberto_mesmo_sem_documentos_ao_final(self):
        self.processos.return_value.add("powerpnt.exe")
        resultado = cert_mod.gerar_todos_certificados(
            self.aptos, self.modelo, None, self.temp_dir / "pdf", self.temp_dir / "logs",
            {}, caminho_ppt_junto=self.saida,
        )
        self.assertEqual(resultado["Status"].tolist(), ["OK"])
        self.assertTrue(self.saida.exists())
        self.assertEqual(self.copia.Close.call_count, 2)
        self.ppt.Quit.assert_not_called()
        self.assertEqual(self.ppt.DisplayAlerts, 2)

    def test_preserva_apresentacao_existente_nos_tres_fluxos(self):
        self.ppt.Presentations.Count = 1
        cert_mod.gerar_pdf_pessoa(self.aptos.iloc[0], self.modelo, None, self.temp_dir, {})
        cert_mod.gerar_powerpoint_consolidado(self.aptos, self.modelo, self.saida, {})
        cert_mod.gerar_todos_certificados(
            self.aptos, self.modelo, None, self.temp_dir / "pdf", self.temp_dir / "logs", {},
        )
        self.assertEqual(self.copia.Close.call_count, 3)
        self.ppt.Quit.assert_not_called()
        self.assertEqual(self.ppt.DisplayAlerts, 2)

    def test_preserva_apresentacao_aberta_durante_geracao_com_erro(self):
        def falhar_ao_salvar(*args):
            self.ppt.Presentations.Count = 1
            raise RuntimeError("erro de exportação")

        self.copia.SaveAs.side_effect = falhar_ao_salvar
        with self.assertRaisesRegex(RuntimeError, "erro de exportação"):
            cert_mod.gerar_powerpoint_consolidado(self.aptos, self.modelo, self.saida, {})
        self.copia.Close.assert_called_once()
        self.ppt.Quit.assert_not_called()
        self.assertEqual(self.ppt.DisplayAlerts, 2)

    def test_nao_encerra_se_contagem_final_indisponivel(self):
        type(self.ppt.Presentations).Count = PropertyMock(side_effect=[0, RuntimeError("COM")])
        cert_mod.gerar_pdf_pessoa(self.aptos.iloc[0], self.modelo, None, self.temp_dir, {})
        self.ppt.Quit.assert_not_called()

    def test_instancia_fornecida_fica_sob_controle_do_chamador(self):
        cert_mod.gerar_powerpoint_consolidado(self.aptos, self.modelo, self.saida, {}, powerpoint=self.ppt)
        self.copia.Close.assert_called_once()
        self.ppt.Quit.assert_not_called()
        self.processos.assert_not_called()

    def test_falha_individual_preserva_validos_e_nao_consolida_lote_incompleto(self):
        def salvar(destino, formato):
            Path(destino).write_bytes(b"pdf")
            if "BIA" in destino:
                raise RuntimeError("exportação interrompida")

        self.copia.SaveAs.side_effect = salvar
        pasta = self.temp_dir / "pdf"
        resultado = cert_mod.gerar_todos_certificados(
            pd.DataFrame({"Nome": ["Ana", "Bia"]}), self.modelo, None, pasta,
            self.temp_dir / "logs", {}, caminho_ppt_junto=self.saida,
        )
        self.assertEqual(resultado["Status"].tolist(), ["OK", "ERRO"])
        self.assertTrue((pasta / "CERT_ANA.pdf").exists())
        self.assertFalse((pasta / "CERT_BIA.pdf").exists())
        self.assertFalse(self.saida.exists())
        self.assertEqual(len(list((self.temp_dir / "logs").glob("log_certificados_*.xlsx"))), 1)


class TestCertificadosEmails(TempDirTestCase):

    def test_periodo_por_extenso(self):
        tipo, texto = periodo_por_extenso("24/08/2026", "27/08/2026")
        self.assertEqual(tipo, "período")
        self.assertEqual(texto, "24 a 27 de agosto de 2026")

        tipo_dia, texto_dia = periodo_por_extenso("24/08/2026", None)
        self.assertEqual(tipo_dia, "dia")
        self.assertEqual(texto_dia, "24 de agosto de 2026")

    def test_nome_seguro_arquivo(self):
        self.assertEqual(nome_seguro_arquivo('José da Silva / "Diretor"'), "JOSÉ_DA_SILVA_DIRETOR")

    def test_corpo_email_padrao_divcam_e_limpeza(self):
        self.assertEqual(DEFAULT_ASSUNTO_EMAIL, "Certificado - Curso {nome_curso}")
        self.assertIn("DIVCAM", DEFAULT_CORPO_EMAIL)
        self.assertIn("SGP/ANM", DEFAULT_CORPO_EMAIL)
        self.assertTrue(DEFAULT_CORPO_EMAIL.startswith("Prezada(o) {nome_participante},"))
        for marcador in ("{nome_participante}", "{nome_curso}", "{periodo}", "{carga_horaria}"):
            self.assertIn(marcador, DEFAULT_CORPO_EMAIL)

        texto_final = criar_corpo_email(
            nome="João",
            template_corpo=(
                "# ------------------------------------------------------------\n"
                "Olá {nome_participante}, curso {nome_curso} ({periodo}) - {carga_horaria}!"
            ),
            nome_curso="Direito",
            carga_horaria=20,
            data_inicio="14/09/2026",
            data_fim="18/09/2026",
        )
        self.assertEqual(texto_final, "Olá João, curso Direito (14 a 18 de setembro de 2026) - 20 horas!")

        texto_um_dia = criar_corpo_email(
            nome="Maria",
            template_corpo=DEFAULT_CORPO_EMAIL,
            nome_curso="Ética Pública",
            carga_horaria=1,
            data_inicio="14/09/2026",
            data_fim="",
        )
        self.assertIn("Prezada(o) Maria,", texto_um_dia)
        self.assertIn("curso “Ética Pública” (14 de setembro de 2026), com carga horária de 1 hora.", texto_um_dia)

    def test_formatacao_carga_horaria_assunto_e_marcadores_desconhecidos(self):
        self.assertEqual(formatar_carga_horaria(20), "20 horas")
        self.assertEqual(formatar_carga_horaria(1), "1 hora")
        self.assertEqual(formatar_carga_horaria("16,5"), "16.5 horas")
        self.assertEqual(formatar_carga_horaria(""), "")

        assunto = renderizar_assunto_email(
            "Certificado {nome_curso} ({carga_horaria} | {periodo}) - {nome_participante}",
            nome="Carlos",
            config={
                "NOME_DO_CURSO": "Gestão",
                "CARGA_HORARIA": 8,
                "DATA_INICIO": "10/08/2026",
                "DATA_FIM": "12/08/2026",
            },
        )
        self.assertEqual(assunto, "Certificado Gestão (8 horas | 10 a 12 de agosto de 2026) - Carlos")

        self.assertEqual(
            encontrar_marcadores_desconhecidos(
                "Certificado {CURSO} {nome_curso}",
                "Olá {nome}, {nome_cursos} e {CURSO}",
            ),
            ["{CURSO}", "{nome}", "{nome_cursos}"],
        )
        self.assertEqual(
            encontrar_marcadores_desconhecidos(DEFAULT_ASSUNTO_EMAIL, DEFAULT_CORPO_EMAIL),
            [],
        )

    def test_juntar_pdfs_separado(self):
        pasta_pdf = self.temp_dir / "pdfs"
        pasta_pdf.mkdir()

        # Cria 2 PDFs mínimos válidos com pypdf
        for i in range(1, 3):
            writer = PdfWriter()
            writer.add_blank_page(width=200, height=200)
            with open(pasta_pdf / f"cert_{i}.pdf", "wb") as f:
                writer.write(f)

        saida_junto = self.temp_dir / "juntos" / "todos.pdf"
        res = juntar_certificados_pdf(pasta_pdf, saida_junto)
        self.assertTrue(res.exists())
        self.assertGreater(res.stat().st_size, 0)

    def test_juntar_pdfs_com_caracteres_especiais(self):
        pasta_pdf = self.temp_dir / "pdfs_esp"
        pasta_pdf.mkdir()

        for i in range(1, 3):
            writer = PdfWriter()
            writer.add_blank_page(width=200, height=200)
            with open(pasta_pdf / f"cert_{i}.pdf", "wb") as f:
                writer.write(f)

        saida_invalida = self.temp_dir / "juntos_esp" / "certificados_Ambientação: Transparência: Corregedoria.pdf"
        res = juntar_certificados_pdf(pasta_pdf, saida_invalida)
        self.assertTrue(res.exists())
        self.assertEqual(res.name, "certificados_Ambientação - Transparência - Corregedoria.pdf")

    def test_carregar_relatorio_presenca_sucesso_e_abas(self):
        # Arquivo com aba 'Certificação'
        caminho = self.temp_dir / "relatorio_certificacao.xlsx"
        df_dados = pd.DataFrame({
            "Nome": ["Alice Silva", "Bruno Souza"],
            "Apto por CH": ["APTO", "NÃO APTO"],
        })
        with pd.ExcelWriter(caminho) as writer:
            df_dados.to_excel(writer, sheet_name="Certificação", index=False)

        carregado = carregar_relatorio_presenca(caminho)
        self.assertEqual(len(carregado), 2)
        self.assertIn("Apto por CH", carregado.columns)

        # Arquivo com aba legada 'Relatório Geral'
        caminho_legado = self.temp_dir / "relatorio_legado.xlsx"
        with pd.ExcelWriter(caminho_legado) as writer:
            df_dados.to_excel(writer, sheet_name="Relatório Geral", index=False)
        carregado_legado = carregar_relatorio_presenca(caminho_legado)
        self.assertEqual(len(carregado_legado), 2)

        # Arquivo sem a aba nomeada (fallback para a primeira aba)
        caminho_sem_aba = self.temp_dir / "relatorio_sem_aba.xlsx"
        df_dados.to_excel(caminho_sem_aba, sheet_name="OutraAba", index=False)
        carregado_fallback = carregar_relatorio_presenca(caminho_sem_aba)
        self.assertEqual(len(carregado_fallback), 2)

    def test_carregar_relatorio_presenca_colunas_faltantes(self):
        caminho = self.temp_dir / "relatorio_incompleto.xlsx"
        df_incompleto = pd.DataFrame({"Nome": ["Alice"]})
        df_incompleto.to_excel(caminho, index=False)
        with self.assertRaises(ValueError) as ctx:
            carregar_relatorio_presenca(caminho)
        self.assertIn("Apto por CH", str(ctx.exception))

    def test_gerar_todos_certificados_detecta_caminho_excessivo_preventivamente(self):
        from core.certificados import gerar_todos_certificados

        df_aptos = pd.DataFrame([{"Nome": "João da Silva", "Email": "joao@anm.gov.br"}])
        modelo = self.temp_dir / "modelo.pptx"
        modelo.touch()

        # Cria caminhos onde a pasta do PDF é excessivamente longa (> 230 chars ao somar o nome do arquivo)
        pasta_excessiva = self.temp_dir / ("sub_" * 50)
        
        with self.assertRaises(ValueError) as ctx:
            gerar_todos_certificados(
                df_aptos=df_aptos,
                modelo_powerpoint=modelo,
                pasta_ppt=pasta_excessiva / "ppt",
                pasta_pdf=pasta_excessiva / "pdf",
                pasta_logs=pasta_excessiva / "logs",
                config={"NOME_DO_CURSO": "Curso Teste"},
            )

        self.assertIn("ORIENTAÇÃO", str(ctx.exception))
        self.assertIn("C:\\Cursos\\", str(ctx.exception))

    def test_gerar_powerpoint_consolidado_multiplos_slides(self):
        from pptx import Presentation
        from pptx.util import Inches
        from core.certificados import gerar_powerpoint_consolidado

        # 1. Cria modelo com 2 slides (frente e verso)
        caminho_modelo = self.temp_dir / "modelo_teste.pptx"
        prs = Presentation()
        # Slide 1 (Frente)
        slide1 = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box1 = slide1.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box1.text_frame.text = "Certificado de <<NOME>> no curso <<CURSO>>"

        # Slide 2 (Verso / Ementa)
        slide2 = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box2 = slide2.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box2.text_frame.text = "Ementa de <<CURSO>>: Concluinte <<NOME>>"
        prs.save(caminho_modelo)

        # 2. DataFrame de aptos com 2 pessoas
        df_aptos = pd.DataFrame([
            {"Nome": "Alice Silva", "Email": "alice@anm.gov.br"},
            {"Nome": "Bruno Souza", "Email": "bruno@anm.gov.br"},
        ])

        config = {
            "NOME_DO_CURSO": "Segurança de Barragens",
            "CARGA_HORARIA": "20",
        }

        saida_ppt_junto = self.temp_dir / "saida" / "certificados_juntos_ppt" / "todos.pptx"
        res = gerar_powerpoint_consolidado(
            df_aptos=df_aptos,
            modelo_powerpoint=caminho_modelo,
            caminho_ppt_junto=saida_ppt_junto,
            config=config,
        )

        self.assertTrue(res.exists())
        self.assertGreater(res.stat().st_size, 0)

        # 3. Valida a apresentação consolidada gerada
        prs_resultado = Presentation(saida_ppt_junto)
        # 2 participantes x 2 slides = 4 slides
        self.assertEqual(len(prs_resultado.slides), 4)

        # Slide 1: Alice Frente
        texto_s1 = prs_resultado.slides[0].shapes[0].text_frame.text
        self.assertIn("Alice Silva", texto_s1)
        self.assertIn("Segurança de Barragens", texto_s1)

        # Slide 2: Alice Verso
        texto_s2 = prs_resultado.slides[1].shapes[0].text_frame.text
        self.assertIn("Alice Silva", texto_s2)

        # Slide 3: Bruno Frente
        texto_s3 = prs_resultado.slides[2].shapes[0].text_frame.text
        self.assertIn("Bruno Souza", texto_s3)
        self.assertIn("Segurança de Barragens", texto_s3)

        # Slide 4: Bruno Verso
        texto_s4 = prs_resultado.slides[3].shapes[0].text_frame.text
        self.assertIn("Bruno Souza", texto_s4)

    def test_gerar_todos_certificados_e2e_sem_ppt_individual(self):
        from pptx import Presentation
        from pptx.util import Inches
        from core.certificados import gerar_todos_certificados

        # Cria modelo com 1 slide
        caminho_modelo = self.temp_dir / "modelo_e2e.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        tx_box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        tx_box.text_frame.text = "Certificado de <<NOME>> - <<CURSO>>"
        prs.save(caminho_modelo)

        df_aptos = pd.DataFrame([
            {"Nome": "Carla Dias", "Email": "carla@anm.gov.br"},
            {"Nome": "Daniel Lima", "Email": "daniel@anm.gov.br"},
        ])

        pasta_pdf = self.temp_dir / "saida" / "certificados_pdf"
        pasta_logs = self.temp_dir / "saida" / "logs"
        pasta_ppt = self.temp_dir / "saida" / "certificados_ppt"
        saida_ppt_junto = self.temp_dir / "saida" / "certificados_juntos_ppt" / "todos.pptx"

        config = {"NOME_DO_CURSO": "Fiscalização de Minas"}

        df_res = gerar_todos_certificados(
            df_aptos=df_aptos,
            modelo_powerpoint=caminho_modelo,
            pasta_ppt=pasta_ppt,
            pasta_pdf=pasta_pdf,
            pasta_logs=pasta_logs,
            config=config,
            caminho_ppt_junto=saida_ppt_junto,
            salvar_ppt_individual=False,
        )

        self.assertEqual(len(df_res), 2)

        # 1. Verifica que os PDFs individuais foram gerados com o prefixo compacto CERT_
        self.assertTrue((pasta_pdf / "CERT_CARLA_DIAS.pdf").exists())
        self.assertTrue((pasta_pdf / "CERT_DANIEL_LIMA.pdf").exists())

        # 2. Verifica que NÃO foram criados arquivos PPT individuais
        if pasta_ppt.exists():
            ppts_individuais = list(pasta_ppt.glob("*.pptx"))
            self.assertEqual(len(ppts_individuais), 0)

        # 3. Verifica que o PowerPoint consolidado foi gerado com os 2 participantes
        self.assertTrue(saida_ppt_junto.exists())
        prs_resultado = Presentation(saida_ppt_junto)
        self.assertEqual(len(prs_resultado.slides), 2)
        self.assertIn("Carla Dias", prs_resultado.slides[0].shapes[0].text_frame.text)
        self.assertIn("Daniel Lima", prs_resultado.slides[1].shapes[0].text_frame.text)

    def test_import_core_emails_e_simbolos(self):
        import core.emails as core_emails
        self.assertTrue(hasattr(core_emails, "enviar_email_teste"))
        self.assertTrue(callable(core_emails.enviar_email_teste))
        self.assertTrue(hasattr(core_emails, "enviar_todos_emails"))
        self.assertTrue(callable(core_emails.enviar_todos_emails))
        self.assertTrue(hasattr(core_emails, "localizar_certificado_pdf"))
        self.assertTrue(callable(core_emails.localizar_certificado_pdf))

    def test_localizar_certificado_pdf_padrao_cert(self):
        from core.emails import localizar_certificado_pdf
        pasta_pdf = self.temp_dir / "teste_localizar"
        pasta_pdf.mkdir()

        (pasta_pdf / "CERT_MARCOS_SOUZA.pdf").write_text("pdf novo")
        res_novo = localizar_certificado_pdf(pasta_pdf, "Marcos Souza")
        self.assertEqual(res_novo.name, "CERT_MARCOS_SOUZA.pdf")

        # Não faz mais fallback para prefixo legado CERTIFICADO_
        (pasta_pdf / "CERTIFICADO_BEATRIZ_LIMA.pdf").write_text("pdf legado")
        res_sem_legado = localizar_certificado_pdf(pasta_pdf, "Beatriz Lima")
        self.assertEqual(res_sem_legado.name, "CERT_BEATRIZ_LIMA.pdf")

    def test_ausencia_de_core_ui_e_callbacks_certificados_emails(self):
        import threading
        import core.emails as email_mod

        # 1. Garante que core/ui.py foi removido e nenhum módulo core/ o referencia
        self.assertFalse((diretorio_raiz / "core" / "ui.py").exists())
        for py_arq in (diretorio_raiz / "core").rglob("*.py"):
            conteudo = py_arq.read_text(encoding="utf-8")
            self.assertNotIn("core.ui", conteudo)
            self.assertNotIn("seguro_print", conteudo)

        # 2. Testa callbacks e cancelamento em gerar_todos_certificados (mock PowerPoint)
        pasta_pdf = self.temp_dir / "cert_cancel_pdf"
        pasta_logs = self.temp_dir / "cert_cancel_logs"
        modelo = self.temp_dir / "modelo_cancel.pptx"
        modelo.write_text("dummy")

        df_aptos = pd.DataFrame([
            {"Nome": "Ana Silva", "Email": "ana@anm.gov.br"},
            {"Nome": "Bruno Souza", "Email": "bruno@anm.gov.br"},
        ])

        ev_cancel = threading.Event()
        logs_cert = []
        progs_cert = []

        def fake_gerar_pdf(linha, **kwargs):
            out = kwargs["pasta_pdf"] / f"CERT_{nome_seguro_arquivo(linha['Nome'])}.pdf"
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text("pdf")
            ev_cancel.set()  # Cancela logo após o 1º certificado
            return out

        fake_ppt = MagicMock(Visible=0, DisplayAlerts=2)
        fake_ppt.Presentations.Count = 0
        with patch.object(cert_mod, "listar_processos_em_execucao", return_value={"python.exe"}), \
             patch.object(cert_mod.win32, "Dispatch", return_value=fake_ppt), \
             patch.object(cert_mod, "gerar_pdf_pessoa", side_effect=fake_gerar_pdf):
            df_res = cert_mod.gerar_todos_certificados(
                df_aptos=df_aptos,
                modelo_powerpoint=modelo,
                pasta_ppt=None,
                pasta_pdf=pasta_pdf,
                pasta_logs=pasta_logs,
                config={"NOME_DO_CURSO": "Teste"},
                on_log=lambda n, m: logs_cert.append((n, m)),
                on_progress=lambda a, t, d: progs_cert.append((a, t, d)),
                cancel_event=ev_cancel,
            )

        self.assertEqual(len(df_res), 1)
        self.assertTrue(any(n == "aviso" and "cancelada" in m.lower() for n, m in logs_cert))
        fake_ppt.Quit.assert_called_once()

        # 3. Testa callbacks e cancelamento em juntar_certificados_pdf
        writer = PdfWriter()
        writer.add_blank_page(width=100, height=100)
        with open(pasta_pdf / "CERT_EXTRA.pdf", "wb") as f:
            writer.write(f)
        ev_pdf = threading.Event()
        ev_pdf.set()
        with self.assertRaises(InterruptedError):
            cert_mod.juntar_certificados_pdf(
                pasta_pdf,
                self.temp_dir / "saida_cancel" / "junto.pdf",
                cancel_event=ev_pdf,
            )
        self.assertFalse((self.temp_dir / "saida_cancel" / "junto.pdf").exists())

        # 4. Testa callbacks, on_item_status e cancelamento em enviar_todos_emails (mock Outlook)
        pasta_pdf_em = self.temp_dir / "email_cancel_pdf"
        pasta_logs_em = self.temp_dir / "email_cancel_logs"
        pasta_pdf_em.mkdir()
        (pasta_pdf_em / "CERT_ANA_SILVA.pdf").write_text("pdf")
        (pasta_pdf_em / "CERT_BRUNO_SOUZA.pdf").write_text("pdf")

        ev_email = threading.Event()
        itens_status = []
        logs_em = []
        progs_em = []

        def on_item(reg):
            itens_status.append(reg)
            ev_email.set()  # Cancela logo após o 1º envio

        fake_outlook = MagicMock()
        fake_outlook.CreateItem.return_value = MagicMock()
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            df_env = email_mod.enviar_todos_emails(
                df_aptos=df_aptos,
                pasta_pdf=pasta_pdf_em,
                pasta_logs=pasta_logs_em,
                config={"NOME_DO_CURSO": "Teste", "CORPO_EMAIL": "Olá {nome_participante}"},
                on_log=lambda n, m: logs_em.append((n, m)),
                on_progress=lambda a, t, d: progs_em.append((a, t, d)),
                on_item_status=on_item,
                cancel_event=ev_email,
                intervalo_segundos=0.0,
            )

        self.assertEqual(len(df_env), 1)
        self.assertEqual(len(itens_status), 1)
        self.assertEqual(itens_status[0]["Status"], "ENVIADO")
        self.assertTrue(any(pasta_logs_em.glob("log_envio_*.xlsx")))

    def test_enviar_email_teste_e_todos_renderizam_quatro_marcadores(self):
        from unittest.mock import MagicMock, patch
        import core.emails as email_mod

        pasta_pdf = self.temp_dir / "email_4_tags_pdf"
        pasta_logs = self.temp_dir / "email_4_tags_logs"
        pasta_pdf.mkdir()
        pdf_ana = pasta_pdf / "CERT_ANA_SILVA.pdf"
        pdf_ana.write_text("pdf", encoding="utf-8")

        cfg = {
            "NOME_DO_CURSO": "Fiscalização Ambiental",
            "CARGA_HORARIA": 12,
            "DATA_INICIO": "05/10/2026",
            "DATA_FIM": "07/10/2026",
            "ASSUNTO_EMAIL": "Certificado {nome_curso} - {carga_horaria} ({periodo})",
            "CORPO_EMAIL": "Olá {nome_participante}, curso {nome_curso}, {carga_horaria}, {periodo}.",
        }

        fake_mail_teste = MagicMock()
        fake_outlook = MagicMock()
        fake_outlook.CreateItem.return_value = fake_mail_teste
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            email_mod.enviar_email_teste(
                caminho_pdf=pdf_ana,
                nome="Ana Silva",
                email_destinatario="ana@anm.gov.br",
                config=cfg,
                abrir_no_outlook=True,
            )

        self.assertEqual(
            fake_mail_teste.Subject,
            "Certificado Fiscalização Ambiental - 12 horas (5 a 7 de outubro de 2026)",
        )
        self.assertEqual(
            fake_mail_teste.Body,
            "Olá Ana Silva, curso Fiscalização Ambiental, 12 horas, 5 a 7 de outubro de 2026.",
        )

        fake_mail_lote = MagicMock()
        fake_outlook.CreateItem.return_value = fake_mail_lote
        df_aptos = pd.DataFrame([{"Nome": "Ana Silva", "Email": "ana@anm.gov.br"}])
        with patch.object(email_mod, "conectar_outlook", return_value=fake_outlook):
            df_env = email_mod.enviar_todos_emails(
                df_aptos=df_aptos,
                pasta_pdf=pasta_pdf,
                pasta_logs=pasta_logs,
                config=cfg,
                intervalo_segundos=0.0,
            )

        self.assertEqual(len(df_env), 1)
        self.assertEqual(fake_mail_lote.Subject, fake_mail_teste.Subject)
        self.assertEqual(fake_mail_lote.Body, fake_mail_teste.Body)


if __name__ == "__main__":
    unittest.main()
