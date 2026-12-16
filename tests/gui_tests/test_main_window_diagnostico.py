"""Testes de interface para MainWindow, cursos, recursos globais e diagnóstico."""

from pathlib import Path
import sys

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

from tests.gui_tests._gui_fixtures import GuiTestCase

import time
import unittest
from unittest.mock import patch

import pandas as pd
from PySide6.QtWidgets import QApplication

from gui.main_window import MainWindow


class TestMainWindowDiagnostico(GuiTestCase):

    def test_main_window_cursos_e_recursos_globais(self):
        raiz = self.temp_dir / "raiz_anm"
        staging = self.temp_dir / "staging"
        staging.mkdir()

        janela = MainWindow(raiz_dados=raiz)
        self.assertIn("ANM", janela.windowTitle())
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_vazia)

        # Cadastra recursos globais via handlers da janela
        arq_serv = staging / "Servidores_2026.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ALICE"], "UORG": ["SGP"]}).to_excel(arq_serv, index=False)
        janela._ao_definir_servidores_global([str(arq_serv)])
        self.assertEqual(janela.drop_servidores.property("state"), "loaded")

        from pptx import Presentation
        arq_mod = staging / "Modelo_ANM.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(arq_mod)
        janela._ao_definir_modelo_global([str(arq_mod)])
        self.assertEqual(janela.drop_modelo.property("state"), "loaded")

        # Cria dois cursos e testa seleção, filtro e 5 abas
        id1 = janela.acao_novo_curso("Curso Segurança de Barragens")
        id2 = janela.acao_novo_curso("Curso Gestão SGP")
        self.assertIsNotNone(id1)
        self.assertIsNotNone(id2)
        self.assertEqual(janela.stack_conteudo.currentWidget(), janela.pagina_curso)
        self.assertEqual(janela.tabs.count(), 5)
        self.assertEqual(janela.curso_atual_id, id2)

        # Filtro na sidebar
        janela.txt_busca_curso.setText("Barragens")
        self.assertEqual(janela.lista_cursos.count(), 1)
        janela.txt_busca_curso.setText("")
        self.assertEqual(janela.lista_cursos.count(), 2)

        # Exclui curso selecionado
        self.assertTrue(janela.acao_excluir_curso(confirmar=False))
        self.assertEqual(janela.lista_cursos.count(), 1)

        janela.close()

    def test_integracao_borda_troca_abas_exclusao_ultimo_curso_e_relatorio_desatualizado(self):
        from pptx import Presentation
        from PySide6.QtWidgets import QMessageBox
        from core.app_paths import obter_caminho_app_config
        from core.config import carregar_app_config
        from core.cursos_repo import extrair_metadados_resumo_presenca, obter_curso

        raiz = self.temp_dir / "raiz_bordas"
        staging = self.temp_dir / "staging_bordas"
        staging.mkdir()

        # 1. CSV curto com início/término no mesmo minuto (08:00) não gera janela inválida (fim <= ini)
        arq_curto = staging / "dia_1_curto.csv"
        arq_curto.write_text(
            "1. Resumo\n"
            "Hora de início\t8/10/26, 8:00:00 AM\n"
            "Hora de término\t8/10/26, 8:00:00 AM\n"
            "Duração da reunião\t0s\n"
            "Tempo médio de participação\t1h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n"
            "Alice Silva\talice@anm.gov.br\t1h 0m 0s\n",
            encoding="utf-16",
        )
        meta_curta = extrair_metadados_resumo_presenca(arq_curto)
        self.assertEqual(meta_curta.horario_inicio, "08:00")
        self.assertEqual(meta_curta.horario_fim, "")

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

        janela = MainWindow(raiz_dados=raiz)
        janela._ao_definir_servidores_global([str(arq_serv)])
        janela._ao_definir_modelo_global([str(arq_mod)])
        id_curso = janela.acao_novo_curso("Curso Bordas")
        janela.tab_arquivos._ao_importar_convidados([str(arq_conv)])
        janela.tab_arquivos._ao_importar_presencas([str(arq_curto)])

        # 2. Editar Aba 2 e trocar direto para Aba 3 salva automaticamente sem perder alterações
        janela.tabs.setCurrentIndex(1)
        janela.tab_config.spin_custo_total.setValue(3200.0)
        self.assertTrue(janela.tab_config.tem_alteracoes_nao_salvas())
        janela.tabs.setCurrentIndex(2)
        _, cfg_auto = obter_curso(id_curso, raiz=raiz)
        self.assertEqual(cfg_auto.custo_total_em_reais, 3200.0)

        with patch.object(QMessageBox, "critical", side_effect=lambda _p, t, m: self.fail(f"CRIT: {t}: {m}")):
            janela.tab_relatorio.acao_gerar_relatorio()
            self._aguardar_worker(janela)

        # 3. Adicionar nova lista após relatório alerta relatório desatualizado e bloqueia justificativa antiga
        arq_d2 = staging / "dia_2.csv"
        arq_d2.write_text(
            "1. Resumo\n"
            "Hora de início\t8/11/26, 8:00:00 AM\n"
            "Hora de término\t8/11/26, 12:00:00 PM\n"
            "Duração da reunião\t4h 0m 0s\n"
            "Tempo médio de participação\t4h 0m 0s\n"
            "2. Participantes\n"
            "Nome\tEmail\tDuração da Reunião\n",
            encoding="utf-16",
        )
        janela.tab_arquivos._ao_importar_presencas([str(arq_d2)])
        self.assertIn("Listas alteradas", janela.tab_relatorio.lbl_resumo.text())

        with patch.object(QMessageBox, "warning") as mock_warn:
            janela.tab_relatorio._ao_duplo_clique_celula(0, 2)
            mock_warn.assert_called_once()
            self.assertIn("desatualizado", mock_warn.call_args[0][1].lower())

        # 4. Excluir único curso limpa último ID persistido e referências das abas
        self.assertTrue(janela.acao_excluir_curso(confirmar=False))
        self.assertEqual(carregar_app_config(obter_caminho_app_config(raiz)).ultimo_curso_id, "")
        self.assertIsNone(janela.tab_relatorio._pasta_curso)
        self.assertIsNone(janela.tab_emails._pasta_curso)

        janela.close()

    def test_diagnostico_header_modal_e_bloqueios_abas_4_e_5(self):
        from PySide6.QtWidgets import QMessageBox
        from pptx import Presentation
        import core.diagnostico as diag_mod
        from core.cursos_repo import definir_modelo_global, obter_pasta_saida_curso
        from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente

        raiz = self.temp_dir / "dados_diag"
        staging = self.temp_dir / "staging_diag"
        staging.mkdir(parents=True, exist_ok=True)

        relatorio_erro = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico(
                    chave="powerpoint",
                    nome="Microsoft PowerPoint",
                    nivel="ERRO",
                    resumo="Microsoft PowerPoint Desktop não encontrado.",
                    orientacao="Instale o Microsoft PowerPoint Desktop.",
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="outlook",
                    nome="Microsoft Outlook Clássico",
                    nivel="ERRO",
                    resumo="O 'Novo Outlook' está ativo.",
                    orientacao=diag_mod.ORIENTACAO_ALTERNAR_OUTLOOK_CLASSICO,
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="conta_outlook",
                    nome="Conta / Login do Outlook",
                    nivel="ERRO",
                    resumo="Conta em modo Offline.",
                    orientacao="Desative 'Trabalhar Offline'.",
                ),
                diag_mod.StatusItemDiagnostico(
                    chave="recursos",
                    nome="Arquivos e Permissões",
                    nivel="OK",
                    resumo="Pasta gravável.",
                ),
            ],
            executado_em="30/11/2026 12:00:00",
            modo_completo=False,
        )

        relatorio_ok = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint ativo."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook Clássico ativo."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "OK",
                    "Conectado e logado como: servidor@anm.gov.br",
                    detalhes={"contas": ["servidor@anm.gov.br"]},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Arquivos e Permissões", "OK", "Pasta gravável."),
            ],
            executado_em="30/11/2026 12:01:00",
            modo_completo=True,
        )

        with patch("gui.main_window.verificar_ambiente_completo", return_value=relatorio_erro):
            janela = MainWindow(raiz_dados=raiz)
            janela.show()
            QApplication.processEvents()

            # Cria curso mínimo + modelo global + participante apto simulado para acionar Abas 4 e 5
            arq_mod = staging / "modelo.pptx"
            prs = Presentation()
            prs.slides.add_slide(prs.slide_layouts[6])
            prs.save(arq_mod)
            definir_modelo_global(arq_mod, raiz=raiz)
            janela._atualizar_recursos_globais()

            from core.config import carregar_curso_json, salvar_curso_json
            janela.acao_novo_curso("Curso Diagnostico")
            cfg_diag = carregar_curso_json(janela.curso_atual_pasta / "curso.json")
            cfg_diag.carga_horaria = 10.0
            cfg_diag.data_inicio = "01/10/2026"
            cfg_diag.data_fim = "02/10/2026"
            cfg_diag.data_emissao = "05/10/2026"
            salvar_curso_json(janela.curso_atual_pasta / "curso.json", cfg_diag)
            janela.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
            QApplication.processEvents()

            # 1. Header pill e banners sincronizados em estado ERRO
            self.assertEqual(janela.btn_status_ambiente.property("nivel"), "ERRO")
            self.assertIn("bloqueio", janela.btn_status_ambiente.text().lower())
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "ERRO")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_testar.text(), "Testar PowerPoint")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_detalhes.text(), "Como Resolver")
            self.assertIn("PowerPoint", janela.tab_certificados.banner_diagnostico.lbl_titulo.text())
            self.assertFalse(janela.tab_certificados.banner_diagnostico.lbl_orientacao.isHidden())
            self.assertEqual(janela.tab_emails.banner_diagnostico.nivel_atual, "ERRO")
            self.assertEqual(janela.tab_emails.banner_diagnostico.btn_testar.text(), "Testar Conexão Outlook")
            self.assertIn("Novo Outlook", janela.tab_emails.banner_diagnostico.lbl_titulo.text())
            janela.tabs.setCurrentIndex(3)
            QApplication.processEvents()
            self.assertTrue(janela.tab_certificados.banner_diagnostico.lbl_orientacao.isVisible())

            # 2. Pre-flight bloqueia emissão na Aba 4 sem iniciar worker quebrado
            df_aptos = pd.DataFrame([
                {"Nome": "ALICE SILVA", "UORG": "SGP", "Email": "alice@anm.gov.br", "Apto_Certificado": True}
            ])
            janela.tab_certificados._df_relatorio = df_aptos
            janela.tab_certificados._df_aptos = df_aptos

            with patch("gui.tabs.tab_certificados.verificar_powerpoint", return_value=relatorio_erro.obter("powerpoint")), \
                 patch("gui.tabs.tab_certificados.verificar_recursos_sistema", return_value=relatorio_erro.obter("recursos")), \
                 patch.object(QMessageBox, "warning") as mock_warn_ppt:
                janela.tab_certificados.acao_executar()
                mock_warn_ppt.assert_called_once()
                self.assertIn("PowerPoint", mock_warn_ppt.call_args[0][2])
            self.assertIsNone(janela._worker_ativo)

            # 3. Falha na conexão automática do Outlook durante o worker exibe orientação legível em PT-BR
            import core.emails as email_mod
            pasta_pdf = obter_pasta_saida_curso(janela.curso_atual_pasta) / "certificados_pdf"
            pasta_pdf.mkdir(parents=True, exist_ok=True)
            (pasta_pdf / "CERT_ALICE_SILVA.pdf").write_text("pdf")
            janela.tab_emails._df_aptos = df_aptos
            janela.tab_emails.cmb_participante_teste.clear()
            janela.tab_emails.cmb_participante_teste.addItem(
                "ALICE SILVA <alice@anm.gov.br>",
                {"nome": "ALICE SILVA", "email": "alice@anm.gov.br"},
            )

            with patch.object(
                email_mod,
                "conectar_outlook",
                side_effect=RuntimeError("Não foi possível conectar automaticamente porque o 'Novo Outlook' está ativo."),
            ), patch.object(QMessageBox, "critical") as mock_crit_out:
                janela.tab_emails.acao_teste_outlook()
                self._aguardar_worker(janela)
                mock_crit_out.assert_called_once()
                self.assertIn("Novo Outlook", mock_crit_out.call_args[0][2])
            self.assertIsNone(janela._worker_ativo)

            # 4. Modal de Diagnóstico: renderiza cards, executa teste COM OK e sincroniza toda a janela
            dlg = DialogDiagnosticoAmbiente(
                relatorio_erro,
                raiz_dados_getter=lambda: janela.raiz_dados,
                pasta_curso_getter=lambda: janela.curso_atual_pasta,
                parent=janela,
            )
            dlg.relatorio_atualizado.connect(janela._aplicar_relatorio_ambiente)
            dlg.show()
            QApplication.processEvents()

            self.assertIn("bloqueio", dlg.lbl_resumo_geral.text().lower())
            dlg.acao_copiar()
            self.assertIn("Novo Outlook", QApplication.clipboard().text())

            with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", return_value=relatorio_ok):
                dlg.executar_teste_com()
                prazo = time.monotonic() + 5.0
                while dlg._worker_com is not None and time.monotonic() < prazo:
                    QApplication.processEvents()
                    time.sleep(0.02)
                QApplication.processEvents()

            self.assertEqual(dlg.lbl_badge_geral.text(), "OK")
            self.assertEqual(janela.btn_status_ambiente.property("nivel"), "OK")
            self.assertEqual(janela.btn_status_ambiente.text(), "Ambiente: OK")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "OK")
            self.assertTrue(janela.tab_certificados.banner_diagnostico.isHidden())
            self.assertEqual(janela.tab_emails.banner_diagnostico.nivel_atual, "OK")
            self.assertTrue(janela.tab_emails.banner_diagnostico.isHidden())

            # 5. Semântica consistente quando apenas uma planilha Excel está aberta
            relatorio_excel_aberto = diag_mod.RelatorioDiagnosticoAmbiente(
                itens=[
                    diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint pronto."),
                    diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook pronto."),
                    diag_mod.StatusItemDiagnostico("conta_outlook", "Conta / Login do Outlook", "OK", "Conectado."),
                    diag_mod.StatusItemDiagnostico(
                        "recursos",
                        "Recursos Globais e Pastas",
                        "AVISO",
                        "Planilha Excel aberta detectada (~$relatorio.xlsx). Feche-a antes de continuar.",
                        orientacao="Salve e feche a planilha aberta no Excel e clique em 'Reverificar Arquivos'.",
                        detalhes={"temporarios": ["~$relatorio.xlsx"]},
                    ),
                ],
                executado_em="30/11/2026 12:55:00",
                modo_completo=False,
            )
            janela._aplicar_relatorio_ambiente(relatorio_excel_aberto)
            self.assertEqual(janela.tab_certificados.banner_diagnostico.nivel_atual, "AVISO")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_testar.text(), "Reverificar Arquivos")
            self.assertEqual(janela.tab_certificados.banner_diagnostico.btn_detalhes.text(), "Ver Detalhes")
            self.assertFalse(janela.tab_certificados.banner_diagnostico._proximo_testar_com)
            with patch.object(janela, "executar_diagnostico_ambiente") as mock_diag_leve:
                janela.tab_certificados.banner_diagnostico.btn_testar.click()
                mock_diag_leve.assert_called_once_with(testar_com=False, assincrono=False)

            dlg.close()

        janela.close()

        # 6. Abertura interativa (auto_verificar_com=True) executa checagem COM automática silenciosa sem travar UI
        chamadas_auto = []

        def _fake_check(
            raiz_dados=None,
            pasta_curso=None,
            testar_com=False,
            iniciar_powerpoint=True,
            iniciar_outlook=True,
        ):
            chamadas_auto.append((testar_com, iniciar_powerpoint, iniciar_outlook))
            if testar_com and (iniciar_powerpoint or iniciar_outlook):
                return relatorio_erro
            return relatorio_ok if testar_com else relatorio_excel_aberto

        with patch("gui.main_window.verificar_ambiente_completo", side_effect=_fake_check):
            janela_auto = MainWindow(raiz_dados=raiz, auto_verificar_com=True)
            prazo_auto = time.monotonic() + 3.0
            while (
                (janela_auto.relatorio_ambiente is None or not janela_auto.relatorio_ambiente.modo_completo)
                and time.monotonic() < prazo_auto
            ):
                QApplication.processEvents()
                time.sleep(0.02)
            QApplication.processEvents()

            self.assertIsNotNone(janela_auto.relatorio_ambiente)
            self.assertTrue(janela_auto.relatorio_ambiente.modo_completo)
            self.assertIn((False, True, True), chamadas_auto)
            self.assertIn((True, False, False), chamadas_auto)
            self.assertEqual(janela_auto.btn_status_ambiente.text(), "Ambiente: OK")
            self.assertIn("servidor@anm.gov.br", janela_auto.relatorio_ambiente.obter("conta_outlook").resumo)

            # Trocar de aba preserva o resultado COM já validado e só atualiza recursos locais
            with patch("gui.main_window.verificar_recursos_sistema", return_value=relatorio_ok.obter("recursos")):
                janela_auto.executar_diagnostico_ambiente(testar_com=False, assincrono=False)
            self.assertTrue(janela_auto.relatorio_ambiente.modo_completo)
            self.assertIn("servidor@anm.gov.br", janela_auto.relatorio_ambiente.obter("conta_outlook").resumo)
            janela_auto.close()

    def test_monitor_outlook_fechado_iniciando_conectado_fechado_sem_cliques(self):
        import core.diagnostico as diag_mod

        raiz = self.temp_dir / "dados_monitor"

        def _mk_rel(
            resumo_app: str,
            nivel_conta: str,
            resumo_conta: str,
            modo_completo: bool,
            *,
            detalhes_app=None,
            detalhes_conta=None,
        ):
            return diag_mod.RelatorioDiagnosticoAmbiente(
                itens=[
                    diag_mod.StatusItemDiagnostico(
                        "powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint instalado."
                    ),
                    diag_mod.StatusItemDiagnostico(
                        "outlook",
                        "Microsoft Outlook Clássico",
                        "OK",
                        resumo_app,
                        detalhes=dict(detalhes_app or {}),
                    ),
                    diag_mod.StatusItemDiagnostico(
                        "conta_outlook",
                        "Conta / Login do Outlook",
                        nivel_conta,
                        resumo_conta,
                        detalhes=dict(detalhes_conta or {}),
                    ),
                    diag_mod.StatusItemDiagnostico(
                        "recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."
                    ),
                ],
                modo_completo=modo_completo,
            )

        rel_fechado = _mk_rel(
            "Microsoft Outlook Clássico instalado (fechado no momento).",
            "AVISO",
            "Aguardando o Outlook Clássico para verificar a conta.",
            modo_completo=True,
            detalhes_app={"progid_ok": True, "proc_classic": False},
            detalhes_conta={"proc_classic": False, "conta_verificada": False},
        )
        rel_iniciando = _mk_rel(
            "Outlook Clássico iniciando (aguardando sessão COM responder).",
            "AVISO",
            "Aguardando o Outlook Clássico concluir a inicialização para verificar a conta.",
            modo_completo=True,
            detalhes_app={"progid_ok": True, "proc_classic": True, "iniciando": True},
            detalhes_conta={"proc_classic": True, "conta_verificada": False},
        )
        rel_conectado = _mk_rel(
            "Outlook Clássico ativo e respondendo.",
            "OK",
            "Conectado e logado como: servidor@anm.gov.br",
            modo_completo=True,
            detalhes_app={"progid_ok": True, "proc_classic": True},
            detalhes_conta={"contas": ["servidor@anm.gov.br"]},
        )
        rel_reaberto_offline = _mk_rel(
            "Outlook Clássico ativo e respondendo.",
            "ERRO",
            "Conta 'servidor@anm.gov.br' está em modo Offline / Desconectado.",
            modo_completo=True,
            detalhes_app={"progid_ok": True, "proc_classic": True},
            detalhes_conta={"contas": ["servidor@anm.gov.br"], "offline": True},
        )

        estados_bg = iter([rel_fechado, rel_iniciando, rel_conectado, rel_fechado, rel_reaberto_offline])
        chamadas = []
        historico = []

        def _fake_check(
            raiz_dados=None,
            pasta_curso=None,
            testar_com=False,
            iniciar_powerpoint=True,
            iniciar_outlook=True,
        ):
            chamadas.append((testar_com, iniciar_powerpoint, iniciar_outlook))
            if not testar_com:
                return _mk_rel(
                    "Microsoft Outlook Clássico instalado (fechado no momento).",
                    "AVISO",
                    "Aguardando o Outlook Clássico para verificar a conta.",
                    modo_completo=False,
                    detalhes_app={"progid_ok": True, "proc_classic": False},
                    detalhes_conta={"proc_classic": False, "conta_verificada": False},
                )
            self.assertFalse(iniciar_powerpoint)
            self.assertFalse(iniciar_outlook)
            try:
                return next(estados_bg)
            except StopIteration:
                return rel_reaberto_offline

        def _aguardar_estado(janela_alvo, condicao, timeout=3.0):
            prazo = time.monotonic() + timeout
            while time.monotonic() < prazo:
                QApplication.processEvents()
                if condicao():
                    return True
                time.sleep(0.01)
            return condicao()

        with patch("gui.main_window.verificar_ambiente_completo", side_effect=_fake_check):
            janela = MainWindow(raiz_dados=raiz, auto_verificar_com=True)
            janela._diag_controller._intervalo_monitor_ms = 25
            janela._diag_controller.agendar_diagnostico_inicial(10)
            janela.show()

            orig_aplicar = janela._diag_controller.aplicar_relatorio

            def _rastrear(rel, **kw):
                orig_aplicar(rel, **kw)
                app_it = rel.obter("outlook")
                conta = rel.obter("conta_outlook")
                if app_it is not None and conta is not None:
                    historico.append(
                        (
                            rel.modo_completo,
                            conta.nivel,
                            conta.resumo,
                            app_it.resumo,
                            janela.btn_status_ambiente.text(),
                            janela.tab_emails.banner_diagnostico.isHidden(),
                        )
                    )

            janela._diag_controller.aplicar_relatorio = _rastrear

            # Aguarda a sequência até o Outlook fechar após conectado (preservando OK)
            self.assertTrue(
                _aguardar_estado(
                    janela,
                    lambda: any(
                        mc and nv == "OK" and "fechado no momento" in res.lower()
                        for mc, nv, res, _app, _btn, _hid in historico
                    ),
                ),
                f"Sequência até fechamento preservado não completada; histórico={historico}",
            )
            QApplication.processEvents()

            bg_hist = [h for h in historico if h[0]]
            idx_fech_1 = next(i for i, h in enumerate(bg_hist) if h[1] == "AVISO" and "para verificar a conta" in h[2].lower())
            idx_inic = next(i for i, h in enumerate(bg_hist) if h[1] == "AVISO" and "concluir a inicialização" in h[2].lower())
            idx_conc = next(
                i for i, h in enumerate(bg_hist)
                if h[1] == "OK" and "servidor@anm.gov.br" in h[2].lower() and "fechado no momento" not in h[2].lower()
            )
            idx_fech_ok = next(
                i for i, h in enumerate(bg_hist)
                if i > idx_conc and h[1] == "OK" and "servidor@anm.gov.br" in h[2].lower() and "fechado no momento" in h[2].lower()
            )
            self.assertLess(idx_fech_1, idx_inic)
            self.assertLess(idx_inic, idx_conc)
            self.assertLess(idx_conc, idx_fech_ok)
            self.assertIn("fechado no momento", bg_hist[idx_fech_ok][3].lower())
            self.assertEqual(bg_hist[idx_fech_ok][4], "Ambiente: OK")
            self.assertTrue(bg_hist[idx_fech_ok][5])

            # Ao reabrir em modo Offline, o monitor ainda detecta o ERRO e exibe o banner na Aba 5
            self.assertTrue(
                _aguardar_estado(
                    janela,
                    lambda: any(mc and nv == "ERRO" for mc, nv, _res, _app, _btn, _hid in historico),
                ),
                f"Reabertura em Offline não detectada; histórico={historico}",
            )
            QApplication.processEvents()
            self.assertEqual(janela.btn_status_ambiente.property("nivel"), "ERRO")
            self.assertFalse(janela.tab_emails.banner_diagnostico.isHidden())
            self.assertEqual(janela.tab_emails.banner_diagnostico.nivel_atual, "ERRO")
            self.assertTrue(janela.tab_certificados.banner_diagnostico.isHidden())

            janela.close()

    def test_diagnostico_com_resposta_lenta_sem_concorrencia_nem_sobrescrita(self):
        import threading
        import core.diagnostico as diag_mod

        raiz = self.temp_dir / "dados_lento"

        rel_antigo_lento = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint instalado."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Fechado."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook", "Conta / Login do Outlook", "AVISO", "Resposta lenta antiga."
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=True,
        )
        rel_atual_conectado = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint ativo."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook ativo."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "OK",
                    "Conectado e logado como: atual@anm.gov.br",
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=True,
        )

        iniciou_bg = threading.Event()
        liberar_bg = threading.Event()
        estado_conc = {"ativas": 0, "max_ativas": 0, "chamadas_bg": 0}
        lock_conc = threading.Lock()

        def _fake_lento(
            raiz_dados=None,
            pasta_curso=None,
            testar_com=False,
            iniciar_powerpoint=True,
            iniciar_outlook=True,
        ):
            if not testar_com:
                return diag_mod.RelatorioDiagnosticoAmbiente(
                    itens=[
                        diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "OK"),
                        diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "OK"),
                        diag_mod.StatusItemDiagnostico(
                            "conta_outlook", "Conta / Login do Outlook", "AVISO", "Aguardando."
                        ),
                        diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "OK"),
                    ],
                    modo_completo=False,
                )
            with lock_conc:
                estado_conc["ativas"] += 1
                estado_conc["chamadas_bg"] += 1
                estado_conc["max_ativas"] = max(estado_conc["max_ativas"], estado_conc["ativas"])
            iniciou_bg.set()
            liberar_bg.wait(timeout=3.0)
            with lock_conc:
                estado_conc["ativas"] -= 1
            return rel_antigo_lento

        with patch("gui.main_window.verificar_ambiente_completo", side_effect=_fake_lento):
            janela = MainWindow(raiz_dados=raiz, auto_verificar_com=True)
            janela._diag_controller._intervalo_monitor_ms = 500
            janela._diag_controller.agendar_diagnostico_inicial(10)
            janela.show()

            prazo = time.monotonic() + 2.0
            while not iniciou_bg.is_set() and time.monotonic() < prazo:
                QApplication.processEvents()
                time.sleep(0.01)
            self.assertTrue(iniciou_bg.is_set())

            t0 = time.monotonic()
            janela.txt_busca_curso.setText("teste")
            QApplication.processEvents()
            self.assertLess(time.monotonic() - t0, 0.3)
            self.assertEqual(janela.txt_busca_curso.text(), "teste")

            janela._diag_controller._disparar_monitor_outlook()
            QApplication.processEvents()
            self.assertEqual(estado_conc["chamadas_bg"], 1)
            self.assertEqual(estado_conc["max_ativas"], 1)

            janela._aplicar_relatorio_ambiente(rel_atual_conectado)
            self.assertEqual(janela.btn_status_ambiente.text(), "Ambiente: OK")

            liberar_bg.set()
            prazo_fim = time.monotonic() + 2.0
            while janela._diag_controller._bg_em_execucao and time.monotonic() < prazo_fim:
                QApplication.processEvents()
                time.sleep(0.01)
            QApplication.processEvents()

            self.assertEqual(janela.btn_status_ambiente.text(), "Ambiente: OK")
            self.assertIn("atual@anm.gov.br", janela.relatorio_ambiente.obter("conta_outlook").resumo)
            janela.close()

    def test_dialog_atualizar_status_preserva_com_e_banners_isolam_office(self):
        import threading
        import core.diagnostico as diag_mod
        from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente

        raiz = self.temp_dir / "dados_dialog_isolamento"
        rel_conectado = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico(
                    "powerpoint",
                    "Microsoft PowerPoint",
                    "OK",
                    "PowerPoint respondendo normalmente (versão 16.0).",
                    detalhes={"progid_ok": True, "versao": "16.0"},
                ),
                diag_mod.StatusItemDiagnostico(
                    "outlook",
                    "Microsoft Outlook Clássico",
                    "OK",
                    "Outlook Clássico ativo e respondendo.",
                    detalhes={"progid_ok": True, "proc_classic": True},
                ),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "OK",
                    "Conectado e logado como: servidor@anm.gov.br",
                    detalhes={"contas": ["servidor@anm.gov.br"]},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=True,
        )
        rel_leve_aberto = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico(
                    "powerpoint",
                    "Microsoft PowerPoint",
                    "OK",
                    "Microsoft PowerPoint Desktop em execução. Conexão COM ainda não testada.",
                    detalhes={"progid_ok": True, "em_execucao": True},
                ),
                diag_mod.StatusItemDiagnostico(
                    "outlook",
                    "Microsoft Outlook Clássico",
                    "OK",
                    "Microsoft Outlook Clássico em execução.",
                    detalhes={"progid_ok": True, "proc_classic": True},
                ),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "AVISO",
                    "Aguardando o Outlook Clássico para verificar a conta.",
                    detalhes={"proc_classic": True, "conta_verificada": False},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=False,
        )
        rel_leve_fechado = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico(
                    "powerpoint",
                    "Microsoft PowerPoint",
                    "OK",
                    "Microsoft PowerPoint Desktop instalado.",
                    detalhes={"progid_ok": True, "em_execucao": False},
                ),
                diag_mod.StatusItemDiagnostico(
                    "outlook",
                    "Microsoft Outlook Clássico",
                    "OK",
                    "Microsoft Outlook Clássico instalado (fechado no momento).",
                    detalhes={"progid_ok": True, "proc_classic": False},
                ),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "AVISO",
                    "Aguardando o Outlook Clássico para verificar a conta.",
                    detalhes={"proc_classic": False, "conta_verificada": False},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=False,
        )

        # 1. Atualizar Arquivos no modal preserva validações COM (aberto ou fechado após OK), mas reverte ERRO ao fechar
        dlg = DialogDiagnosticoAmbiente(rel_conectado)
        self.assertEqual(dlg.btn_verificar_rapido.text(), "Atualizar Arquivos")
        self.assertEqual(dlg.btn_testar_com.text(), "Testar PowerPoint e Outlook")
        self.assertTrue(bool(dlg.btn_verificar_rapido.toolTip().strip()))
        self.assertTrue(bool(dlg.btn_testar_com.toolTip().strip()))
        with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", return_value=rel_leve_aberto):
            res_aberto = dlg.executar_verificacao_rapida()
        self.assertTrue(res_aberto.modo_completo)
        self.assertEqual(res_aberto.obter("conta_outlook").nivel, "OK")
        self.assertIn("servidor@anm.gov.br", res_aberto.obter("conta_outlook").resumo)
        self.assertIn("versão 16.0", res_aberto.obter("powerpoint").resumo)

        with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", return_value=rel_leve_fechado):
            res_fechado = dlg.executar_verificacao_rapida()
        self.assertEqual(res_fechado.nivel_geral, "OK")
        self.assertEqual(res_fechado.obter("conta_outlook").nivel, "OK")
        self.assertIn("servidor@anm.gov.br", res_fechado.obter("conta_outlook").resumo)
        self.assertIn("fechado no momento", res_fechado.obter("conta_outlook").resumo.lower())
        self.assertIn("fechado no momento", res_fechado.obter("outlook").resumo.lower())

        rel_offline_ant = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                rel_conectado.obter("powerpoint"),
                rel_conectado.obter("outlook"),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "ERRO",
                    "Conta 'servidor@anm.gov.br' está em modo Offline / Desconectado.",
                    detalhes={"contas": ["servidor@anm.gov.br"], "offline": True},
                ),
                rel_conectado.obter("recursos"),
            ],
            modo_completo=True,
        )
        dlg.aplicar_relatorio(rel_offline_ant)
        with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", return_value=rel_leve_fechado):
            res_erro_fechado = dlg.executar_verificacao_rapida()
        self.assertEqual(res_erro_fechado.obter("conta_outlook").nivel, "AVISO")
        dlg.close()

        # 2. Banners das Abas 4 e 5 isolam PowerPoint vs Outlook
        janela = MainWindow(raiz_dados=raiz, auto_verificar_com=False)
        with patch.object(janela, "executar_diagnostico_ambiente") as mock_exec:
            janela.tab_emails.banner_diagnostico.atualizar_de_itens(
                [rel_leve_fechado.obter("outlook"), rel_leve_fechado.obter("conta_outlook")],
                rotulo_padrao_ok="Testar Conexão Outlook",
            )
            janela.tab_emails.banner_diagnostico.btn_testar.click()
            mock_exec.assert_called_once_with(
                testar_com=True,
                assincrono=True,
                iniciar_powerpoint=False,
                iniciar_outlook=True,
            )

            mock_exec.reset_mock()
            janela.tab_certificados.banner_diagnostico.atualizar_de_itens(
                [
                    diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "ERRO", "Falha."),
                    rel_leve_fechado.obter("recursos"),
                ],
                rotulo_padrao_ok="Testar Ambiente",
            )
            janela.tab_certificados.banner_diagnostico.btn_testar.click()
            mock_exec.assert_called_once_with(
                testar_com=True,
                assincrono=True,
                iniciar_powerpoint=True,
                iniciar_outlook=False,
            )

        # 3. teste_com_iniciado no diálogo invalida resposta lenta anterior do monitor silencioso
        janela_corr = MainWindow(raiz_dados=raiz, auto_verificar_com=True)
        iniciou_bg = threading.Event()
        liberar_bg = threading.Event()

        def _fake_corr(
            raiz_dados=None,
            pasta_curso=None,
            testar_com=False,
            iniciar_powerpoint=True,
            iniciar_outlook=True,
        ):
            if not testar_com:
                return rel_leve_fechado
            iniciou_bg.set()
            liberar_bg.wait(timeout=3.0)
            return rel_leve_aberto

        janela_corr._diag_controller._verificar_completo_fn = _fake_corr
        janela_corr._diag_controller._intervalo_monitor_ms = 500
        janela_corr._diag_controller.agendar_diagnostico_inicial(10)

        prazo = time.monotonic() + 2.0
        while not iniciou_bg.is_set() and time.monotonic() < prazo:
            QApplication.processEvents()
            time.sleep(0.01)
        self.assertTrue(iniciou_bg.is_set())

        gen_antes = janela_corr._diag_controller._geracao_diagnostico
        janela_corr._diag_controller._ao_dialog_iniciar_teste_com()
        self.assertGreater(janela_corr._diag_controller._geracao_diagnostico, gen_antes)

        janela_corr._aplicar_relatorio_ambiente(rel_conectado)
        liberar_bg.set()
        prazo_fim = time.monotonic() + 2.0
        while janela_corr._diag_controller._bg_em_execucao and time.monotonic() < prazo_fim:
            QApplication.processEvents()
            time.sleep(0.01)
        QApplication.processEvents()

        self.assertEqual(janela_corr.relatorio_ambiente.obter("conta_outlook").nivel, "OK")
        self.assertIn("servidor@anm.gov.br", janela_corr.relatorio_ambiente.obter("conta_outlook").resumo)
        janela_corr.close()
        janela.close()

    def test_fechar_dialog_durante_teste_com_nao_trava_nem_destroi_qthread(self):
        import threading
        import core.diagnostico as diag_mod
        from gui.widgets.diagnostico_dialog import DialogDiagnosticoAmbiente

        raiz = self.temp_dir / "dados_fechar_mid_com"
        rel_conectado = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint OK (16.0)."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook OK."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook",
                    "Conta / Login do Outlook",
                    "OK",
                    "Conectado e logado como: servidor@anm.gov.br",
                    detalhes={"contas": ["servidor@anm.gov.br"]},
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=True,
        )
        rel_aviso = diag_mod.RelatorioDiagnosticoAmbiente(
            itens=[
                diag_mod.StatusItemDiagnostico("powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint OK."),
                diag_mod.StatusItemDiagnostico("outlook", "Microsoft Outlook Clássico", "OK", "Outlook instalado."),
                diag_mod.StatusItemDiagnostico(
                    "conta_outlook", "Conta / Login do Outlook", "AVISO", "Aguardando verificação."
                ),
                diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
            ],
            modo_completo=False,
        )

        iniciou_modal = threading.Event()
        liberar_modal = threading.Event()

        def _fake_modal_lento(*_args, **_kwargs):
            iniciou_modal.set()
            liberar_modal.wait(timeout=4.0)
            return rel_conectado

        janela = MainWindow(raiz_dados=raiz, auto_verificar_com=False)
        ctrl = janela._diag_controller
        ctrl.aplicar_relatorio(rel_aviso)
        self.assertEqual(janela.btn_status_ambiente.property("nivel"), "AVISO")

        dlg = DialogDiagnosticoAmbiente(
            rel_aviso,
            raiz_dados_getter=ctrl._raiz_dados_getter,
            pasta_curso_getter=ctrl._pasta_curso_getter,
            parent=janela,
            on_relatorio_concluido=ctrl._aplicar_relatorio_se_valido,
            on_teste_com_finalizado=ctrl._ao_dialog_finalizar_teste_com,
            worker_owner=ctrl,
        )
        dlg.relatorio_atualizado.connect(ctrl.aplicar_relatorio)
        dlg.teste_com_iniciado.connect(ctrl._ao_dialog_iniciar_teste_com)
        dlg.teste_com_finalizado.connect(ctrl._ao_dialog_finalizar_teste_com)
        ctrl._dlg_ativo = dlg
        dlg.show()
        QApplication.processEvents()

        with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", side_effect=_fake_modal_lento):
            dlg.executar_teste_com()
            prazo = time.monotonic() + 2.0
            while not iniciou_modal.is_set() and time.monotonic() < prazo:
                QApplication.processEvents()
                time.sleep(0.01)
            self.assertTrue(iniciou_modal.is_set())
            self.assertIsNotNone(ctrl._worker_dialog)
            self.assertTrue(ctrl._worker_dialog.isRunning())

            # Fecha e destrói o diálogo imediatamente enquanto a thread ainda executa
            t0 = time.monotonic()
            dlg.accept()
            ctrl._dlg_ativo = None
            dlg.deleteLater()
            QApplication.processEvents()
            self.assertLess(time.monotonic() - t0, 0.5)

            liberar_modal.set()
            prazo_fim = time.monotonic() + 2.0
            while ctrl._worker_dialog is not None and time.monotonic() < prazo_fim:
                QApplication.processEvents()
                time.sleep(0.01)
            QApplication.processEvents()

        self.assertIsNone(ctrl._worker_dialog)
        self.assertEqual(janela.btn_status_ambiente.text(), "Ambiente: OK")
        self.assertIn("servidor@anm.gov.br", janela.relatorio_ambiente.obter("conta_outlook").resumo)

        # Também fecha janela principal com worker autônomo em curso sem esperar bloqueio ou aviso QThread
        iniciou_solo = threading.Event()
        liberar_solo = threading.Event()

        def _fake_solo(*_args, **_kwargs):
            iniciou_solo.set()
            liberar_solo.wait(timeout=4.0)
            return rel_conectado

        dlg_solo = DialogDiagnosticoAmbiente(rel_aviso)
        dlg_solo.show()
        with patch("gui.widgets.diagnostico_dialog.verificar_ambiente_completo", side_effect=_fake_solo):
            dlg_solo.executar_teste_com()
            prazo_s = time.monotonic() + 2.0
            while not iniciou_solo.is_set() and time.monotonic() < prazo_s:
                QApplication.processEvents()
                time.sleep(0.01)
            self.assertTrue(iniciou_solo.is_set())
            dlg_solo.accept()
            dlg_solo.deleteLater()
            QApplication.processEvents()
            liberar_solo.set()
            time.sleep(0.05)
            QApplication.processEvents()

        janela.close()


if __name__ == "__main__":
    unittest.main()
