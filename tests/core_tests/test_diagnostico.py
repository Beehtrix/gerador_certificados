"""Testes unitários do módulo de diagnóstico de ambiente Office e recursos."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest

import pandas as pd

from tests._fixtures import TempDirTestCase
from core.cursos_repo import definir_modelo_global, definir_servidores_global


class TestDiagnostico(TempDirTestCase):

    def test_abertura_nao_inicia_powerpoint_e_teste_manual_nao_encerra_sessao(self):
        from unittest.mock import patch
        import core.diagnostico as diag

        with (
            patch.object(diag, "_progid_registrado", return_value=True),
            patch.object(diag, "_localizar_executavel_office", return_value=None),
            patch.object(diag, "listar_processos_em_execucao") as processos,
            patch.object(diag, "win32") as com,
            patch.object(diag, "verificar_outlook_classic", return_value=(None, None)) as outlook,
            patch.object(diag, "verificar_recursos_sistema"),
        ):
            # O processo pode aparecer antes de estar disponível para GetActiveObject.
            com.GetActiveObject.side_effect = RuntimeError("inicializando")
            for ativos in (set(), {"powerpnt.exe"}):
                processos.return_value = ativos
                diag.verificar_ambiente_completo(testar_com=True, iniciar_powerpoint=False)
                com.GetActiveObject.assert_not_called()
                com.DispatchEx.assert_not_called()
                outlook.assert_called_with(testar_com=True)

            ppt = com.DispatchEx.return_value
            ppt.Version = "16.0"
            ppt.Visible = -1
            ppt.Presentations.Count = 0
            item = diag.verificar_powerpoint(testar_com=True)
            self.assertEqual(item.nivel, "OK")
            com.DispatchEx.assert_called_once_with("PowerPoint.Application")
            ppt.Quit.assert_not_called()

    def test_diagnostico_powerpoint_estados_e_traducao_com(self):
        from unittest.mock import MagicMock, patch
        import core.diagnostico as diag_mod
        import core.certificados as cert_mod

        # 1. Ausência de PowerPoint Desktop (nem executável nem ProgID)
        with patch.object(diag_mod, "_localizar_executavel_office", return_value=None), \
             patch.object(diag_mod, "_progid_registrado", return_value=False):
            item = diag_mod.verificar_powerpoint(testar_com=False)
        self.assertEqual(item.nivel, "ERRO")
        self.assertIn("powerpoint", item.resumo.lower())
        self.assertIn("desktop", item.orientacao.lower())

        # 2. Tradução de HRESULTs técnicos para português legível
        self.assertIn("não está instalado", diag_mod.traduzir_erro_powerpoint(Exception("(-2147221005, 'Cadeia de classe inválida')")).lower())
        self.assertIn("aguardando resposta", diag_mod.traduzir_erro_powerpoint(Exception("-2147417846 message filter")).lower())

        # 3. Falha ao conectar COM via testar_com=True
        with patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/POWERPNT.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", side_effect=Exception("sem instancia")), \
             patch.object(diag_mod.win32, "Dispatch", side_effect=Exception("-2147221164 Classe não registrada")), \
             patch.object(diag_mod.win32, "DispatchEx", side_effect=Exception("-2147221164 Classe não registrada")):
            item_com = diag_mod.verificar_powerpoint(testar_com=True)
        self.assertEqual(item_com.nivel, "ERRO")
        self.assertIn("desabilitada", item_com.orientacao.lower())

        # 4. _iniciar_powerpoint_com em core/certificados propaga mensagem amigável
        with patch.object(cert_mod.win32, "Dispatch", side_effect=Exception("-2147221005 Invalid class string")):
            with self.assertRaises(RuntimeError) as ctx:
                cert_mod._iniciar_powerpoint_com()
        self.assertIn("não está instalado", str(ctx.exception).lower())

    def test_diagnostico_outlook_automatico_sem_dispatch_ou_quit(self):
        from unittest.mock import MagicMock, patch
        import core.diagnostico as diag_mod

        fake_outlook = MagicMock()
        fake_outlook.Explorers.Count = 0
        ns = fake_outlook.GetNamespace.return_value
        ns.Accounts.Count = 1
        acc = MagicMock()
        acc.SmtpAddress = "ana.silva@anm.gov.br"
        ns.Accounts.Item.return_value = acc
        ns.Offline = False
        ns.ExchangeConnectionMode = 700

        # 1. Checagem leve (testar_com=False) nunca consulta COM/MAPI e não presume login, mesmo com processo aberto
        for procs in (set(), {"olk.exe"}, {"outlook.exe"}, {"outlook.exe", "olk.exe"}):
            with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=("olk.exe" in procs or not procs)), \
                 patch.object(diag_mod, "_listar_processos_em_execucao", return_value=procs), \
                 patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
                 patch.object(diag_mod, "_progid_registrado", return_value=True), \
                 patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
                 patch.object(diag_mod, "win32") as com_mock:
                app_pass, conta_pass = diag_mod.verificar_outlook_classic(testar_com=False)
            self.assertEqual(app_pass.nivel, "OK")
            self.assertEqual(conta_pass.nivel, "AVISO")
            self.assertIn("aguardando", conta_pass.resumo.lower())
            com_mock.GetActiveObject.assert_not_called()
            com_mock.Dispatch.assert_not_called()

        # 2. Diagnóstico automático (iniciar_outlook=False) com Clássico fechado (e Novo Outlook ativo):
        #    não abre executável e não chama GetActiveObject, Dispatch nem Quit
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_fechado, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "win32") as com_fechado:
            app_f, conta_f = diag_mod.verificar_outlook_classic(testar_com=True, iniciar_outlook=False)
        self.assertEqual(app_f.nivel, "OK")
        self.assertEqual(conta_f.nivel, "AVISO")
        self.assertIn("aguardando", conta_f.resumo.lower())
        abrir_fechado.assert_not_called()
        com_fechado.GetActiveObject.assert_not_called()
        com_fechado.Dispatch.assert_not_called()

        # 3. Falha de GetActiveObject (ou Explorers.Count == 0 durante 2FA) com OUTLOOK.EXE já presente no fluxo automático:
        #    exibe estado de espera e NUNCA chama Dispatch, Quit ou GetNamespace("MAPI")
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_ini:
            com_ini.GetActiveObject.side_effect = Exception("MK_E_UNAVAILABLE")
            com_ini.Dispatch.return_value = fake_outlook
            app_ini, conta_ini = diag_mod.verificar_outlook_classic(testar_com=True, iniciar_outlook=False)
        self.assertEqual(app_ini.nivel, "OK")
        self.assertEqual(conta_ini.nivel, "AVISO")
        self.assertIn("aguardando", conta_ini.resumo.lower())
        com_ini.GetActiveObject.assert_called_once_with("Outlook.Application")
        com_ini.Dispatch.assert_not_called()
        fake_outlook.Quit.assert_not_called()

        # 3b. Se GetActiveObject responder com Explorers.Count == 0 (ainda abrindo/2FA), não consulta MAPI
        fake_outlook.GetNamespace.reset_mock()
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_sem_jan:
            com_sem_jan.GetActiveObject.return_value = fake_outlook
            app_sj, conta_sj = diag_mod.verificar_outlook_classic(testar_com=True, iniciar_outlook=False)
        self.assertEqual(app_sj.nivel, "OK")
        self.assertEqual(conta_sj.nivel, "AVISO")
        fake_outlook.GetNamespace.assert_not_called()

        # 4. Sessão existente via GetActiveObject (com janela aberta) e ambos Outlook ativos usa o Clássico
        fake_outlook.Explorers.Count = 1
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe", "olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_ambos:
            com_ambos.GetActiveObject.return_value = fake_outlook
            rel = diag_mod.verificar_ambiente_completo(
                raiz_dados=self.temp_dir,
                testar_com=True,
                iniciar_powerpoint=False,
                iniciar_outlook=False,
            )
        app_ok = rel.obter("outlook")
        conta_ok = rel.obter("conta_outlook")
        self.assertEqual(app_ok.nivel, "OK")
        self.assertEqual(conta_ok.nivel, "OK")
        self.assertIn("ana.silva@anm.gov.br", conta_ok.resumo)
        com_ambos.Dispatch.assert_not_called()
        fake_outlook.Quit.assert_not_called()

        # 5. Sem Outlook Clássico encontrado no computador -> ERRO claro mesmo em checagem leve
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=None), \
             patch.object(diag_mod, "_progid_registrado", return_value=False):
            app_sem, conta_sem = diag_mod.verificar_outlook_classic(testar_com=False)
        self.assertEqual(app_sem.nivel, "ERRO")
        self.assertEqual(conta_sem.nivel, "AVISO")

    def test_diagnostico_outlook_manual_estados_e_preservacao_sessao(self):
        from unittest.mock import MagicMock, patch
        import core.diagnostico as diag_mod
        import core.emails as email_mod

        # 1. Teste manual com Clássico fechado e Novo Outlook ativo orienta alternar sem abrir -Embedding ou olk.exe
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_novo, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_novo:
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "ERRO")
        self.assertIn("novo outlook", app_it.resumo.lower())
        ori_low = app_it.orientacao.lower()
        self.assertIn("1ª opção", ori_low)
        self.assertIn("2ª opção", ori_low)
        self.assertIn("outlook (clássico)", ori_low)
        self.assertEqual(conta_it.nivel, "AVISO")
        abrir_novo.assert_not_called()
        com_novo.Dispatch.assert_not_called()

        # 1b. Teste manual com Clássico fechado e sem Novo Outlook abre o executável normalmente (sem Dispatch/-Embedding)
        #     para permitir que a janela de 2FA apareça sem travar
        exe_outlook = Path("C:/Office/OUTLOOK.EXE")
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office", return_value=True) as abrir_ok, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "win32") as com_abrir:
            app_ab, conta_ab = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_ab.nivel, "OK")
        self.assertEqual(conta_ab.nivel, "AVISO")
        self.assertIn("2fa", conta_ab.resumo.lower())
        abrir_ok.assert_called_once_with(exe_outlook)
        com_abrir.Dispatch.assert_not_called()

        # 2. No teste manual, falha de GetActiveObject com OUTLOOK.EXE já presente e zero janelas NÃO chama Dispatch ou Quit
        fake_outlook_ok = MagicMock()
        fake_outlook_ok.Explorers.Count = 0
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_dup, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", side_effect=Exception("carregando")), \
             patch.object(diag_mod.win32, "Dispatch", return_value=fake_outlook_ok) as disp_mock:
            app_pres, conta_pres = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_pres.nivel, "OK")
        self.assertEqual(conta_pres.nivel, "AVISO")
        self.assertIn("aguardando", conta_pres.resumo.lower())
        abrir_dup.assert_not_called()
        disp_mock.assert_not_called()
        fake_outlook_ok.Quit.assert_not_called()

        # 3. Outlook Clássico ativo (COM) sem conta logada (Accounts.Count == 0)
        fake_outlook_vazio = MagicMock()
        ns_vazio = fake_outlook_vazio.GetNamespace.return_value
        ns_vazio.Accounts.Count = 0
        ns_vazio.Offline = False
        ns_vazio.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_vazio):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "ERRO")
        self.assertIn("nenhuma conta", conta_it.resumo.lower())
        fake_outlook_vazio.Quit.assert_not_called()

        # 4. Outlook Clássico logado, porém em modo Offline
        fake_outlook_off = MagicMock()
        ns_off = fake_outlook_off.GetNamespace.return_value
        ns_off.Accounts.Count = 1
        acc_off = MagicMock()
        acc_off.SmtpAddress = "ana.silva@anm.gov.br"
        ns_off.Accounts.Item.return_value = acc_off
        ns_off.Offline = True
        ns_off.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "ERRO")
        self.assertIn("offline", conta_it.resumo.lower())

        # 5. Outlook Clássico conectado e online (inclusive com ambos Outlook abertos)
        ns_off.Offline = False
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe", "olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
            self.assertEqual(app_it.nivel, "OK")
            self.assertEqual(conta_it.nivel, "OK")
            self.assertIn("ana.silva@anm.gov.br", conta_it.resumo)
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_off)

        # 6. conectar_outlook bloqueia Offline / Accounts==0 / iniciando-2FA / Novo Outlook e preserva rascunho/envio
        ns_ok = fake_outlook_ok.GetNamespace.return_value
        ns_ok.Accounts.Count = 1
        acc_ok = MagicMock()
        acc_ok.SmtpAddress = "auto@anm.gov.br"
        ns_ok.Accounts.Item.return_value = acc_ok
        ns_ok.Offline = False
        ns_ok.ExchangeConnectionMode = 700

        with patch.object(email_mod.win32, "GetActiveObject", side_effect=Exception("2FA em curso")), \
             patch.object(email_mod.win32, "Dispatch") as disp_email, \
             patch.object(diag_mod, "listar_processos_em_execucao", return_value={"outlook.exe"}):
            with self.assertRaises(RuntimeError) as ctx_2fa:
                email_mod.conectar_outlook()
        self.assertIn("2fa", str(ctx_2fa.exception).lower())
        disp_email.assert_not_called()

        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_vazio):
            with self.assertRaises(RuntimeError) as ctx_v:
                email_mod.conectar_outlook()
        self.assertIn("nenhuma conta", str(ctx_v.exception).lower())

        ns_off.Offline = True
        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_off):
            with self.assertRaises(RuntimeError) as ctx_o:
                email_mod.conectar_outlook()
        self.assertIn("offline", str(ctx_o.exception).lower())

        with patch.object(email_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(email_mod.win32, "Dispatch", return_value=fake_outlook_ok), \
             patch.object(diag_mod, "novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "listar_processos_em_execucao", return_value=set()):
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_ok)

        with patch.object(email_mod.win32, "GetActiveObject", side_effect=Exception("fechado")), \
             patch.object(email_mod.win32, "Dispatch", side_effect=Exception("falha COM")), \
             patch.object(diag_mod, "novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "listar_processos_em_execucao", return_value=set()):
            with self.assertRaises(RuntimeError) as ctx_n:
                email_mod.conectar_outlook()
        msg_n = str(ctx_n.exception).lower()
        self.assertIn("novo outlook", msg_n)
        self.assertLess(msg_n.index("1ª opção"), msg_n.index("2ª opção"))
        self.assertLess(msg_n.index("outlook (clássico)"), msg_n.index("desligue a chave 'novo outlook'"))

        # Compatibilidade com MagicMock puro sem campos tipados em testes legados
        fake_outlook_legado = MagicMock()
        with patch.object(email_mod.win32, "GetActiveObject", return_value=fake_outlook_legado):
            self.assertIs(email_mod.conectar_outlook(), fake_outlook_legado)

    def test_diagnostico_recursos_e_arquivos_temporarios_office(self):
        from pptx import Presentation
        import core.diagnostico as diag_mod

        raiz = self.temp_dir / "dados"
        curso = raiz / "cursos" / "c_2026_001"
        staging = self.temp_dir / "staging_rec"
        staging.mkdir(parents=True, exist_ok=True)
        curso.mkdir(parents=True, exist_ok=True)

        arq_serv = staging / "serv.xlsx"
        pd.DataFrame({"NOME SERVIDOR": ["ANA"], "UORG": ["SGP"], "EMAIL": ["ana@anm.gov.br"]}).to_excel(arq_serv, index=False)
        arq_mod = staging / "mod.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        prs.save(arq_mod)
        definir_servidores_global(arq_serv, raiz=raiz)
        definir_modelo_global(arq_mod, raiz=raiz)

        (curso / "~$modelo_certificado.pptx").write_text("lock")
        item_aviso_ppt = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_aviso_ppt.nivel, "AVISO")
        self.assertIn("~$modelo_certificado.pptx", item_aviso_ppt.resumo)
        self.assertIn("powerpoint", item_aviso_ppt.resumo.lower())
        self.assertNotIn("cadastre os recursos globais", item_aviso_ppt.orientacao.lower())
        (curso / "~$modelo_certificado.pptx").unlink()

        (curso / "~$relatorio_presenca.xlsx").write_text("lock")
        item_aviso_xls = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_aviso_xls.nivel, "AVISO")
        self.assertIn("planilha excel", item_aviso_xls.resumo.lower())
        self.assertNotIn("powerpoint", item_aviso_xls.resumo.lower())
        self.assertIn("reverificar arquivos", item_aviso_xls.orientacao.lower())

        (curso / "~$relatorio_presenca.xlsx").unlink()
        item_ok = diag_mod.verificar_recursos_sistema(raiz_dados=raiz, pasta_curso=curso)
        self.assertEqual(item_ok.nivel, "OK")


if __name__ == "__main__":
    unittest.main()
