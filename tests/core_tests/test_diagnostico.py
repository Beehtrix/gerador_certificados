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

        # 1. Checagem leve (testar_com=False) nunca consulta COM/MAPI e não presume login sem conta no Registro
        for procs in (set(), {"olk.exe"}, {"outlook.exe"}, {"outlook.exe", "olk.exe"}):
            with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=("olk.exe" in procs or not procs)), \
                 patch.object(diag_mod, "_listar_processos_em_execucao", return_value=procs), \
                 patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
                 patch.object(diag_mod, "_abrir_executavel_office") as abrir_pass, \
                 patch.object(diag_mod, "_progid_registrado", return_value=True), \
                 patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
                 patch.object(diag_mod, "_listar_contas_perfil_mapi_outlook", return_value=[]), \
                 patch.object(diag_mod, "win32") as com_mock:
                app_pass, conta_pass = diag_mod.verificar_outlook_classic(testar_com=False)
            self.assertEqual(app_pass.nivel, "OK")
            self.assertEqual(conta_pass.nivel, "AVISO")
            self.assertIn("aguardando", conta_pass.resumo.lower())
            abrir_pass.assert_not_called()
            com_mock.GetActiveObject.assert_not_called()
            com_mock.Dispatch.assert_not_called()

        # 1b. Clássico fechado, sem Novo Outlook ativo, mas com conta no perfil MAPI do Registro:
        #     reconhece automaticamente como OK em checagem leve e automática, sem abrir o Outlook nem tocar COM
        for usar_com in (False, True):
            with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
                 patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
                 patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
                 patch.object(diag_mod, "_abrir_executavel_office") as abrir_reg, \
                 patch.object(diag_mod, "_progid_registrado", return_value=True), \
                 patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
                 patch.object(diag_mod, "_listar_contas_perfil_mapi_outlook", return_value=["ana.silva@anm.gov.br"]), \
                 patch.object(diag_mod, "win32") as com_reg:
                app_reg, conta_reg = diag_mod.verificar_outlook_classic(testar_com=usar_com, iniciar_outlook=False)
            self.assertEqual(app_reg.nivel, "OK")
            self.assertIn("fechado no momento", app_reg.resumo.lower())
            self.assertEqual(conta_reg.nivel, "OK")
            self.assertIn("ana.silva@anm.gov.br", conta_reg.resumo)
            self.assertEqual(conta_reg.detalhes.get("origem"), "registro_mapi")
            self.assertIs(conta_reg.detalhes.get("conta_verificada"), False)
            abrir_reg.assert_not_called()
            com_reg.GetActiveObject.assert_not_called()
            com_reg.Dispatch.assert_not_called()

        # 2. Diagnóstico automático (iniciar_outlook=False) com Clássico fechado e Novo Outlook ativo
        #    mantém AVISO mesmo com conta no Registro e não abre executável nem consulta COM
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_fechado, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_listar_contas_perfil_mapi_outlook", return_value=["ana.silva@anm.gov.br"]), \
             patch.object(diag_mod, "win32") as com_fechado:
            app_f, conta_f = diag_mod.verificar_outlook_classic(testar_com=True, iniciar_outlook=False)
        self.assertEqual(app_f.nivel, "OK")
        self.assertEqual(conta_f.nivel, "AVISO")
        self.assertIn("aguardando", conta_f.resumo.lower())
        abrir_fechado.assert_not_called()
        com_fechado.GetActiveObject.assert_not_called()
        com_fechado.Dispatch.assert_not_called()

        # 2b. Sem conta no Registro e Clássico fechado -> AVISO ("Aguardando...")
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=Path("C:/Office/OUTLOOK.EXE")), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_sem_reg, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_listar_contas_perfil_mapi_outlook", return_value=[]), \
             patch.object(diag_mod, "win32") as com_sem_reg:
            app_sr, conta_sr = diag_mod.verificar_outlook_classic(testar_com=True, iniciar_outlook=False)
        self.assertEqual(app_sr.nivel, "OK")
        self.assertEqual(conta_sr.nivel, "AVISO")
        self.assertIn("aguardando", conta_sr.resumo.lower())
        abrir_sem_reg.assert_not_called()
        com_sem_reg.GetActiveObject.assert_not_called()
        com_sem_reg.Dispatch.assert_not_called()

        # 3. Falha de GetActiveObject com OUTLOOK.EXE já presente no fluxo automático:
        #    exibe estado de espera e NUNCA chama Dispatch ou Quit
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

        exe_outlook = Path("C:/Office/OUTLOOK.EXE")

        # 1. Teste manual com Clássico fechado e Novo Outlook ativo orienta alternar sem abrir -Embedding ou olk.exe
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=True), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"olk.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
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

        # 2. Teste manual com Clássico fechado e conta já autenticada:
        #    executa sonda COM silenciosa (Dispatch + Quit com Explorers.Count==0), sem abrir janela do Outlook
        fake_outlook_ok = MagicMock()
        fake_outlook_ok.Explorers.Count = 0
        ns_ok = fake_outlook_ok.GetNamespace.return_value
        ns_ok.Accounts.Count = 1
        acc_ok = MagicMock()
        acc_ok.SmtpAddress = "auto@anm.gov.br"
        ns_ok.Accounts.Item.return_value = acc_ok
        ns_ok.Offline = False
        ns_ok.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_listar_pids_processo", return_value=set()), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office", return_value=True) as abrir_ok, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_auto:
            com_auto.Dispatch.return_value = fake_outlook_ok
            app_auto, conta_auto = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_auto.nivel, "OK")
        self.assertEqual(app_auto.resumo, "Outlook Clássico respondendo normalmente (fechado no momento).")
        self.assertEqual(conta_auto.nivel, "OK")
        self.assertEqual(conta_auto.resumo, "Conta verificada: auto@anm.gov.br (Outlook fechado no momento).")
        self.assertIs(conta_auto.detalhes.get("conta_verificada"), True)
        abrir_ok.assert_not_called()
        com_auto.Dispatch.assert_called_once_with("Outlook.Application")
        fake_outlook_ok.Quit.assert_called_once()

        # 2a-bis. Sonda COM aguarda encerramento do PID recém-criado após Quit() e limpa sobras se não sair
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(
                 diag_mod,
                 "_listar_pids_processo",
                 side_effect=[{100}, {100, 9876}, {100, 9876}, {100}],
             ), \
             patch.object(diag_mod, "_encerrar_pids") as encerrar_limpo, \
             patch.object(diag_mod, "_esperar_outlook") as esperar_limpo, \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_wait:
            com_wait.Dispatch.return_value = fake_outlook_ok
            app_w, conta_w = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_w.nivel, "OK")
        self.assertEqual(conta_w.nivel, "OK")
        encerrar_limpo.assert_not_called()
        self.assertGreaterEqual(esperar_limpo.call_count, 1)

        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_listar_pids_processo", return_value={9876}), \
             patch.object(
                 diag_mod,
                 "_sondar_outlook_com_silencioso",
                 return_value={
                     "status": "ok",
                     "sessao": {
                         "contas": ["auto@anm.gov.br"],
                         "qtd_contas": 1,
                         "contas_inspecionadas": True,
                         "current_user": "auto@anm.gov.br",
                         "offline": False,
                         "exchange_connection_mode": 700,
                     },
                     "erro": None,
                     "fechou_local": True,
                 },
             ), \
             patch.object(diag_mod, "_encerrar_pids") as encerrar_sobra, \
             patch.object(diag_mod, "_esperar_outlook"), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32"):
            with patch.object(diag_mod, "_listar_pids_processo", side_effect=[set()] + [{9876}] * 25):
                diag_mod.verificar_outlook_classic(testar_com=True)
        encerrar_sobra.assert_called_once_with({9876})

        # 2a-ter. limpar_sonda_outlook_pendente encerra apenas PIDs novos quando há sonda ativa
        import core.diagnostico.outlook as out_mod
        with out_mod._SONDA_LOCK:
            out_mod._SONDA_PIDS_ANTES = {10}
        try:
            with patch.object(diag_mod, "_listar_pids_processo", return_value={10, 222}), \
                 patch.object(diag_mod, "_encerrar_pids") as encerrar_pend:
                diag_mod.limpar_sonda_outlook_pendente()
            encerrar_pend.assert_called_once_with({222})
        finally:
            with out_mod._SONDA_LOCK:
                out_mod._SONDA_PIDS_ANTES = None

        # 2b. Se a sonda COM travar/expirar (2FA), encerra o processo da sonda e abre o Outlook interativamente
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_listar_pids_processo", side_effect=[set(), {4321}]), \
             patch.object(diag_mod, "_encerrar_pids") as encerrar_mock, \
             patch.object(
                 diag_mod,
                 "_sondar_outlook_com_silencioso",
                 return_value={"status": "timeout", "sessao": None, "erro": None, "fechou_local": False},
             ), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office", return_value=True) as abrir_2fa, \
             patch.object(diag_mod, "_esperar_outlook"), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32"):
            app_2fa, conta_2fa = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_2fa.nivel, "OK")
        self.assertEqual(conta_2fa.nivel, "AVISO")
        self.assertIn("2fa", conta_2fa.resumo.lower())
        encerrar_mock.assert_called_once_with({4321})
        abrir_2fa.assert_called_once_with(exe_outlook, minimizado=False)

        # 2b-bis. Se a sonda COM identificar zero contas conectadas, encerra a sonda e abre o Outlook para login
        fake_outlook_sem_conta = MagicMock()
        fake_outlook_sem_conta.Explorers.Count = 0
        ns_sc = fake_outlook_sem_conta.GetNamespace.return_value
        ns_sc.Accounts.Count = 0
        ns_sc.Offline = False
        ns_sc.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value=set()), \
             patch.object(diag_mod, "_listar_pids_processo", return_value=set()), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office", return_value=True) as abrir_conta, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_sc:
            com_sc.Dispatch.return_value = fake_outlook_sem_conta
            app_sc, conta_sc = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_sc.nivel, "OK")
        self.assertEqual(conta_sc.nivel, "ERRO")
        self.assertIn("nenhuma conta", conta_sc.resumo.lower())
        fake_outlook_sem_conta.Quit.assert_called_once()
        abrir_conta.assert_called_once_with(exe_outlook, minimizado=False)

        # 2c. Com OUTLOOK.EXE já presente e terminando de carregar, aguarda e valida sem abrir outro processo ou chamar Quit
        fake_outlook_ok.Explorers.Count = 1
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_dup, \
             patch.object(diag_mod, "_esperar_outlook"), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_inic:
            com_inic.GetActiveObject.side_effect = [Exception("carregando"), fake_outlook_ok]
            app_inic, conta_inic = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_inic.nivel, "OK")
        self.assertEqual(conta_inic.nivel, "OK")
        abrir_dup.assert_not_called()
        com_inic.Dispatch.assert_not_called()

        # 2d. Com OUTLOOK.EXE presente e zero janelas persistindo, retorna AVISO sem Dispatch ou Quit
        fake_outlook_sem_jan = MagicMock()
        fake_outlook_sem_jan.Explorers.Count = 0
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_sj, \
             patch.object(diag_mod, "_esperar_outlook"), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_sj:
            com_sj.GetActiveObject.return_value = fake_outlook_sem_jan
            app_pres, conta_pres = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_pres.nivel, "OK")
        self.assertEqual(conta_pres.nivel, "AVISO")
        self.assertIn("aguardando", conta_pres.resumo.lower())
        abrir_sj.assert_not_called()
        com_sj.Dispatch.assert_not_called()
        fake_outlook_sem_jan.Quit.assert_not_called()

        # 2d-bis. Com OUTLOOK.EXE presente (Explorers.Count == 0), mas MAPI respondendo normalmente,
        #         valida como OK sem chamar Dispatch, Quit nem abrir janela
        fake_outlook_rot_ok = MagicMock()
        fake_outlook_rot_ok.Explorers.Count = 0
        ns_rot_ok = fake_outlook_rot_ok.GetNamespace.return_value
        ns_rot_ok.Accounts.Count = 1
        ns_rot_ok.Accounts.Item.return_value = acc_ok
        ns_rot_ok.Offline = False
        ns_rot_ok.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_rot_ok, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_rot_ok:
            com_rot_ok.GetActiveObject.return_value = fake_outlook_rot_ok
            app_rot, conta_rot = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_rot.nivel, "OK")
        self.assertEqual(app_rot.resumo, "Outlook Clássico respondendo normalmente (fechado no momento).")
        self.assertEqual(conta_rot.nivel, "OK")
        self.assertEqual(conta_rot.resumo, "Conta verificada: auto@anm.gov.br (Outlook fechado no momento).")
        abrir_rot_ok.assert_not_called()
        com_rot_ok.Dispatch.assert_not_called()
        fake_outlook_rot_ok.Quit.assert_not_called()

        # 2e. Se o usuário fechar o Outlook durante a espera manual, encerra antecipadamente como fechado
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(
                 diag_mod,
                 "_listar_processos_em_execucao",
                 side_effect=[{"outlook.exe"}, set()],
             ), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_abrir_executavel_office") as abrir_fech, \
             patch.object(diag_mod, "_esperar_outlook") as esperar_fech, \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod, "win32") as com_fech:
            com_fech.GetActiveObject.side_effect = Exception("fechado")
            app_enc, conta_enc = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_enc.nivel, "OK")
        self.assertIn("fechado no momento", app_enc.resumo.lower())
        self.assertEqual(conta_enc.nivel, "AVISO")
        self.assertFalse(app_enc.detalhes.get("iniciando", False))
        self.assertFalse(app_enc.detalhes.get("aberto_local", False))
        abrir_fech.assert_not_called()
        com_fech.Dispatch.assert_not_called()
        self.assertEqual(esperar_fech.call_count, 1)

        # 2f. _abrir_executavel_office usa SW_SHOWMINNOACTIVE (7) quando minimizado=True e janela normal quando False
        import subprocess
        import core.diagnostico.windows_utils as wu_mod
        with patch.object(wu_mod.sys, "platform", "win32"), \
             patch.object(wu_mod.subprocess, "Popen") as popen_mock:
            ok_abrir = diag_mod._abrir_executavel_office(exe_outlook)
            ok_abrir_visivel = diag_mod._abrir_executavel_office(exe_outlook, minimizado=False)
        self.assertTrue(ok_abrir)
        self.assertTrue(ok_abrir_visivel)
        self.assertEqual(popen_mock.call_count, 2)
        si_usado = popen_mock.call_args_list[0].kwargs.get("startupinfo")
        self.assertIsNotNone(si_usado)
        self.assertEqual(si_usado.wShowWindow, 7)
        self.assertTrue(bool(si_usado.dwFlags & subprocess.STARTF_USESHOWWINDOW))
        self.assertIsNone(popen_mock.call_args_list[1].kwargs.get("startupinfo"))

        # 3. Outlook Clássico ativo (COM) sem conta logada (Accounts.Count == 0)
        fake_outlook_vazio = MagicMock()
        ns_vazio = fake_outlook_vazio.GetNamespace.return_value
        ns_vazio.Accounts.Count = 0
        ns_vazio.Offline = False
        ns_vazio.ExchangeConnectionMode = 700
        with patch.object(diag_mod, "_novo_outlook_ativado_registro", return_value=False), \
             patch.object(diag_mod, "_listar_processos_em_execucao", return_value={"outlook.exe"}), \
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
             patch.object(diag_mod, "_progid_registrado", return_value=True), \
             patch.object(diag_mod, "_listar_perfis_mapi_outlook", return_value=["Outlook"]), \
             patch.object(diag_mod, "_inicializar_com_se_preciso", return_value=False), \
             patch.object(diag_mod.win32, "GetActiveObject", return_value=fake_outlook_vazio):
            app_it, conta_it = diag_mod.verificar_outlook_classic(testar_com=True)
        self.assertEqual(app_it.nivel, "OK")
        self.assertEqual(conta_it.nivel, "ERRO")
        self.assertIn("nenhuma conta", conta_it.resumo.lower())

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
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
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
             patch.object(diag_mod, "_localizar_executavel_office", return_value=exe_outlook), \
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

    def test_preservar_verificacoes_com_ao_fechar_outlook(self):
        import core.diagnostico as diag_mod

        def _mk(app_item, conta_item, *, modo_completo=True):
            return diag_mod.RelatorioDiagnosticoAmbiente(
                itens=[
                    diag_mod.StatusItemDiagnostico(
                        "powerpoint", "Microsoft PowerPoint", "OK", "PowerPoint OK.", detalhes={"progid_ok": True}
                    ),
                    app_item,
                    conta_item,
                    diag_mod.StatusItemDiagnostico("recursos", "Recursos Globais e Pastas", "OK", "Pasta gravável."),
                ],
                modo_completo=modo_completo,
            )

        rel_ok = _mk(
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
                detalhes={"contas": ["servidor@anm.gov.br"], "offline": False},
            ),
        )
        rel_fechado = _mk(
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
                orientacao="Abra o Outlook.",
                detalhes={"proc_classic": False, "conta_verificada": False},
            ),
        )

        # 1. Ao fechar o Outlook após verificação OK, mantém conta OK sem retornar aviso e é idempotente
        res_fech_1 = diag_mod.preservar_verificacoes_com(rel_ok, rel_fechado)
        self.assertEqual(res_fech_1.nivel_geral, "OK")
        self.assertEqual(
            res_fech_1.obter("outlook").resumo,
            "Outlook Clássico respondendo normalmente (fechado no momento).",
        )
        conta_f1 = res_fech_1.obter("conta_outlook")
        self.assertEqual(conta_f1.nivel, "OK")
        self.assertEqual(conta_f1.orientacao, "")
        self.assertIn("servidor@anm.gov.br", conta_f1.resumo)
        self.assertIn("fechado no momento", conta_f1.resumo.lower())

        res_fech_2 = diag_mod.preservar_verificacoes_com(res_fech_1, rel_fechado)
        self.assertEqual(res_fech_2.obter("conta_outlook").resumo, conta_f1.resumo)
        self.assertEqual(res_fech_2.obter("conta_outlook").resumo.lower().count("fechado no momento"), 1)

        # 2. Durante reinicialização (iniciando=True) após já verificado, também não volta o aviso
        rel_reiniciando = _mk(
            diag_mod.StatusItemDiagnostico(
                "outlook",
                "Microsoft Outlook Clássico",
                "OK",
                "Outlook Clássico iniciando (aguardando sessão COM responder).",
                detalhes={"progid_ok": True, "proc_classic": True, "iniciando": True},
            ),
            diag_mod.StatusItemDiagnostico(
                "conta_outlook",
                "Conta / Login do Outlook",
                "AVISO",
                "Aguardando o Outlook Clássico concluir a inicialização para verificar a conta.",
                detalhes={"proc_classic": True, "conta_verificada": False},
            ),
        )
        res_inic = diag_mod.preservar_verificacoes_com(res_fech_2, rel_reiniciando)
        self.assertEqual(res_inic.obter("conta_outlook").nivel, "OK")
        self.assertIn("servidor@anm.gov.br", res_inic.obter("conta_outlook").resumo)

        # 3. Não preserva em erro real (Offline / sem conta / Novo Outlook) nem em 2FA manual (aberto_local=True)
        rel_offline = _mk(
            rel_ok.obter("outlook"),
            diag_mod.StatusItemDiagnostico(
                "conta_outlook",
                "Conta / Login do Outlook",
                "ERRO",
                "Conta 'servidor@anm.gov.br' está em modo Offline / Desconectado.",
                detalhes={"contas": ["servidor@anm.gov.br"], "offline": True},
            ),
        )
        self.assertEqual(diag_mod.preservar_verificacoes_com(res_fech_2, rel_offline).obter("conta_outlook").nivel, "ERRO")

        rel_erro_app = _mk(
            diag_mod.StatusItemDiagnostico(
                "outlook", "Microsoft Outlook Clássico", "ERRO", "Novo Outlook ativo.", detalhes={"progid_ok": False}
            ),
            rel_fechado.obter("conta_outlook"),
        )
        self.assertEqual(diag_mod.preservar_verificacoes_com(rel_ok, rel_erro_app).obter("outlook").nivel, "ERRO")

        rel_2fa_manual = _mk(
            diag_mod.StatusItemDiagnostico(
                "outlook",
                "Microsoft Outlook Clássico",
                "OK",
                "Outlook Clássico aberto (aguardando conclusão do login/2FA).",
                detalhes={"progid_ok": True, "proc_classic": True, "iniciando": True, "aberto_local": True},
            ),
            rel_fechado.obter("conta_outlook"),
        )
        self.assertEqual(diag_mod.preservar_verificacoes_com(rel_ok, rel_2fa_manual).obter("conta_outlook").nivel, "AVISO")

        # 4. Se o estado anterior era ERRO (Offline) e o Outlook fecha, volta para AVISO aguardando (não preserva ERRO)
        res_apos_offline = diag_mod.preservar_verificacoes_com(rel_offline, rel_fechado)
        self.assertEqual(res_apos_offline.obter("conta_outlook").nivel, "AVISO")

        # 5. Conta já verificada via COM (conta_verificada=True) prevalece sobre fallback de Registro ao fechar
        rel_fechado_reg = _mk(
            rel_fechado.obter("outlook"),
            diag_mod.StatusItemDiagnostico(
                "conta_outlook",
                "Conta / Login do Outlook",
                "OK",
                "Conta configurada no Outlook Clássico: servidor@anm.gov.br (Outlook fechado no momento).",
                detalhes={
                    "contas": ["servidor@anm.gov.br"],
                    "qtd_contas": 1,
                    "proc_classic": False,
                    "conta_verificada": False,
                    "origem": "registro_mapi",
                },
            ),
        )
        res_com_sobre_reg = diag_mod.preservar_verificacoes_com(rel_ok, rel_fechado_reg)
        self.assertEqual(
            res_com_sobre_reg.obter("outlook").resumo,
            "Outlook Clássico respondendo normalmente (fechado no momento).",
        )
        conta_sobre = res_com_sobre_reg.obter("conta_outlook")
        self.assertEqual(conta_sobre.nivel, "OK")
        self.assertIs(conta_sobre.detalhes.get("conta_verificada"), True)
        self.assertEqual(conta_sobre.resumo, "Conta verificada: servidor@anm.gov.br (Outlook fechado no momento).")

    def test_listar_contas_perfil_mapi_outlook_registro(self):
        from types import SimpleNamespace
        from unittest.mock import patch
        import core.diagnostico.windows_utils as wu_mod

        base_16 = r"Software\Microsoft\Office\16.0\Outlook"
        profs_16 = rf"{base_16}\Profiles"
        acc_def = rf"{profs_16}\MeuPerfil\9375CFF0413111d3B88A00104B2A6676"
        acc_sec = rf"{profs_16}\Secundario\9375CFF0413111d3B88A00104B2A6676"

        subchaves = {
            profs_16: ["Secundario", "MeuPerfil"],
            acc_def: ["00000001", "00000002", "00000003"],
            acc_sec: ["00000001", "00000002"],
        }
        valores = {
            rf"{acc_def}\00000001": {
                "service name": b"C\x00O\x00N\x00T\x00A\x00B\x00\x00\x00",
                "account name": b"catalogo@anm.gov.br\x00",
            },
            rf"{acc_def}\00000002": {
                "service name": "MSEMS",
                "account name": "titular@anm.gov.br".encode("utf-16-le") + b"\x00\x00",
            },
            rf"{acc_def}\00000003": {
                "service name": "INTERSTOR",
                "email": "imap@anm.gov.br",
                "account name": "Conta IMAP",
            },
            rf"{acc_sec}\00000001": {
                "service name": "MSEMS",
                "account name": "titular@anm.gov.br",
            },
            rf"{acc_sec}\00000002": {
                "service name": "MSEMS",
                "account name": "SemEmailValido",
            },
        }

        def _fake_ler(_hive, subchave, nome=None):
            if subchave == base_16 and nome == "DefaultProfile":
                return "MeuPerfil"
            return None

        with patch.object(wu_mod, "winreg", SimpleNamespace(HKEY_CURRENT_USER="HKCU")), \
             patch.object(wu_mod, "_ler_valor_registro", side_effect=_fake_ler), \
             patch.object(wu_mod, "_listar_subchaves_registro", side_effect=lambda _h, ch: subchaves.get(ch, [])), \
             patch.object(wu_mod, "_listar_valores_registro", side_effect=lambda _h, ch: valores.get(ch, {})):
            contas = wu_mod._listar_contas_perfil_mapi_outlook()

        self.assertEqual(contas, ["titular@anm.gov.br", "imap@anm.gov.br"])


if __name__ == "__main__":
    unittest.main()
