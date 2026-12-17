"""Testes da orientação de E_ACCESSDENIED na criação da instância COM do PowerPoint."""

import sys
from pathlib import Path

_RAIZ = Path(__file__).resolve().parents[2]
if str(_RAIZ) not in sys.path:
    sys.path.insert(0, str(_RAIZ))

import unittest
from unittest.mock import patch

import core.certificados as cert_mod
from core.diagnostico import traduzir_erro_powerpoint


class TestAcessoNegadoPowerPoint(unittest.TestCase):

    def test_acesso_negado_ao_iniciar_com_orienta_dcom_politica_edr(self):
        erro = Exception("(-2147024891, 'Acesso negado.')")
        with patch.object(cert_mod.win32, "Dispatch", side_effect=erro):
            with self.assertRaises(RuntimeError) as ctx:
                cert_mod._iniciar_powerpoint_com()

        msg = str(ctx.exception).lower()
        self.assertIn("dcom", msg)
        self.assertIn("política", msg)
        self.assertIn("edr", msg)
        self.assertIn("permissão", msg)
        self.assertIn("manualmente", msg)
        self.assertNotIn("salvar ou abrir", msg)

    def test_acesso_negado_ao_salvar_ou_abrir_arquivo_tem_orientacao_propria(self):
        msg = traduzir_erro_powerpoint(
            Exception("(-2147024891, 'Acesso negado.')"), contexto="arquivo"
        ).lower()
        self.assertIn("salvar ou abrir", msg)
        self.assertIn("já está aberto", msg)
        self.assertNotIn("dcom", msg)


if __name__ == "__main__":
    unittest.main()
