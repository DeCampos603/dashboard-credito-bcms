import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from ncs_ocultas import carregar_ncs_ocultas, eh_nc_oculta  # noqa: E402


class TestNcsOcultas(unittest.TestCase):
    def test_carrega_quatro_ncs_bcms(self):
        regras = carregar_ncs_ocultas()
        codigos = {nc for nc, _ in regras}
        esperadas = {
            "160073000012026NC020729",
            "160329000012026NC000102",
            "160329000012026NC000118",
            "160073000012026NC023761",
        }
        self.assertTrue(esperadas.issubset(codigos))

    def test_oculta_cadeia_bcms_55k(self):
        for nc in (
            "160073000012026NC020729",
            "160329000012026NC000102",
            "160329000012026NC000118",
            "160073000012026NC023761",
        ):
            with self.subTest(nc=nc):
                self.assertTrue(eh_nc_oculta(nc))
                self.assertTrue(eh_nc_oculta(nc, "160329"))
                self.assertTrue(eh_nc_oculta(nc.lower(), "160329"))

    def test_nao_colide_com_ba_ap_log_mesmo_sequencial(self):
        # Ba Ap Log (160238) também emitiu detalhamentos NC000102 e NC000118 — não podem ser ocultados
        self.assertFalse(eh_nc_oculta("160238000012026NC000102"))
        self.assertFalse(eh_nc_oculta("160238000012026NC000102", "160238"))
        self.assertFalse(eh_nc_oculta("160238000012026NC000118"))
        self.assertFalse(eh_nc_oculta("160238000012026NC000118", "160238"))

    def test_codigo_curto_exige_ug_favorecida_exata(self):
        # Código curto sem UG não oculta ambiguamente (protege detalhamentos de outras OMs)
        self.assertFalse(eh_nc_oculta("2026NC000102"))
        self.assertFalse(eh_nc_oculta("2026NC000102", "160238"))
        self.assertTrue(eh_nc_oculta("2026NC000102", "160329"))
        self.assertTrue(eh_nc_oculta("2026NC023761", "160329"))

    def test_nao_oculta_outras_ncs_da_mesma_celula_bcms(self):
        # NC015273 (R$ 25 mil) e seus detalhamentos no mesmo PI I3DAFUNSUPL devem permanecer visíveis
        for nc in (
            "160073000012026NC015273",
            "160329000012026NC000072",
            "160329000012026NC000082",
            "160073000012026NC018864",
        ):
            with self.subTest(nc=nc):
                self.assertFalse(eh_nc_oculta(nc, "160329"))


if __name__ == "__main__":
    unittest.main()
