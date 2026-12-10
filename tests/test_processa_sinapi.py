from pathlib import Path
import subprocess
import sys
import unittest
from tempfile import TemporaryDirectory

SCRIPT = Path(__file__).resolve().parents[1] / "processa_sinapi.py"


class ProcessamentoSinapiTest(unittest.TestCase):
    def test_entrada_ausente_retorna_erro_sem_gerar_saida(self):
        with TemporaryDirectory() as temp:
            pasta = Path(temp)
            saida = pasta / "base.xlsx"

            resultado = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT),
                    str(pasta / "referencia.xlsx"),
                    str(pasta / "mao_de_obra.xlsx"),
                    "--out",
                    str(saida),
                ],
                capture_output=True,
                text=True,
                check=False,
            )

            self.assertEqual(resultado.returncode, 1)
            self.assertIn("encontrado", resultado.stderr)
            self.assertFalse(saida.exists())
