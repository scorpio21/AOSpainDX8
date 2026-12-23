import os
import unittest

from generar_vecinos import main, vecinos

MAPS = os.path.join(os.path.dirname(__file__), "..", "Servidor", "Maps")


class TestVecinos(unittest.TestCase):
    def test_mapas_reales(self):
        v = vecinos(MAPS)
        self.assertEqual(len(v), 123)
        self.assertEqual(sum(len(x) for x in v.values()), 272)
        self.assertEqual(v[16], {"O": (15, 78), "E": (17, 78), "N": (21, 86), "S": (20, 86)})
        opuesto = {"N": "S", "S": "N", "E": "O", "O": "E"}
        for m, lados in v.items():
            for lado, (t, paso) in lados.items():
                self.assertEqual(v[t][opuesto[lado]], (m, paso))

    def test_cliente_y_servidor_iguales(self):
        raiz = os.path.join(os.path.dirname(__file__), "..")
        main()
        with open(os.path.join(raiz, "cli", "Init", "vecinos.ini"), "rb") as a:
            with open(os.path.join(raiz, "Servidor", "Dat", "vecinos.ini"), "rb") as b:
                self.assertEqual(a.read(), b.read())


if __name__ == "__main__":
    unittest.main()
