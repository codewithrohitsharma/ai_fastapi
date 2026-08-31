import unittest

import main


class HeuristicMappingTests(unittest.TestCase):
    def test_dutch_product_headers_are_mapped(self):
        columns = [
            "ARTIKELCODE",
            "OMSCHRIJVING",
            "INKOOPPRIJS",
            "STK_LENGTE_MM",
            "STK_BREEDTE_MM",
            "STK_HOOGTE_MM",
        ]

        mapping = main.heuristic_mapping(columns)

        self.assertEqual(mapping["nummer product (SKU)"], "ARTIKELCODE")
        self.assertEqual(mapping["naam product"], "OMSCHRIJVING")
        self.assertEqual(mapping["verkoopprijs"], "INKOOPPRIJS")


if __name__ == "__main__":
    unittest.main()
