import unittest

import main


class WooCommerceImageTests(unittest.TestCase):
    def test_normalize_sku_handles_excel_numeric_values(self):
        self.assertEqual(main.normalize_sku(9203.0), "9203")
        self.assertEqual(main.normalize_sku(" 9203 "), "9203")

    def test_selects_image_one_before_other_images(self):
        images = [
            {"name": "9203_image_2.jpg", "src": "https://example.test/2.jpg"},
            {"name": "9203_image_1.jpg", "src": "https://example.test/1.jpg"},
        ]

        self.assertEqual(
            main.select_woocommerce_image(images, "9203"),
            "https://example.test/1.jpg",
        )

    def test_does_not_match_a_different_sku_with_the_same_prefix(self):
        images = [
            {"name": "92030_image_1.jpg", "src": "https://example.test/wrong.jpg"},
        ]

        self.assertIsNone(main.select_woocommerce_image(images, "9203"))

    def test_missing_configuration_does_not_make_network_request(self):
        original_enabled = main.USE_WOOCOMMERCE
        original_url = main.WOOCOMMERCE_URL
        try:
            main.USE_WOOCOMMERCE = False
            main.WOOCOMMERCE_URL = ""
            self.assertEqual(main.fetch_woocommerce_image_links([9203]), {})
        finally:
            main.USE_WOOCOMMERCE = original_enabled
            main.WOOCOMMERCE_URL = original_url


if __name__ == "__main__":
    unittest.main()