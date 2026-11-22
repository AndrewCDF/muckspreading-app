import testing_env  # noqa: F401  (tests start with no prices PIN)
import os
import tempfile
import time
import unittest
from unittest.mock import patch

import app
import prices_lock

TEST_PIN = "4826"


class PricesLockTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.env = patch.dict(os.environ, {"MUCKSPREADING_PRICES_PIN_FILE": os.path.join(self.temp.name, "prices_pin.json")})
        self.env.start()
        self.data = patch.object(app, "DATA_DIR", self.temp.name)
        self.data.start()
        self.client = app.app.test_client()

    def tearDown(self):
        self.data.stop()
        self.env.stop()
        self.temp.cleanup()

    def set_pin(self):
        prices_lock.save_pin(TEST_PIN)

    def unlock(self):
        return self.client.post("/prices/unlock", data={"pin": TEST_PIN})

    def test_with_no_pin_nothing_is_hidden(self):
        self.assertEqual(self.client.get("/invoice/history").status_code, 200)
        self.assertIn("Not set: everyone can see prices", self.client.get("/settings").get_data(as_text=True))

    def test_the_pin_is_stored_as_a_hash_not_the_digits(self):
        self.set_pin()
        with open(os.environ["MUCKSPREADING_PRICES_PIN_FILE"], encoding="utf-8") as handle:
            self.assertNotIn(TEST_PIN, handle.read())
        self.assertTrue(prices_lock.check_pin(TEST_PIN))
        self.assertFalse(prices_lock.check_pin("1111"))

    def test_money_pages_ask_for_the_pin_until_unlocked(self):
        self.set_pin()
        for path in ("/invoice", "/invoice/history", "/backup/export.zip", "/gritting/monthly-summary/export"):
            with self.subTest(path=path):
                response = self.client.get(path)
                self.assertEqual(response.status_code, 302)
                self.assertIn("/prices/unlock?next=", response.headers["Location"])
        self.assertEqual(self.client.post("/invoice/preview.pdf").status_code, 403)
        self.assertEqual(self.client.get("/api/beet/settings").status_code, 403)
        self.assertEqual(self.client.post("/prices/unlock", data={"pin": "1111", "next": "/invoice/history"}).status_code, 403)
        right = self.client.post("/prices/unlock", data={"pin": TEST_PIN, "next": "/invoice/history"})
        self.assertEqual(right.headers["Location"], "/invoice/history")
        self.assertEqual(self.client.get("/invoice/history").status_code, 200)
        self.client.post("/prices/lock", data={"next": "/"})
        self.assertEqual(self.client.get("/invoice/history").status_code, 302)

    def test_unlocking_lasts_fifteen_minutes(self):
        self.set_pin()
        self.unlock()
        self.assertEqual(self.client.get("/invoice/history").status_code, 200)
        with patch.object(prices_lock.time, "time", return_value=time.time() + 15 * 60 + 5):
            self.assertEqual(self.client.get("/invoice/history").status_code, 302)

    def test_unlock_only_returns_to_pages_on_this_app(self):
        self.set_pin()
        response = self.client.post("/prices/unlock", data={"pin": TEST_PIN, "next": "https://example.com/"})
        self.assertEqual(response.headers["Location"], "/")

    def test_five_wrong_pins_wait_a_minute(self):
        self.set_pin()
        for _ in range(5):
            self.client.post("/prices/unlock", data={"pin": "0000"})
        self.assertEqual(self.unlock().status_code, 429)

    def test_beet_prices_are_left_out_and_kept_when_locked(self):
        job = {"job_date": "2026-10-01", "customer": "Beet Co", "area": "10", "diesel_used": "200", "tractor_diesel": "", "diesel_price": "1.5"}
        saved = self.client.post("/api/beet", json=job).get_json()["entry"]
        self.set_pin()
        listed = self.client.get("/api/beet").get_json()["entries"][0]
        for key in app.BEET_MONEY_KEYS:
            self.assertNotIn(key, listed)
        self.assertTrue(listed["priced"])
        page = self.client.get("/beet").get_data(as_text=True)
        self.assertIn("The diesel price is hidden.", page)
        self.assertNotIn('name="diesel_price" type="number"', page)
        updated = self.client.put("/api/beet/%s" % saved["id"], json=dict(job, area="12", diesel_price="", version=saved["version"])).get_json()["entry"]
        self.assertNotIn("diesel_price", updated)
        self.unlock()
        self.assertEqual(self.client.get("/api/beet").get_json()["entries"][0]["diesel_price"], "1.5")

    def test_settings_box_sets_changes_and_removes_the_pin(self):
        response = self.client.post("/prices/pin", data={"action": "set", "new_pin": TEST_PIN, "confirm_pin": TEST_PIN})
        self.assertIn("ok=1", response.headers["Location"])
        self.assertTrue(prices_lock.pin_is_set())
        self.assertIn("ok=0", self.client.post("/prices/pin", data={"action": "set", "new_pin": "1111", "confirm_pin": "1111"}).headers["Location"])
        self.assertIn("ok=0", self.client.post("/prices/pin", data={"action": "change", "current_pin": "0000", "new_pin": "2222", "confirm_pin": "2222"}).headers["Location"])
        self.client.post("/prices/pin", data={"action": "change", "current_pin": TEST_PIN, "new_pin": "2222", "confirm_pin": "2222"})
        self.assertTrue(prices_lock.check_pin("2222"))
        self.client.post("/prices/pin", data={"action": "remove", "current_pin": "2222"})
        self.assertFalse(prices_lock.pin_is_set())

    def test_money_filters_show_a_mask_when_locked(self):
        self.set_pin()
        with app.app.test_request_context("/"):
            self.assertEqual(app.app.jinja_env.filters["currency_display"](145), prices_lock.MASK)
            self.assertEqual(app.app.jinja_env.filters["pricing_for_viewer"]([{"label": "Night", "amount": 145}]), [{"label": "Night"}])
        with app.app.test_request_context("/"):
            from flask import session
            session["prices_unlocked_until"] = int(time.time()) + 60
            self.assertEqual(app.app.jinja_env.filters["currency_display"](145), "£145.00")


if __name__ == "__main__":
    unittest.main()
