import testing_env  # noqa: F401  (tests start with no prices PIN)
import json
import os
import tempfile
import unittest
from unittest.mock import patch

import app


class StrawDeliveryTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.data_patch = patch.object(app, "DATA_DIR", self.temp.name)
        self.data_patch.start()
        self.state_patch = patch.object(app, "STRAW_STATE_PATH", os.path.join(self.temp.name, "straw-records.json"))
        self.state_patch.start()
        self.client = app.app.test_client()
        self.delivery = {
            "customer": "Example Farm",
            "registration": "ab12 cde",
            "delivery_date": "2026-09-16",
            "delivery_time": "14:35",
            "bale_total": "42",
            "weight_total": "",
        }

    def tearDown(self):
        self.data_patch.stop()
        self.state_patch.stop()
        self.temp.cleanup()

    def test_create_then_add_weight_later(self):
        created = self.client.post("/api/straw/deliveries", json=self.delivery)
        self.assertEqual(created.status_code, 201)
        saved = created.get_json()["delivery"]
        self.assertEqual(saved["registration"], "AB12 CDE")
        self.assertEqual(saved["bale_total"], 42)
        self.assertEqual(saved["weight_total"], "")
        self.assertEqual(self.client.get("/api/straw/customers").get_json()["customers"], ["Example Farm"])

        saved["weight_total"] = "18.50"
        updated = self.client.put("/api/straw/deliveries/%s" % saved["id"], json=saved)
        self.assertEqual(updated.status_code, 200)
        current = updated.get_json()["delivery"]
        self.assertEqual(current["weight_total"], "18.5")
        self.assertEqual(current["version"], 2)
        self.assertEqual(self.client.get("/api/straw/deliveries").get_json()["deliveries"], [current])

        self.assertEqual(self.client.put("/api/straw/deliveries/%s" % saved["id"], json=saved).status_code, 409)

    def test_a_load_can_have_an_optional_farm_or_location(self):
        without = self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]
        self.assertEqual(without["farm"], "")
        with_farm = self.client.post("/api/straw/deliveries", json=dict(self.delivery, farm="  Home Farm, Bergh Apton ")).get_json()["delivery"]
        self.assertEqual(with_farm["farm"], "Home Farm, Bergh Apton")
        with_farm["farm"] = "Top Yard"
        self.assertEqual(self.client.put("/api/straw/deliveries/%s" % with_farm["id"], json=with_farm).get_json()["delivery"]["farm"], "Top Yard")
        self.assertEqual(self.client.post("/api/straw/deliveries", json=dict(self.delivery, farm="x" * 161)).status_code, 400)

    def test_a_load_can_have_a_crop_and_no_registration(self):
        load = self.client.post("/api/straw/deliveries", json=dict(self.delivery, crop="Barley", registration="")).get_json()["delivery"]
        self.assertEqual((load["crop"], load["registration"]), ("Barley", ""))
        load["crop"] = "Hay"
        self.assertEqual(self.client.put("/api/straw/deliveries/%s" % load["id"], json=load).get_json()["delivery"]["crop"], "Hay")
        page = self.client.get("/straw").get_data(as_text=True)
        self.assertIn('id="deliveryCrop"', page)
        self.assertNotIn("Spring Barley", page)
        book = __import__("zipfile").ZipFile(__import__("io").BytesIO(self.client.get("/straw/export.xlsx").data))
        self.assertIn("Crop / Variety", "".join(book.read(n).decode("utf-8", "ignore") for n in book.namelist() if n.startswith("xl/")))

    def test_a_load_can_be_marked_as_never_having_a_weight(self):
        older_page = self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]
        self.assertEqual(older_page["weight_to_follow"], 1)  # a page that does not send the tick keeps waiting for a weight
        no_weight = self.client.post("/api/straw/deliveries", json=dict(self.delivery, weight_to_follow=False)).get_json()["delivery"]
        self.assertEqual(no_weight["weight_to_follow"], 0)
        weighed = self.client.post("/api/straw/deliveries", json=dict(self.delivery, weight_total="20", weight_to_follow=True)).get_json()["delivery"]
        self.assertEqual(weighed["weight_to_follow"], 0)
        no_weight["weight_to_follow"] = True
        self.assertEqual(self.client.put("/api/straw/deliveries/%s" % no_weight["id"], json=no_weight).get_json()["delivery"]["weight_to_follow"], 1)

    def test_a_load_has_an_optional_loaded_or_delivered_by(self):
        load = self.client.post("/api/straw/deliveries", json=dict(self.delivery, loaded_by="  Tom  ")).get_json()["delivery"]
        self.assertEqual(load["loaded_by"], "Tom")
        self.assertEqual(self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]["loaded_by"], "")
        self.assertEqual(self.client.post("/api/straw/deliveries", json=dict(self.delivery, loaded_by="x" * 81)).status_code, 400)
        page = self.client.get("/straw").get_data(as_text=True)
        self.assertIn('id="deliveryLoadedBy"', page)
        self.assertIn('id="deliveryWeightToFollow"', page)
        self.assertIn('id="deleteDeliveryButton"', page)

    def test_a_load_can_be_charged_per_bale_or_per_ton(self):
        load = self.client.post("/api/straw/deliveries", json=dict(self.delivery, charge_basis="ton")).get_json()["delivery"]
        self.assertEqual(load["charge_basis"], "ton")
        load["charge_basis"] = "bale"
        self.assertEqual(self.client.put("/api/straw/deliveries/%s" % load["id"], json=load).get_json()["delivery"]["charge_basis"], "bale")
        self.assertEqual(self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]["charge_basis"], "")
        self.assertEqual(self.client.post("/api/straw/deliveries", json=dict(self.delivery, charge_basis="kg")).status_code, 400)
        self.assertIn('id="deliveryPerTon"', self.client.get("/straw").get_data(as_text=True))

    def test_a_load_out_can_be_deleted(self):
        load = self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]
        self.assertEqual(self.client.delete("/api/straw/deliveries/%s" % load["id"]).status_code, 200)
        self.assertEqual(self.client.get("/api/straw/deliveries").get_json()["deliveries"], [])
        self.assertEqual(self.client.delete("/api/straw/deliveries/%s" % load["id"]).status_code, 404)

    def test_a_load_can_be_marked_invoiced_and_back(self):
        load = self.client.post("/api/straw/deliveries", json=self.delivery).get_json()["delivery"]
        self.assertEqual(load["invoiced_at"], "")
        marked = self.client.post("/api/straw/deliveries/%s/invoiced" % load["id"], json={"invoiced": True}).get_json()["delivery"]
        self.assertTrue(marked["invoiced_at"])
        self.assertEqual(marked["version"], load["version"] + 1)
        book = __import__("zipfile").ZipFile(__import__("io").BytesIO(self.client.get("/straw/export.xlsx").data))
        self.assertIn("Invoiced", "".join(book.read(n).decode("utf-8", "ignore") for n in book.namelist() if n.startswith("xl/")))
        unmarked = self.client.post("/api/straw/deliveries/%s/invoiced" % load["id"], json={"invoiced": False}).get_json()["delivery"]
        self.assertEqual(unmarked["invoiced_at"], "")
        self.assertEqual(self.client.post("/api/straw/deliveries/9999/invoiced", json={"invoiced": True}).status_code, 404)

    def test_an_older_loads_database_gets_the_farm_column(self):
        import sqlite3
        db = sqlite3.connect(os.path.join(self.temp.name, "straw_deliveries.sqlite3"))
        db.execute("CREATE TABLE straw_deliveries (id INTEGER PRIMARY KEY, customer TEXT NOT NULL, registration TEXT NOT NULL, delivery_date TEXT NOT NULL, delivery_time TEXT NOT NULL, bale_total INTEGER NOT NULL, weight_total TEXT NOT NULL, version INTEGER NOT NULL, updated_at TEXT NOT NULL)")
        db.execute("INSERT INTO straw_deliveries VALUES (1, 'Old Customer', 'AA11 AAA', '2026-08-01', '09:00', 10, '2500', 1, '2026-08-01T09:00:00')")
        db.commit()
        db.close()
        loads = self.client.get("/api/straw/deliveries").get_json()["deliveries"]
        self.assertEqual((loads[0]["customer"], loads[0]["farm"]), ("Old Customer", ""))

    def test_the_excel_export_lists_every_load_out_with_its_farm(self):
        import io
        import zipfile
        self.client.post("/api/straw/deliveries", json=dict(self.delivery, farm="Home Farm", weight_total="10500"))
        book = zipfile.ZipFile(io.BytesIO(self.client.get("/straw/export.xlsx").data))
        text = "".join(book.read(name).decode("utf-8", "ignore") for name in book.namelist() if name.startswith("xl/"))
        for expected in ("Farm / Location", "Home Farm", "AB12 CDE", "Example Farm"):
            self.assertIn(expected, text)

    def test_invalid_delivery_is_rejected(self):
        invalid_changes = [
            {"customer": ""}, {"registration": "X" * 31}, {"delivery_date": "2026-02-30"}, {"crop": "x" * 61},
            {"delivery_time": "25:00"}, {"bale_total": "2.5"}, {"bale_total": "-1"}, {"weight_total": "unknown"},
        ]
        for changes in invalid_changes:
            with self.subTest(changes=changes):
                response = self.client.post("/api/straw/deliveries", json=dict(self.delivery, **changes))
                self.assertEqual(response.status_code, 400)
        self.assertEqual(self.client.get("/api/straw/deliveries").get_json()["deliveries"], [])

    def test_straw_page_has_home_delivery_action_and_no_stock_load_button(self):
        page = self.client.get("/straw")
        self.assertEqual(page.status_code, 200)
        self.assertIn(b'id="addDeliveryButton"', page.data)
        self.assertIn(b'id="deliveryForm"', page.data)
        self.assertIn(b'id="recentDeliveries"', page.data)
        self.assertIn(b'id="cropTotals"', page.data)
        self.assertIn(b'id="customerTotals"', page.data)
        self.assertIn(b'Recent Loads Out', page.data)
        self.assertIn(b'Log Load Out', page.data)
        self.assertIn(b'id="deliveryDateTime" type="datetime-local"', page.data)
        self.assertIn(b'data-remember="customer"', page.data)  # customers are a remembered dropdown
        self.assertNotIn(b'id="settings-customers"', page.data)
        self.assertNotIn(b'id="delivery-customers"', page.data)
        self.assertNotIn(b'Add load removed', page.data)
        for element_id in (b'addStocktakeButton', b'stocktakeDialog', b'stocktakeHistory', b'completedLoads', b'addStockMovementButton', b'stockMovementsList'):
            self.assertIn(b'id="' + element_id + b'"', page.data)

    def test_straw_customer_list_starts_separate_and_remembers_names(self):
        self.assertEqual(self.client.get("/api/straw/customers").get_json()["customers"], [])
        first = self.client.post("/api/straw/customers", json={"customer": "New Hay Customer"})
        self.assertEqual(first.status_code, 201)
        self.client.post("/api/straw/customers", json={"customer": "new hay customer"})
        self.assertEqual(self.client.get("/api/straw/customers").get_json()["customers"], ["new hay customer"])

    def test_old_straw_records_file_is_loaded_and_legacy_loads_are_migrated_once(self):
        legacy = {
            "fields": [{"id": "field-1", "customer": "Old Straw Customer", "crop": "Wheat", "bales": 120}],
            "stocktakes": [{"id": "stock-1", "bales": 120}],
            "loads": [{"id": "load-1", "date": "2026-08-14T13:45:00.000Z", "bales": 36, "vehicleReg": "ab12 cde", "weight": "15.75"}],
            "stockMovements": [{"id": "movement-1", "type": "bought-in", "bales": 10}],
        }
        with open(app.STRAW_STATE_PATH, "w") as handle:
            json.dump(legacy, handle)
        state = self.client.get("/api/straw/state").get_json()
        self.assertEqual(state, legacy)
        deliveries = self.client.get("/api/straw/deliveries").get_json()["deliveries"]
        self.assertEqual(len(deliveries), 1)
        self.assertEqual(deliveries[0]["registration"], "AB12 CDE")
        self.assertEqual(deliveries[0]["bale_total"], 36)
        self.assertEqual(deliveries[0]["weight_total"], "15.75")
        self.assertEqual(deliveries[0]["customer"], "Customer not recorded")
        self.assertEqual(len(self.client.get("/api/straw/deliveries").get_json()["deliveries"]), 1)

        changed = dict(legacy)
        changed["fields"] = legacy["fields"] + [{"id": "field-2", "customer": "Second", "crop": "Hay", "bales": 20}]
        changed["loads"] = []
        self.assertEqual(self.client.put("/api/straw/state", json=changed).status_code, 200)
        saved = self.client.get("/api/straw/state").get_json()
        self.assertEqual(len(saved["fields"]), 2)
        self.assertEqual(saved["loads"], legacy["loads"])


if __name__ == "__main__":
    unittest.main()
