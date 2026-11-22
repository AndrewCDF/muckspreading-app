"""Imported first by every test file: tests start with no prices PIN, whatever is set in the real data folder."""
import os

os.environ["MUCKSPREADING_PRICES_PIN_FILE"] = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "no_prices_pin_in_tests.json")
