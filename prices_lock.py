"""The prices PIN: hides every money figure in the app until the owner unlocks it for 15 minutes.

Other people use the app, so prices are left out on the server, not just covered up on screen. With no PIN
set nothing is hidden. Once a PIN is set, a device sees prices only for 15 minutes after the PIN is entered
there (or until Lock prices is tapped).
"""
import functools
import json
import os
import re
import time

from flask import has_request_context, jsonify, redirect, request, session, url_for
from markupsafe import Markup
from werkzeug.security import check_password_hash, generate_password_hash

UNLOCK_SECONDS = 15 * 60
MAX_FAILURES = 5
FAILURE_LOCK_SECONDS = 60
MASK = "£ ••••"
PIN_PATTERN = re.compile(r"\d{4,8}")

_data_dir = None


def configure(data_dir):
    """data_dir is the app's data folder, or a function that returns it (so tests can point it elsewhere)."""
    global _data_dir
    _data_dir = data_dir


def _pin_file():
    override = os.environ.get("MUCKSPREADING_PRICES_PIN_FILE")  # tests use their own file
    if override:
        return override
    folder = _data_dir() if callable(_data_dir) else _data_dir
    return os.path.join(folder, "prices_pin.json") if folder else None


def _read():
    path = _pin_file()
    if not path or not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def pin_is_set():
    return bool(_read().get("pin_hash"))


def check_pin(pin):
    stored = _read().get("pin_hash")
    return bool(stored) and check_password_hash(stored, str(pin or ""))


def save_pin(pin):
    """Saves a new PIN (stored as a hash, never the digits). Pass None to remove the PIN."""
    path = _pin_file()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if pin is None:
        if os.path.exists(path):
            os.remove(path)
        return
    temporary = path + ".tmp"
    with open(temporary, "w", encoding="utf-8") as handle:
        json.dump({"pin_hash": generate_password_hash(str(pin), method="pbkdf2:sha256:600000")}, handle)
    os.replace(temporary, path)


def unlocked_until():
    try:
        return int(session.get("prices_unlocked_until", 0) or 0)
    except (TypeError, ValueError):
        return 0


def prices_visible():
    """True when this request may see prices: no PIN is set, or this device unlocked them in the last 15 minutes."""
    if not has_request_context():  # emails and reports sent in the background always carry their prices
        return True
    if not pin_is_set():
        return True
    return unlocked_until() > time.time()


def prices_hidden():
    return not prices_visible()


def seconds_left():
    return max(0, unlocked_until() - int(time.time())) if pin_is_set() else 0


def unlock_session():
    session["prices_unlocked_until"] = int(time.time()) + UNLOCK_SECONDS
    session.pop("prices_pin_failure", None)


def lock_session():
    session.pop("prices_unlocked_until", None)


def record_failure():
    """Counts a wrong PIN; after five, waits a minute. Returns seconds to wait (0 if none)."""
    failure = session.get("prices_pin_failure") or {}
    count = int(failure.get("count", 0) or 0) + 1
    locked_until = int(time.time()) + FAILURE_LOCK_SECONDS if count >= MAX_FAILURES else 0
    session["prices_pin_failure"] = {"count": 0 if locked_until else count, "locked_until": locked_until}
    return FAILURE_LOCK_SECONDS if locked_until else 0


def wait_seconds():
    failure = session.get("prices_pin_failure") or {}
    return max(0, int(failure.get("locked_until", 0) or 0) - int(time.time()))


def safe_next(value, fallback="/"):
    """Only a path on this app (never another site) is followed after unlocking."""
    text = str(value or "").strip()
    if not text.startswith("/") or text.startswith("//") or "\\" in text:
        return fallback
    return text


def unlock_url(next_path=None):
    if next_path is None:
        try:
            next_path = request.full_path.rstrip("?")
        except RuntimeError:
            next_path = "/"
    return url_for("prices_unlock", next=safe_next(next_path))


def requires_prices(view):
    """For pages and downloads that are all about money: ask for the PIN first."""
    @functools.wraps(view)
    def wrapped(*args, **kwargs):
        if prices_visible():
            return view(*args, **kwargs)
        wants_json = request.path.startswith("/api/") or request.accept_mimetypes.best == "application/json"
        if request.method != "GET" or wants_json:
            if wants_json:
                return jsonify(ok=False, error="Prices are locked. Unlock prices with the PIN and try again."), 403
            return "Prices are locked. Unlock prices with the PIN and try again.", 403
        return redirect(unlock_url())
    return wrapped


def money(filter_function):
    """Wraps a template filter that shows money so it shows £ •••• while prices are hidden."""
    @functools.wraps(filter_function)
    def wrapped(value, *args, **kwargs):
        if prices_hidden() and value is not None and value != "":
            return MASK
        return filter_function(value, *args, **kwargs)
    return wrapped


def template_globals():
    return {
        "prices_hidden": prices_hidden,
        "prices_pin_set": pin_is_set,
        "prices_unlock_url": unlock_url,
        "prices_seconds_left": seconds_left,
        "prices_mask": MASK,
        "prices_locked_note": lambda text="Prices are hidden.": Markup(
            '<p class="prices-locked-note"><span aria-hidden="true">🔒</span> %s <a href="%s">Unlock prices</a></p>'
            % (Markup.escape(text), Markup.escape(unlock_url()))
        ),
    }
