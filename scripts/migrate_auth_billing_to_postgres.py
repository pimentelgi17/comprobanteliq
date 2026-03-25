from __future__ import annotations

import json
import os
from pathlib import Path

from dotenv import load_dotenv

from services.storage import (
    EVENTS_FILE,
    PAYMENTS_FILE,
    SUBSCRIPTIONS_FILE,
    USERS_FILE,
    init_auth_billing_storage,
    load_json_file,
    save_events,
    save_payments,
    save_subscriptions,
    save_users,
    using_postgres,
)


def main() -> None:
    load_dotenv()
    if not using_postgres():
        raise SystemExit("Defini DATABASE_URL antes de ejecutar la migracion.")

    init_auth_billing_storage()

    users_raw = load_json_file(USERS_FILE, {"users": {}})
    payments_raw = load_json_file(PAYMENTS_FILE, {"payments": []})
    subscriptions_raw = load_json_file(SUBSCRIPTIONS_FILE, {"subscriptions": []})
    events_raw = load_json_file(EVENTS_FILE, {"events": []})

    users = users_raw.get("users") if isinstance(users_raw, dict) else {}
    payments = payments_raw.get("payments") if isinstance(payments_raw, dict) else []
    subscriptions = subscriptions_raw.get("subscriptions") if isinstance(subscriptions_raw, dict) else []
    events = events_raw.get("events") if isinstance(events_raw, dict) else []

    save_users(users if isinstance(users, dict) else {})
    save_payments(payments if isinstance(payments, list) else [])
    save_subscriptions(subscriptions if isinstance(subscriptions, list) else [])
    save_events(events if isinstance(events, list) else [])

    summary = {
        "users": len(users) if isinstance(users, dict) else 0,
        "payments": len(payments) if isinstance(payments, list) else 0,
        "subscriptions": len(subscriptions) if isinstance(subscriptions, list) else 0,
        "events": len(events) if isinstance(events, list) else 0,
        "database_url_present": bool(os.getenv("DATABASE_URL")),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
