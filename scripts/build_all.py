"""Orchestrate full build of 12_gemini_keyword_hub and update data/health.json."""

from __future__ import annotations

import json
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import build_hub_site
import build_order_pack


def write_health(pages_count: int, zip_bytes: int) -> Path:
    data_dir = ROOT / "data"
    data_dir.mkdir(parents=True, exist_ok=True)
    tz_th = timezone(timedelta(hours=7))
    payload = {
        "schema_version": "1.0",
        "project_id": "12_gemini_keyword_hub",
        "name": "PromptCraft TH (/k/<keyword> Passive Income Hub)",
        "kind": "ecommerce_studio",
        "status": "idle",
        "updated_at": datetime.now(tz_th).isoformat(timespec="seconds"),
        "metrics": {
            "runs_today": 1,
            "errors_today": 0,
            "revenue_thb": 0.0,
            "api_cost_usd": 0.0,
            "keyword_pages": pages_count,
            "order_pack_zip_bytes": zip_bytes,
        },
        "endpoints": {
            "dashboard_url": "https://chaibancha.github.io/gemini-solopreneur-hub/",
            "health_url": "",
        },
        "notes": "Static /k/<keyword> hub + Gumroad ORDER Pro Kit v1.0 ready.",
    }
    hp = data_dir / "health.json"
    hp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return hp


def main() -> None:
    pages = build_hub_site.build_site()
    zip_path = build_order_pack.build_pack()
    health_path = write_health(len(pages), zip_path.stat().st_size)
    print(f"OK built {len(pages)} HTML pages")
    print(f"OK built ZIP: {zip_path} ({zip_path.stat().st_size:,} bytes)")
    print(f"OK wrote health: {health_path}")


if __name__ == "__main__":
    main()
