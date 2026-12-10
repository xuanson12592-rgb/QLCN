#!/usr/bin/env python3
"""Ghi URL tunnel cong khai hien tai len tab 'Config'!A1 tren Google Sheet.

tunnel_keep.sh goi script nay moi khi tunnel tao URL moi — trang web doc
o nay (gviz) de biet endpoint hien tai ma khong can cai dat gi them.
"""

import os
import sys

BASE = os.path.dirname(os.path.abspath(__file__))
CONFIG_TAB = "Config"


def load_env():
    env = {}
    try:
        with open(os.path.join(BASE, ".env"), encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    env[k.strip()] = v.strip()
    except Exception:
        pass
    return env


def main(url):
    import gspread

    env = load_env()
    client = gspread.service_account(
        filename=os.path.join(BASE, "credentials.json")
    )
    ss = client.open_by_key(env.get("GOOGLE_SHEET_ID", "").strip())
    try:
        ws = ss.worksheet(CONFIG_TAB)
    except gspread.WorksheetNotFound:
        ws = ss.add_worksheet(title=CONFIG_TAB, rows=10, cols=5)
    current = ws.acell("A1").value or ""
    if current.strip() == url:
        print(f"Config!A1 da la {url}")
        return
    ws.update(values=[[url]], range_name="A1")
    print(f"Da ghi Config!A1 = {url}")


if __name__ == "__main__":
    main(sys.argv[1])
