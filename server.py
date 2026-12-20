#!/usr/bin/env python3
"""Local CRM API and static server. Uses only Python standard library."""
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
import json

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
FILES = {"clients": DATA / "clients.json", "orders": DATA / "orders.json", "expenses": DATA / "expenses.json", "incomes": DATA / "incomes.json"}

class Handler(SimpleHTTPRequestHandler):
    # Use explicit HTTP/1.1 for the reverse-proxy live-preview layer.
    protocol_version = "HTTP/1.1"

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def _json(self, value, status=200):
        body = json.dumps(value, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        length = int(self.headers.get("Content-Length", "0"))
        if length > 100_000:
            raise ValueError("Слишком большой запрос")
        obj = json.loads(self.rfile.read(length).decode("utf-8"))
        if not isinstance(obj, dict):
            raise ValueError("Ожидался объект")
        return obj

    def _save(self, key, rows):
        tmp = FILES[key].with_suffix(".tmp")
        tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        tmp.replace(FILES[key])

    def do_GET(self):
        if self.path.startswith("/.git"):
            self._json({"error": "Not found"}, 404)
            return
        if self.path in ("/api/clients", "/api/orders", "/api/expenses", "/api/incomes"):
            key = self.path.rsplit("/", 1)[1]
            try:
                self._json(json.loads(FILES[key].read_text(encoding="utf-8")))
            except (OSError, json.JSONDecodeError):
                self._json({"error": "Не удалось прочитать базу"}, 500)
            return
        if self.path == "/api/health":
            self._json({"ok": True})
            return
        super().do_GET()

    def do_POST(self):
        key = {"/api/clients": "clients", "/api/orders": "orders", "/api/expenses": "expenses", "/api/incomes": "incomes"}.get(self.path)
        if not key:
            self._json({"error": "Неизвестный адрес"}, 404)
            return
        try:
            item = self._body()
            rows = json.loads(FILES[key].read_text(encoding="utf-8"))
            item["id"] = max((r.get("id", 0) for r in rows), default=0) + 1
            rows.append(item)
            self._save(key, rows)
            self._json(item, 201)
        except (ValueError, TypeError, OSError, json.JSONDecodeError) as exc:
            self._json({"error": str(exc)}, 400)

    def do_PUT(self):
        parts = self.path.strip("/").split("/")
        if len(parts) != 3 or parts[:2] != ["api", "clients"]:
            self._json({"error": "Неизвестный адрес"}, 404)
            return
        try:
            client_id = int(parts[2])
            patch = self._body()
            rows = json.loads(FILES["clients"].read_text(encoding="utf-8"))
            client = next((r for r in rows if r.get("id") == client_id), None)
            if client is None:
                self._json({"error": "Клиент не найден"}, 404)
                return
            client.update(patch)
            self._save("clients", rows)
            self._json(client)
        except (ValueError, TypeError, OSError, json.JSONDecodeError) as exc:
            self._json({"error": str(exc)}, 400)

    def log_message(self, fmt, *args):
        print("%s - %s" % (self.address_string(), fmt % args))

if __name__ == "__main__":
    DATA.mkdir(exist_ok=True)
    for path in FILES.values():
        if not path.exists():
            path.write_text("[]\n", encoding="utf-8")
    print("CRM listening on 0.0.0.0:8000")
    ThreadingHTTPServer(("0.0.0.0", 8000), Handler).serve_forever()
