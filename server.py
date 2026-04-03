from __future__ import annotations

import json
import mimetypes
import os
import ssl
from datetime import datetime, timezone
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlencode, urlparse
from urllib.request import Request, urlopen


ROOT = Path(__file__).parent
PUBLIC_DIR = ROOT / "public"
DATA_DIR = ROOT / "data"
DATA_FILE = DATA_DIR / "risks.json"
SUPABASE_URL = os.environ.get("SUPABASE_URL", "").rstrip("/")
SUPABASE_KEY = os.environ.get("SUPABASE_SERVICE_ROLE_KEY") or os.environ.get("SUPABASE_ANON_KEY", "")
SUPABASE_TABLE = os.environ.get("SUPABASE_TABLE", "risks")
USE_SUPABASE = bool(SUPABASE_URL and SUPABASE_KEY)
SSL_CONTEXT = ssl.create_default_context()


def ensure_data_file() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    if not DATA_FILE.exists():
        seed_path = DATA_DIR / "risks.seed.json"
        if seed_path.exists():
            DATA_FILE.write_text(seed_path.read_text(encoding="utf-8"), encoding="utf-8")
        else:
            DATA_FILE.write_text("[]\n", encoding="utf-8")


def supabase_request(method: str, path: str, *, query: dict | None = None, payload: object | None = None, prefer: str | None = None) -> object:
    params = urlencode(query or {}, quote_via=quote)
    url = f"{SUPABASE_URL}/rest/v1/{path}"
    if params:
        url = f"{url}?{params}"

    body = None if payload is None else json.dumps(payload).encode("utf-8")
    request = Request(url=url, method=method, data=body)
    request.add_header("apikey", SUPABASE_KEY)
    request.add_header("Authorization", f"Bearer {SUPABASE_KEY}")
    request.add_header("Accept", "application/json")
    if payload is not None:
        request.add_header("Content-Type", "application/json")
    if prefer:
        request.add_header("Prefer", prefer)

    try:
        with urlopen(request, context=SSL_CONTEXT) as response:
            raw = response.read().decode("utf-8")
            return json.loads(raw) if raw else []
    except HTTPError as exc:
        detail = exc.read().decode("utf-8")
        raise RuntimeError(detail or str(exc)) from exc
    except URLError as exc:
        raise RuntimeError(str(exc)) from exc


def load_risks() -> list[dict]:
    if USE_SUPABASE:
        result = supabase_request(
            "GET",
            SUPABASE_TABLE,
            query={"select": "*", "order": "createdAt.asc"},
        )
        return result if isinstance(result, list) else []
    ensure_data_file()
    with DATA_FILE.open("r", encoding="utf-8") as fh:
        return json.load(fh)


def save_risks(risks: list[dict]) -> None:
    if USE_SUPABASE:
        raise RuntimeError("save_risks is not used in Supabase mode")
    ensure_data_file()
    with DATA_FILE.open("w", encoding="utf-8") as fh:
        json.dump(risks, fh, indent=2)
        fh.write("\n")


def json_body(handler: BaseHTTPRequestHandler) -> dict:
    length = int(handler.headers.get("Content-Length", "0"))
    raw = handler.rfile.read(length) if length else b"{}"
    return json.loads(raw.decode("utf-8") or "{}")


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def next_risk_id(risks: list[dict]) -> str:
    year = datetime.now().year
    prefix = f"PVR-{year}-"
    used = []
    for risk in risks:
        risk_id = str(risk.get("id", ""))
        if risk_id.startswith(prefix):
            suffix = risk_id.replace(prefix, "", 1)
            if suffix.isdigit():
                used.append(int(suffix))
    next_num = (max(used) if used else 0) + 1
    return f"{prefix}{next_num:03d}"


def normalize_payload(payload: dict, existing: dict | None = None, risks: list[dict] | None = None) -> dict:
    existing = existing or {}
    risks = risks or []
    timestamp = now_iso()
    title = str(payload.get("title", "")).strip()
    if not title:
        raise ValueError("Title is required")

    likelihood = int(payload.get("likelihood", existing.get("likelihood", 3) or 3))
    impact = int(payload.get("impact", existing.get("impact", 3) or 3))
    progress = int(payload.get("progress", existing.get("progress", 0) or 0))

    likelihood = min(max(likelihood, 1), 5)
    impact = min(max(impact, 1), 5)
    progress = min(max(progress, 0), 100)

    created_at = existing.get("createdAt", timestamp)
    risk_id = existing.get("id") or next_risk_id(risks)

    return {
        "id": risk_id,
        "title": title,
        "desc": str(payload.get("desc", "")).strip(),
        "category": str(payload.get("category", "")).strip(),
        "owner": str(payload.get("owner", "")).strip(),
        "likelihood": likelihood,
        "impact": impact,
        "mitigation": str(payload.get("mitigation", "")).strip(),
        "progress": progress,
        "status": str(payload.get("status", existing.get("status", "Open")) or "Open").strip() or "Open",
        "dueDate": str(payload.get("dueDate", "")).strip(),
        "reg": str(payload.get("reg", "")).strip(),
        "createdAt": created_at,
        "updatedAt": timestamp,
    }


class RiskTrackerHandler(BaseHTTPRequestHandler):
    server_version = "RiskTracker/1.0"

    def do_OPTIONS(self) -> None:
        self.send_response(HTTPStatus.NO_CONTENT)
        self.send_cors_headers()
        self.end_headers()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/risks":
            self.send_json(load_risks())
            return
        self.serve_static(parsed.path)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path != "/api/risks":
            self.send_error(HTTPStatus.NOT_FOUND, "Not Found")
            return

        try:
            payload = json_body(self)
            risks = load_risks()
            risk = normalize_payload(payload, risks=risks)
            if USE_SUPABASE:
                inserted = supabase_request(
                    "POST",
                    SUPABASE_TABLE,
                    payload=risk,
                    prefer="return=representation",
                )
                risk = inserted[0] if isinstance(inserted, list) and inserted else risk
            else:
                risks.append(risk)
                save_risks(risks)
            self.send_json(risk, status=HTTPStatus.CREATED)
        except (ValueError, RuntimeError) as exc:
            self.send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def do_PUT(self) -> None:
        parsed = urlparse(self.path)
        if not parsed.path.startswith("/api/risks/"):
            self.send_error(HTTPStatus.NOT_FOUND, "Not Found")
            return

        risk_id = parsed.path.rsplit("/", 1)[-1]
        risks = load_risks()
        index = next((i for i, item in enumerate(risks) if str(item.get("id")) == risk_id), None)
        if index is None:
            self.send_json({"error": "Risk not found"}, status=HTTPStatus.NOT_FOUND)
            return

        try:
            payload = json_body(self)
            updated_risk = normalize_payload(payload, existing=risks[index], risks=risks)
            if USE_SUPABASE:
                updated = supabase_request(
                    "PATCH",
                    SUPABASE_TABLE,
                    query={"id": f"eq.{risk_id}", "select": "*"},
                    payload=updated_risk,
                    prefer="return=representation",
                )
                self.send_json(updated[0] if isinstance(updated, list) and updated else updated_risk)
            else:
                risks[index] = updated_risk
                save_risks(risks)
                self.send_json(risks[index])
        except (ValueError, RuntimeError) as exc:
            self.send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        if not parsed.path.startswith("/api/risks/"):
            self.send_error(HTTPStatus.NOT_FOUND, "Not Found")
            return

        risk_id = parsed.path.rsplit("/", 1)[-1]
        risks = load_risks()
        updated = [item for item in risks if str(item.get("id")) != risk_id]
        if len(updated) == len(risks):
            self.send_json({"error": "Risk not found"}, status=HTTPStatus.NOT_FOUND)
            return

        if USE_SUPABASE:
            try:
                supabase_request("DELETE", SUPABASE_TABLE, query={"id": f"eq.{risk_id}"}, prefer="return=minimal")
                self.send_json({"ok": True})
            except RuntimeError as exc:
                self.send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)
        else:
            save_risks(updated)
            self.send_json({"ok": True})

    def serve_static(self, path: str) -> None:
        requested = path if path not in ("", "/") else "/index.html"
        file_path = (PUBLIC_DIR / requested.lstrip("/")).resolve()

        if not str(file_path).startswith(str(PUBLIC_DIR.resolve())) or not file_path.exists() or file_path.is_dir():
            file_path = PUBLIC_DIR / "index.html"

        content_type, _ = mimetypes.guess_type(str(file_path))
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type or "text/html; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(file_path.read_bytes())

    def send_json(self, payload: object, status: HTTPStatus = HTTPStatus.OK) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_cors_headers(self) -> None:
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def log_message(self, format: str, *args: object) -> None:
        return


def main() -> None:
    if not USE_SUPABASE:
        ensure_data_file()
    port = int(os.environ.get("PORT", "8000"))
    host = os.environ.get("HOST", "127.0.0.1")
    if os.environ.get("RENDER"):
        host = "0.0.0.0"
    server = ThreadingHTTPServer((host, port), RiskTrackerHandler)
    print(f"PV Risk Tracker running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()

