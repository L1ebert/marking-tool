# -*- coding: utf-8 -*-
"""Подключение к общей базе на Google Диске.

Программа держит этот же код у себя, чтобы обновление одного файла не отключало облако.
Рабочие SQLite сюда не входят и на Google Диск не копируются.
В таблицу не пишутся ключи подписи, PIN, токены Честного знака и токены Google.
"""
import base64
import hashlib
import json
import os
import re
import secrets
import socket
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

CLOUD_SHEETS = (
    "Организации",
    "Склады",
    "Товарные группы",
    "Нумерация документов",
    "Вывод из оборота",
    "Отправленные документы",
    "Коды маркировки",
    "Журнал операций",
    "Пользователи",
    "История изменений",
    "Резервирование номеров",
)

CLOUD_HEADERS = {
    "Организации": ["ИНН", "Название", "КПП", "Дата изменения"],
    "Склады": ["ФИАС ID", "Название", "ИНН", "Дата изменения"],
    "Товарные группы": ["Код", "Название"],
    "Нумерация документов": [
        "ИНН организации", "Товарная группа", "Последний использованный номер", "Следующий номер",
        "Дата изменения", "Пользователь", "Компьютер", "Статус",
    ],
    "Вывод из оборота": [
        "Идентификатор операции", "Номер документа", "Дата документа", "Дата вывода", "ИНН", "КПП",
        "ФИАС ID склада", "Товарная группа", "Причина", "Первичный документ", "Кодов", "Штук",
        "Документ ЧЗ", "Статус", "Ошибка", "Пользователь", "Компьютер", "Дата операции",
    ],
    "Отправленные документы": [
        "Идентификатор операции", "Номер документа", "Дата документа", "ИНН", "Товарная группа",
        "Документ ЧЗ", "Статус", "Пользователь", "Компьютер", "Дата операции",
    ],
    "Коды маркировки": [
        "Код", "Номер документа", "Дата списания", "Пользователь", "Статус", "Компьютер", "ИНН", "Товарная группа",
    ],
    "Журнал операций": ["Дата", "Операция", "Пользователь", "Компьютер", "Подробности"],
    "Пользователи": ["Почта", "Имя", "Компьютер", "Дата входа"],
    "История изменений": ["Дата", "Лист", "Что изменено", "Пользователь", "Компьютер"],
    "Резервирование номеров": [
        "Идентификатор операции", "ИНН", "Товарная группа", "Номер", "Статус", "Пользователь", "Компьютер", "Дата",
    ],
}

# Листы, которые обычный сотрудник не должен править руками. Защиту ставит Apps Script.
CLOUD_LOCKED_SHEETS = ("Нумерация документов", "Резервирование номеров", "Коды маркировки")

RESERVE_STATUSES = (
    "Зарезервирован", "Подписан", "Отправлен", "Принят ЧЗ", "Отклонён ЧЗ", "Отменён", "Требуется проверка",
)
# Эти статусы номер уже заняли. Повторно такой номер сами не выдаём.
HELD_STATUSES = ("Зарезервирован", "Подписан", "Отправлен", "Принят ЧЗ", "Отклонён ЧЗ", "Требуется проверка", "Отменён")

OAUTH_SCOPE = " ".join((
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
    "https://www.googleapis.com/auth/userinfo.email",
    "openid",
))
TOKEN_URL = "https://oauth2.googleapis.com/token"
AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
SHEETS_URL = "https://sheets.googleapis.com/v4/spreadsheets"
USERINFO_URL = "https://www.googleapis.com/oauth2/v2/userinfo"

_ID_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


class CloudError(Exception):
    """Облачная база не ответила или отказала. Текст можно показать человеку."""


def spreadsheet_id(url: str) -> str:
    text = (url or "").strip()
    found = _ID_RE.search(text)
    if found:
        return found.group(1)
    if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", text):
        return text
    return ""


def computer_name() -> str:
    try:
        return socket.gethostname() or "компьютер"
    except OSError:
        return "компьютер"


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _b64url(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")


class CloudStore:
    """Локальные настройки облака, вход Google и вызовы таблицы. Секреты лежат только в папке программы."""

    def __init__(self, home: Path, protect: Callable[[str], str], unprotect: Callable[[str], str]):
        self.home = Path(home)
        self.protect = protect
        self.unprotect = unprotect
        self.path = self.home / "cloud_db.json"
        self.queue_path = self.home / "cloud_queue.json"
        self.lock = threading.Lock()
        self.syncing = False
        self.last_error = ""
        self._mem: Dict[str, Any] = {}

    def _read(self) -> Dict[str, Any]:
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def _write(self, data: Dict[str, Any]) -> None:
        self.home.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.path)

    def config(self) -> Dict[str, Any]:
        data = self._read()
        return {
            "spreadsheet_url": str(data.get("spreadsheet_url") or ""),
            "spreadsheet_id": str(data.get("spreadsheet_id") or spreadsheet_id(str(data.get("spreadsheet_url") or ""))),
            "script_url": str(data.get("script_url") or ""),
            "workplace": str(data.get("workplace") or computer_name()),
            "interval_min": _interval(data.get("interval_min")),
            "connected": bool(data.get("connected")),
            "last_sync": str(data.get("last_sync") or ""),
            "email": str(data.get("email") or ""),
            "client_id": str(data.get("client_id") or ""),
            "has_client": bool(data.get("client_id") and data.get("client_secret")),
            "has_token": bool(data.get("refresh_token") or data.get("access_token")),
            "has_key": bool(data.get("script_key")),
        }

    def save_public(self, **fields: Any) -> Dict[str, Any]:
        with self.lock:
            data = self._read()
            for key in ("spreadsheet_url", "script_url", "workplace"):
                if key in fields and fields[key] is not None:
                    data[key] = str(fields[key]).strip()
            if "interval_min" in fields:
                data["interval_min"] = _interval(fields["interval_min"])
            if "spreadsheet_url" in fields:
                data["spreadsheet_id"] = spreadsheet_id(str(fields["spreadsheet_url"]))
            if "script_key" in fields and fields.get("script_key") is not None:
                key = str(fields.get("script_key") or "").strip()
                data["script_key"] = self.protect(key) if key else ""
            if fields.get("client_id"):
                data["client_id"] = str(fields["client_id"]).strip()
            if fields.get("client_secret"):
                data["client_secret"] = self.protect(str(fields["client_secret"]).strip())
            self._write(data)
        return self.config()

    def load_client_file(self, path: str) -> Dict[str, Any]:
        try:
            raw = json.loads(Path(path).read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            raise CloudError("Файл клиента Google не прочитан.") from exc
        block = raw.get("installed") or raw.get("web") or raw
        client_id = str(block.get("client_id") or "").strip()
        secret = str(block.get("client_secret") or "").strip()
        if not client_id or not secret:
            raise CloudError("В файле нет client_id и client_secret. Нужен клиент типа «Компьютер».")
        return self.save_public(client_id=client_id, client_secret=secret)

    def _secret(self, data: Dict[str, Any], key: str) -> str:
        value = str(data.get(key) or "")
        if not value:
            return ""
        if value.startswith(("dpapi:", "b64:")):
            return self.unprotect(value)
        return value

    def disconnect(self) -> None:
        with self.lock:
            data = self._read()
            for key in ("access_token", "refresh_token", "token_until", "email", "connected"):
                data.pop(key, None)
            data["connected"] = False
            self._write(data)
        self.last_error = ""

    def pending(self) -> List[Dict[str, Any]]:
        try:
            data = json.loads(self.queue_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return []
        return data if isinstance(data, list) else []

    def _save_pending(self, rows: List[Dict[str, Any]]) -> None:
        self.home.mkdir(parents=True, exist_ok=True)
        tmp = self.queue_path.with_suffix(".tmp")
        tmp.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, self.queue_path)

    def enqueue(self, item: Dict[str, Any]) -> None:
        with self.lock:
            rows = self.pending()
            op_id = str(item.get("op_id") or "")
            action = str(item.get("action") or "")
            if op_id and any(r.get("op_id") == op_id and r.get("action") == action for r in rows):
                return
            rows.append(item)
            self._save_pending(rows)

    def indicator(self) -> Tuple[str, str]:
        """Цвет и подпись: green, yellow, red, orange."""
        cfg = self.config()
        if self.syncing:
            return "yellow", "Облако: синхронизация"
        if self.pending():
            return "orange", "Облако: есть неотправленные изменения"
        if cfg["connected"] and not self.last_error:
            return "green", "Облако: подключено"
        if cfg["spreadsheet_id"] or cfg["has_token"]:
            return "red", "Облако: нет подключения"
        return "red", "Облако: не подключено"

    def cloud_mode(self) -> bool:
        cfg = self.config()
        return bool(cfg["connected"] and cfg["script_url"] and cfg["has_key"])

    # ── вход Google ──
    def login(self, open_browser: Optional[Callable[[str], None]] = None, timeout: float = 180.0) -> str:
        data = self._read()
        client_id = str(data.get("client_id") or "")
        secret = self._secret(data, "client_secret")
        if not client_id or not secret:
            raise CloudError("Сначала укажите файл клиента Google из Google Cloud.")
        verifier = _b64url(secrets.token_bytes(32))
        challenge = _b64url(hashlib.sha256(verifier.encode("ascii")).digest())
        state = secrets.token_urlsafe(16)
        box: Dict[str, str] = {}

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):  # noqa: N802
                parsed = urllib.parse.urlparse(self.path)
                query = urllib.parse.parse_qs(parsed.query)
                if query.get("state", [""])[0] != state:
                    self._reply("Вход не подтверждён.")
                    return
                if query.get("error"):
                    box["error"] = query.get("error", ["отказ"])[0]
                    self._reply("Вход отклонён. Можно закрыть это окно.")
                    return
                box["code"] = query.get("code", [""])[0]
                self._reply("Вход выполнен. Можно закрыть это окно и вернуться в программу.")

            def _reply(self, text: str) -> None:
                body = f"<html><body><p>{text}</p></body></html>".encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *_args):
                return

        server = HTTPServer(("127.0.0.1", 0), Handler)
        port = server.server_address[1]
        redirect = f"http://127.0.0.1:{port}/"
        params = {
            "client_id": client_id,
            "redirect_uri": redirect,
            "response_type": "code",
            "scope": OAUTH_SCOPE,
            "access_type": "offline",
            "prompt": "consent",
            "state": state,
            "code_challenge": challenge,
            "code_challenge_method": "S256",
        }
        url = AUTH_URL + "?" + urllib.parse.urlencode(params)
        thread = threading.Thread(target=server.handle_request, daemon=True)
        thread.start()
        if open_browser:
            open_browser(url)
        else:
            import webbrowser
            webbrowser.open(url)
        deadline = time.time() + timeout
        while time.time() < deadline and "code" not in box and "error" not in box:
            time.sleep(0.2)
        server.server_close()
        if box.get("error"):
            raise CloudError("Google не разрешил вход.")
        if not box.get("code"):
            raise CloudError("Вход Google не завершён. Откройте ссылку ещё раз.")
        token = _token_request({
            "code": box["code"],
            "client_id": client_id,
            "client_secret": secret,
            "redirect_uri": redirect,
            "grant_type": "authorization_code",
            "code_verifier": verifier,
        })
        self._store_token(token)
        email = self._email()
        return email

    def _store_token(self, token: Dict[str, Any]) -> None:
        with self.lock:
            data = self._read()
            if token.get("access_token"):
                data["access_token"] = self.protect(str(token["access_token"]))
            if token.get("refresh_token"):
                data["refresh_token"] = self.protect(str(token["refresh_token"]))
            data["token_until"] = time.time() + int(token.get("expires_in") or 3500) - 60
            self._write(data)

    def _access_token(self) -> str:
        data = self._read()
        access = self._secret(data, "access_token")
        until = float(data.get("token_until") or 0)
        if access and time.time() < until:
            return access
        refresh = self._secret(data, "refresh_token")
        client_id = str(data.get("client_id") or "")
        secret = self._secret(data, "client_secret")
        if not refresh or not client_id or not secret:
            raise CloudError("Нет входа Google. Нажмите «Подключиться» и войдите.")
        token = _token_request({
            "refresh_token": refresh,
            "client_id": client_id,
            "client_secret": secret,
            "grant_type": "refresh_token",
        })
        self._store_token(token)
        return self._secret(self._read(), "access_token")

    def _email(self) -> str:
        try:
            info = _http_json("GET", USERINFO_URL, token=self._access_token())
        except CloudError:
            return ""
        email = str(info.get("email") or "")
        if email:
            with self.lock:
                data = self._read()
                data["email"] = email
                self._write(data)
        return email

    # ── таблица ──
    def create_database(self, title: str = "Маркировка — общая база") -> str:
        body = {"properties": {"title": title}, "sheets": [{"properties": {"title": name}} for name in CLOUD_SHEETS]}
        created = _http_json("POST", SHEETS_URL, token=self._access_token(), payload=body)
        sid = str(created.get("spreadsheetId") or "")
        if not sid:
            raise CloudError("Google не создал таблицу.")
        url = f"https://docs.google.com/spreadsheets/d/{sid}/edit"
        self.save_public(spreadsheet_url=url)
        self.ensure_structure()
        return url

    def ensure_structure(self) -> List[str]:
        """Добавляет недостающие листы и заголовки. Уже записанные строки не трогает и не удаляет."""
        sid = self.config()["spreadsheet_id"]
        if not sid:
            raise CloudError("Вставьте ссылку на Google Таблицу.")
        token = self._access_token()
        meta = _http_json("GET", f"{SHEETS_URL}/{sid}?fields=sheets.properties", token=token)
        have = {str(s.get("properties", {}).get("title") or "") for s in meta.get("sheets") or []}
        missing = [name for name in CLOUD_SHEETS if name not in have]
        if missing:
            _http_json("POST", f"{SHEETS_URL}/{sid}:batchUpdate", token=token, payload={
                "requests": [{"addSheet": {"properties": {"title": name}}} for name in missing]
            })
        added = []
        for name in CLOUD_SHEETS:
            rng = urllib.parse.quote(f"'{name}'!1:1")
            current = _http_json("GET", f"{SHEETS_URL}/{sid}/values/{rng}", token=token)
            values = current.get("values") or []
            if values and any(str(cell).strip() for cell in values[0]):
                continue
            header = CLOUD_HEADERS[name]
            _http_json(
                "PUT",
                f"{SHEETS_URL}/{sid}/values/{rng}?valueInputOption=RAW",
                token=token,
                payload={"values": [header]},
            )
            added.append(name)
        return added

    def check(self) -> str:
        cfg = self.config()
        if not cfg["spreadsheet_id"]:
            raise CloudError("Вставьте ссылку на Google Таблицу.")
        meta = _http_json(
            "GET",
            f"{SHEETS_URL}/{cfg['spreadsheet_id']}?fields=properties.title,sheets.properties.title",
            token=self._access_token(),
        )
        title = str((meta.get("properties") or {}).get("title") or "таблица")
        names = [str(s.get("properties", {}).get("title") or "") for s in meta.get("sheets") or []]
        missing = [name for name in CLOUD_SHEETS if name not in names]
        script = "обработчик номеров указан" if cfg["script_url"] and cfg["has_key"] else "обработчик номеров ещё не указан"
        if missing:
            return f"Таблица «{title}» открыта. Нет листов: {', '.join(missing)}. {script}."
        return f"Таблица «{title}» открыта, листы на месте. {script}."

    def connect(self) -> str:
        self.ensure_structure()
        text = self.check()
        with self.lock:
            data = self._read()
            data["connected"] = True
            data["last_sync"] = _now()
            self._write(data)
        self.last_error = ""
        if self.config()["script_url"] and self.config()["has_key"]:
            self.call("ensure", {})
        return text

    def call(self, action: str, payload: Dict[str, Any]) -> Dict[str, Any]:
        cfg = self.config()
        data = self._read()
        url = cfg["script_url"]
        key = self._secret(data, "script_key")
        if not url or not key:
            raise CloudError("Укажите адрес обработчика номеров и ключ подключения.")
        body = dict(payload)
        body["action"] = action
        body["key"] = key
        try:
            answer = _http_json("POST", url, payload=body, timeout=40)
        except CloudError as exc:
            self.last_error = str(exc)
            raise
        if not answer.get("ok"):
            raise CloudError(str(answer.get("error") or "Обработчик номеров отказал."))
        self.last_error = ""
        return answer

    def peek(self, inn: str, pg: str) -> Dict[str, Any]:
        return self.call("peek", {"inn": inn, "pg": pg})

    def reserve(self, inn: str, pg: str, op_id: str, user: str, computer: str) -> Dict[str, Any]:
        if not op_id:
            raise CloudError("Нет идентификатора операции.")
        return self.call("reserve", {
            "inn": inn, "pg": pg, "op_id": op_id, "user": user, "computer": computer,
        })

    def set_status(self, op_id: str, status: str) -> Dict[str, Any]:
        if status not in RESERVE_STATUSES:
            raise CloudError("Неизвестный статус резерва.")
        return self.call("status", {"op_id": op_id, "status": status})

    def raise_last(self, inn: str, pg: str, last: int, user: str, computer: str) -> Dict[str, Any]:
        return self.call("raise_last", {
            "inn": inn, "pg": pg, "last": int(last), "user": user, "computer": computer,
        })

    def set_next(self, inn: str, pg: str, nxt: int, user: str, computer: str, force: bool = False) -> Dict[str, Any]:
        return self.call("set_next", {
            "inn": inn, "pg": pg, "next": int(nxt), "user": user, "computer": computer, "force": bool(force),
        })

    def sync_queue(self) -> int:
        """Повторно отправляет очередь. Тот же идентификатор операции номер не меняет."""
        self.syncing = True
        sent = 0
        try:
            left = []
            for item in self.pending():
                try:
                    self.call(str(item.get("action") or ""), dict(item.get("payload") or {}))
                    sent += 1
                except CloudError:
                    left.append(item)
            self._save_pending(left)
            if not left:
                with self.lock:
                    data = self._read()
                    data["last_sync"] = _now()
                    if data.get("connected"):
                        self.last_error = ""
                    self._write(data)
            return sent
        finally:
            self.syncing = False

    def backup_local(self, files: List[Path]) -> Path:
        folder = self.home / ("cloud_backup_" + datetime.now().strftime("%Y%m%d_%H%M%S"))
        folder.mkdir(parents=True, exist_ok=True)
        for src in files:
            if src.is_file():
                (folder / src.name).write_bytes(src.read_bytes())
        return folder


def _interval(value: Any) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = 5
    return min(120, max(1, number))


def _token_request(fields: Dict[str, str]) -> Dict[str, Any]:
    raw = urllib.parse.urlencode(fields).encode("ascii")
    req = urllib.request.Request(TOKEN_URL, data=raw, method="POST")
    req.add_header("Content-Type", "application/x-www-form-urlencoded")
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        raise CloudError("Google не выдал вход. Проверьте клиент OAuth и повторите.") from exc
    except (urllib.error.URLError, TimeoutError, ValueError) as exc:
        raise CloudError("Нет связи с Google.") from exc
    if not data.get("access_token"):
        raise CloudError("Google не выдал вход.")
    return data


def _http_json(method: str, url: str, token: str = "", payload: Optional[Dict[str, Any]] = None,
               timeout: float = 30) -> Dict[str, Any]:
    body = None if payload is None else json.dumps(payload, ensure_ascii=False).encode("utf-8")
    last_error = "Нет связи с Google."
    for attempt in range(4):
        req = urllib.request.Request(url, data=body, method=method)
        if token:
            req.add_header("Authorization", "Bearer " + token)
        if body is not None:
            req.add_header("Content-Type", "application/json; charset=utf-8")
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8")
            if not raw:
                return {}
            data = json.loads(raw)
            return data if isinstance(data, dict) else {"ok": True, "data": data}
        except urllib.error.HTTPError as exc:
            last_error = f"Google ответил ошибкой {exc.code}."
            if exc.code in (429, 500, 503) and attempt < 3:
                time.sleep(1.5 * (attempt + 1))
                continue
            detail = ""
            try:
                detail = exc.read().decode("utf-8", "replace")[:300]
            except Exception:
                detail = ""
            raise CloudError(last_error + ((" " + detail) if detail else "")) from exc
        except (urllib.error.URLError, TimeoutError, ValueError) as exc:
            last_error = "Нет связи с Google."
            if attempt < 3:
                time.sleep(1.0 * (attempt + 1))
                continue
            raise CloudError(last_error) from exc
    raise CloudError(last_error)


class LocalCloud:
    """Тот же порядок выдачи номеров, что у Apps Script. Для проверки без аккаунта Google."""

    def __init__(self, key: str = "test-key"):
        self.key = key
        self.lock = threading.Lock()
        self.counters: Dict[Tuple[str, str], int] = {}
        self.ops: Dict[str, Dict[str, Any]] = {}
        self.sheets = {name: [list(CLOUD_HEADERS[name])] for name in CLOUD_SHEETS}

    def handle(self, req: Dict[str, Any]) -> Dict[str, Any]:
        if str(req.get("key") or "") != self.key:
            return {"ok": False, "error": "нет доступа"}
        action = str(req.get("action") or "")
        with self.lock:
            if action == "ensure":
                return {"ok": True, "sheets": list(CLOUD_SHEETS)}
            if action == "peek":
                return self._peek(req)
            if action == "reserve":
                return self._reserve(req)
            if action == "status":
                return self._status(req)
            if action == "raise_last":
                return self._raise(req)
            if action == "set_next":
                return self._set_next(req)
            return {"ok": False, "error": "неизвестное действие"}

    def _key(self, req: Dict[str, Any]) -> Tuple[str, str]:
        inn = re.sub(r"\D", "", str(req.get("inn") or ""))
        pg = str(req.get("pg") or "").strip()
        if not inn or not pg:
            raise CloudError("Нужны ИНН и товарная группа.")
        return inn, pg

    def _last(self, pair: Tuple[str, str]) -> int:
        return int(self.counters.get(pair) or 0)

    def _peek(self, req: Dict[str, Any]) -> Dict[str, Any]:
        try:
            pair = self._key(req)
        except CloudError as exc:
            return {"ok": False, "error": str(exc)}
        last = self._last(pair)
        return {"ok": True, "last": last, "next": last + 1, "inn": pair[0], "pg": pair[1]}

    def _reserve(self, req: Dict[str, Any]) -> Dict[str, Any]:
        op_id = str(req.get("op_id") or "").strip()
        if not op_id:
            return {"ok": False, "error": "нет идентификатора операции"}
        old = self.ops.get(op_id)
        if old:
            return {"ok": True, "number": old["number"], "status": old["status"], "op_id": op_id, "again": True}
        try:
            pair = self._key(req)
        except CloudError as exc:
            return {"ok": False, "error": str(exc)}
        number = self._last(pair) + 1
        self.counters[pair] = number
        row = {
            "number": number, "status": "Зарезервирован", "inn": pair[0], "pg": pair[1],
            "user": str(req.get("user") or ""), "computer": str(req.get("computer") or ""),
        }
        self.ops[op_id] = row
        return {"ok": True, "number": number, "status": row["status"], "op_id": op_id, "again": False,
                "last": number, "next": number + 1}

    def _status(self, req: Dict[str, Any]) -> Dict[str, Any]:
        op_id = str(req.get("op_id") or "")
        status = str(req.get("status") or "")
        row = self.ops.get(op_id)
        if not row:
            return {"ok": False, "error": "резерв не найден"}
        if status not in RESERVE_STATUSES:
            return {"ok": False, "error": "неизвестный статус"}
        row["status"] = status
        return {"ok": True, "number": row["number"], "status": status, "op_id": op_id}

    def _raise(self, req: Dict[str, Any]) -> Dict[str, Any]:
        try:
            pair = self._key(req)
            last = int(req.get("last"))
        except (CloudError, TypeError, ValueError) as exc:
            return {"ok": False, "error": str(exc) or "нет номера"}
        current = self._last(pair)
        if last > current:
            self.counters[pair] = last
            current = last
        return {"ok": True, "last": current, "next": current + 1}

    def _set_next(self, req: Dict[str, Any]) -> Dict[str, Any]:
        try:
            pair = self._key(req)
            nxt = int(req.get("next"))
        except (CloudError, TypeError, ValueError):
            return {"ok": False, "error": "нет номера"}
        if nxt < 1:
            return {"ok": False, "error": "номер должен быть больше нуля"}
        current = self._last(pair)
        if nxt <= current and not req.get("force"):
            return {"ok": False, "error": f"уже использован №{current}", "last": current, "next": current + 1}
        self.counters[pair] = nxt - 1
        return {"ok": True, "last": nxt - 1, "next": nxt}


def serve_local(cloud: LocalCloud, host: str = "127.0.0.1", port: int = 0) -> Tuple[HTTPServer, str]:
    class Handler(BaseHTTPRequestHandler):
        def do_POST(self):  # noqa: N802
            length = int(self.headers.get("Content-Length") or 0)
            raw = self.rfile.read(length) if length else b"{}"
            try:
                req = json.loads(raw.decode("utf-8"))
            except ValueError:
                req = {}
            answer = cloud.handle(req if isinstance(req, dict) else {})
            body = json.dumps(answer, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *_args):
            return

    server = HTTPServer((host, port), Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    url = f"http://{host}:{server.server_address[1]}/"
    return server, url


def new_op_id() -> str:
    return str(uuid.uuid4())
