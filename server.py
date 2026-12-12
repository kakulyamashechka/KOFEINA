import json
import os
import re
import subprocess
import sys
import threading
import uuid
from datetime import datetime, timedelta, timezone
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path


ROOT = Path(__file__).resolve().parent
SITE = ROOT / "site"
DATABASE = ROOT / "data" / "coffee.accdb"
BRANCHES = json.loads((SITE / "branches.json").read_text(encoding="utf-8"))
NOVOSIBIRSK = timezone(timedelta(hours=7))
PORT = 8765


class StorageError(Exception):
    pass


class AccessStorage:
    def __init__(self):
        if os.name != "nt":
            raise StorageError("Для записи в Microsoft Access запустите проект на Windows.")

        self.write_lock = threading.Lock()
        DATABASE.parent.mkdir(exist_ok=True)
        windows = Path(os.environ["SystemRoot"])
        errors = []
        for directory in ("Sysnative", "System32", "SysWOW64"):
            executable = windows / directory / "WindowsPowerShell" / "v1.0" / "powershell.exe"
            if executable.is_file():
                self.executable = executable
                try:
                    self.run("Initialize")
                    return
                except StorageError as error:
                    errors.append(str(error))
        details = "\n".join(dict.fromkeys(errors))
        raise StorageError(f"Не удалось открыть базу Access.\n{details}")

    def run(self, operation, booking=None):
        data = json.dumps(booking, ensure_ascii=False) if booking is not None else ""
        try:
            result = subprocess.run(
                [
                    str(self.executable), "-NoProfile", "-NonInteractive",
                    "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "access.ps1"),
                    "-Operation", operation, "-DatabasePath", str(DATABASE),
                ],
                input=data, encoding="utf-8", errors="replace", capture_output=True,
                timeout=25, check=False,
            )
        except (OSError, subprocess.TimeoutExpired) as error:
            raise StorageError(f"Не удалось выполнить обработчик Access: {error}") from error

        if result.returncode:
            raise StorageError(result.stderr.strip() or f"Access завершился с кодом {result.returncode}.")
        return result.stdout.strip()

    def save(self, booking):
        with self.write_lock:
            result = self.run("Save", booking)
        if not result.isdecimal():
            raise StorageError("Access не вернул номер заявки.")
        return int(result)


def validate_booking(payload):
    field_names = ("guestName", "phone", "branch", "date", "time", "guests", "requestKey")
    if not isinstance(payload, dict) or any(
        not isinstance(payload.get(name), str) for name in field_names
    ):
        raise ValueError("Заполните все поля формы.")

    name = payload["guestName"].strip()
    if not name.isprintable() or not 1 <= len(name.encode("utf-16-le")) // 2 <= 80:
        raise ValueError("Укажите имя длиной до 80 символов.")

    phone = payload["phone"].strip()
    if not re.fullmatch(r"\+?[0-9 ()-]{7,32}", phone) or not 7 <= len(re.findall(r"[0-9]", phone)) <= 15:
        raise ValueError("Проверьте номер телефона.")

    branch = payload["branch"]
    if branch not in BRANCHES:
        raise ValueError("Выберите кофейню из списка.")

    try:
        visit = datetime.strptime(f"{payload['date']} {payload['time']}", "%Y-%m-%d %H:%M")
    except ValueError as error:
        raise ValueError("Укажите дату и время посещения.") from error
    now = datetime.now(NOVOSIBIRSK)
    if visit.replace(tzinfo=NOVOSIBIRSK) <= now:
        raise ValueError("Выберите дату и время в будущем по Новосибирску.")

    guests = payload["guests"]
    if not re.fullmatch(r"[1-9][0-9]?", guests):
        raise ValueError("Укажите количество гостей от 1 до 99.")

    try:
        request_key = str(uuid.UUID(payload["requestKey"]))
    except ValueError as error:
        raise ValueError("Обновите страницу и повторите отправку.") from error

    return {
        "requestKey": request_key,
        "guestName": name,
        "phone": phone,
        "branch": branch,
        "visitAt": visit.isoformat(sep=" ", timespec="minutes"),
        "guests": int(guests),
        "submittedAt": now.replace(tzinfo=None).isoformat(sep=" ", timespec="seconds"),
        "status": "Новая",
    }


class CafeHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, storage, **kwargs):
        self.storage = storage
        super().__init__(*args, directory=str(SITE), **kwargs)

    def json_response(self, status, data):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def valid_host(self):
        return self.headers.get("Host") in {f"127.0.0.1:{PORT}", f"localhost:{PORT}"}

    def send_head(self):
        if not self.valid_host():
            self.send_error(403)
            return None
        if self.path == "/":
            self.path = "/o-nas.html"
        return super().send_head()

    def list_directory(self, path):
        self.send_error(404)
        return None

    def do_POST(self):
        if not self.valid_host():
            self.json_response(403, {"error": "Откройте сайт через локальный адрес."})
            return
        if self.path != "/api/bookings":
            self.json_response(404, {"error": "Страница не найдена."})
            return
        if self.headers.get_content_type() != "application/json":
            self.json_response(415, {"error": "Форма отправила данные в неверном формате."})
            return

        length = self.headers.get("Content-Length", "")
        if not re.fullmatch(r"[0-9]{1,4}", length) or not 0 < int(length) <= 4096:
            self.json_response(400, {"error": "Форма отправила данные в неверном формате."})
            return

        try:
            payload = json.loads(self.rfile.read(int(length)).decode("utf-8"))
        except (ValueError, RecursionError):
            self.json_response(400, {"error": "Форма отправила данные в неверном формате."})
            return

        try:
            booking = validate_booking(payload)
        except ValueError as error:
            self.json_response(400, {"error": str(error)})
            return

        try:
            booking_id = self.storage.save(booking)
        except StorageError as error:
            self.log_error("Access: %s", error)
            self.json_response(503, {"error": "Не удалось подтвердить сохранение. Повторите отправку."})
            return

        self.json_response(201, {"id": booking_id})


def main():
    try:
        storage = AccessStorage()
        handler = partial(CafeHandler, storage=storage)
        with ThreadingHTTPServer(("127.0.0.1", PORT), handler) as server:
            print(f"Сайт: http://127.0.0.1:{PORT}/", flush=True)
            print(f"Бронирование: http://127.0.0.1:{PORT}/zabronirovat-stolik.html", flush=True)
            print(f"База Access: {DATABASE}", flush=True)
            server.serve_forever()
    except KeyboardInterrupt:
        return 0
    except (OSError, StorageError) as error:
        print(error, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
