import json
import os
import shutil
import subprocess
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any


HOST = "127.0.0.1"
PORT = 8765
ALLOWED_ORIGINS = {
    "https://service-guid-processor.onrender.com",
    "http://127.0.0.1:8000",
    "http://localhost:8000",
}


class TokenGenerationError(Exception):
    def __init__(self, status_code: int, detail: str) -> None:
        super().__init__(detail)
        self.status_code = status_code


def get_azure_access_token() -> str:
    azure_cli = shutil.which("az")
    if not azure_cli:
        raise TokenGenerationError(503, "Azure CLI is not installed or is not available on PATH.")

    command = [azure_cli, "account", "get-access-token", "--resource-type", "oss-rdbms", "--output", "json"]
    command_env = None
    if os.name == "nt" and azure_cli.lower().endswith((".cmd", ".bat")):
        cli_python = os.path.abspath(os.path.join(os.path.dirname(azure_cli), os.pardir, "python.exe"))
        if os.path.isfile(cli_python):
            command = [cli_python, "-IBm", "azure.cli", *command[1:]]
            command_env = os.environ.copy()
            command_env["AZ_INSTALLER"] = "MSI"

    startup_info = None
    creation_flags = 0
    if os.name == "nt":
        startup_info = subprocess.STARTUPINFO()
        startup_info.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startup_info.wShowWindow = subprocess.SW_HIDE
        creation_flags = subprocess.CREATE_NO_WINDOW

    try:
        result = subprocess.run(
            command,
            env=command_env,
            capture_output=True,
            text=True,
            timeout=30,
            check=False,
            startupinfo=startup_info,
            creationflags=creation_flags,
        )
    except subprocess.TimeoutExpired as exc:
        raise TokenGenerationError(504, "Azure CLI token generation timed out.") from exc
    except OSError as exc:
        raise TokenGenerationError(503, "Could not start Azure CLI on this computer.") from exc

    if result.returncode:
        raise TokenGenerationError(
            502,
            "Azure CLI could not generate a token. Sign in to the intended Azure account on this PC and try again.",
        )

    try:
        data: Any = json.loads(result.stdout)
    except ValueError as exc:
        raise TokenGenerationError(502, "Azure CLI returned an invalid response.") from exc

    access_token = data.get("accessToken") if isinstance(data, dict) else None
    if not isinstance(access_token, str) or not access_token:
        raise TokenGenerationError(502, "Azure CLI response did not contain an access token.")
    return access_token


class TokenHelperHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:
        if sys.stderr is not None:
            super().log_message(format, *args)

    def _valid_host(self) -> bool:
        return self.headers.get("Host", "").lower() == f"{HOST}:{self.server.server_port}"

    def _send_json(
        self,
        status_code: int,
        data: dict[str, str],
        origin: str = "",
    ) -> None:
        body = json.dumps(data).encode("utf-8")
        self.send_response(status_code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        if origin in ALLOWED_ORIGINS:
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Access-Control-Allow-Private-Network", "true")
            self.send_header("Vary", "Origin")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        if not self._valid_host():
            self._send_json(403, {"detail": "Requests must use the loopback helper address."})
            return
        if self.path != "/health":
            self._send_json(404, {"detail": "Not found."})
            return
        self._send_json(200, {"status": "ok"})

    def do_OPTIONS(self) -> None:
        origin = self.headers.get("Origin", "")
        valid_preflight = (
            self._valid_host()
            and self.path == "/api/azure-token"
            and origin in ALLOWED_ORIGINS
            and self.headers.get("Access-Control-Request-Method", "").upper() == "POST"
        )
        if not valid_preflight:
            self._send_json(403, {"detail": "This website is not allowed to use the local token helper."})
            return

        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", origin)
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Max-Age", "600")
        self.send_header("Vary", "Origin")
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_POST(self) -> None:
        origin = self.headers.get("Origin", "")
        if not self._valid_host() or origin not in ALLOWED_ORIGINS:
            self._send_json(403, {"detail": "This website is not allowed to use the local token helper."})
            return
        if self.path != "/api/azure-token":
            self._send_json(404, {"detail": "Not found."}, origin)
            return
        if self.headers.get("Transfer-Encoding") or self.headers.get("Content-Length", "0") not in {"", "0"}:
            self.close_connection = True
            self._send_json(400, {"detail": "The token request must not include a body."}, origin)
            return
        try:
            access_token = get_azure_access_token()
        except TokenGenerationError as exc:
            self._send_json(exc.status_code, {"detail": str(exc)}, origin)
            return
        self._send_json(200, {"access_token": access_token}, origin)


def create_server(port: int = PORT) -> ThreadingHTTPServer:
    return ThreadingHTTPServer((HOST, port), TokenHelperHandler)


def main() -> None:
    server = create_server()
    if sys.stdout is not None:
        print(f"Azure token helper listening at http://{HOST}:{server.server_port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
