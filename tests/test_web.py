from __future__ import annotations

import http.server
import json
import os
import socket
import subprocess
import sys
import threading
import time
import unittest
import urllib.request
from pathlib import Path

from tin_checker_web import create_app

ROOT = Path(__file__).resolve().parent.parent


def ping(port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/ping", timeout=1) as response:
            return json.load(response)["app"] == "TINChecker"
    except OSError:
        return False


def free_port() -> int:
    with socket.socket() as probe:
        probe.bind(("127.0.0.1", 0))
        return probe.getsockname()[1]


class ApiTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = create_app().test_client()

    def test_malformed_requests_get_a_json_error(self) -> None:
        for path, body in [
            ("single", "{"), ("single", "[]"), ("bulk", '{"entries": "x"}'),
            ("bulk", '{"entries": [1]}'), ("bulk", '{"entries": [{"countryCode": "DE", "values": "1"}]}'),
        ]:
            with self.subTest(path=path, body=body):
                response = self.client.post(f"/api/validate/{path}", data=body)
                self.assertEqual(response.status_code, 400)
                self.assertTrue(response.json["error"])

    def test_numbers_and_nulls_are_tolerated(self) -> None:
        response = self.client.post("/api/validate/single", json={"countryCode": "DE", "tin": 86095742719})
        self.assertTrue(response.json["isValid"])
        response = self.client.post(
            "/api/validate/bulk", json={"entries": [{"countryCode": "DE", "values": [86095742719, None, ""]}]}
        )
        self.assertEqual(response.json["summary"], {"total": 1, "valid": 1, "invalid": 0})

    def test_other_websites_cannot_shut_the_app_down(self) -> None:
        self.assertEqual(self.client.post("/api/shutdown").status_code, 403)
        self.assertEqual(self.client.post("/api/shutdown", headers={"X-TIN-Checker": "1"}).status_code, 200)


class DesktopTests(unittest.TestCase):
    def start(self, port: int) -> subprocess.Popen:
        env = {**os.environ, "TIN_CHECKER_PORT": str(port), "TIN_CHECKER_NO_BROWSER": "1"}
        process = subprocess.Popen(
            [sys.executable, "app.py"], cwd=ROOT, env=env,
            stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, text=True,
        )
        self.addCleanup(process.stderr.close)
        self.addCleanup(process.wait)
        self.addCleanup(process.kill)
        return process

    def wait_for(self, port: int) -> None:
        deadline = time.monotonic() + 20
        while not ping(port):
            self.assertLess(time.monotonic(), deadline, "the app did not start")
            time.sleep(0.1)

    def test_single_instance_and_shutdown(self) -> None:
        port = free_port()
        first = self.start(port)
        self.wait_for(port)
        self.assertEqual(self.start(port).wait(timeout=20), 0)
        self.assertIsNone(first.poll())
        request = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/shutdown", method="POST", headers={"X-TIN-Checker": "1"}
        )
        urllib.request.urlopen(request, timeout=5).close()
        self.assertEqual(first.wait(timeout=20), 0)

    def test_starts_when_another_program_uses_the_port(self) -> None:
        other = http.server.ThreadingHTTPServer(("127.0.0.1", 0), http.server.BaseHTTPRequestHandler)
        threading.Thread(target=other.serve_forever, daemon=True).start()
        self.addCleanup(other.server_close)
        self.addCleanup(other.shutdown)
        process = self.start(other.server_port)
        with self.assertRaises(subprocess.TimeoutExpired, msg="the app exited instead of using another port"):
            process.wait(timeout=5)


if __name__ == "__main__":
    unittest.main()
