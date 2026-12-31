"""
Local Browser Bridge Server for KENZEN SeaArt Helper v5.4.0
Runs a lightweight loopback-only (127.0.0.1) HTTP server so the companion
userscript (KENZEN_js/kenzen_bridge.user.js) running in Chromium or Firefox
can receive Positive + Negative prompts with a single click and inject them
directly into Stable Diffusion WebUI (A1111 / Forge / reForge / SD.Next)
or SeaArt.
"""

import json
import threading
import time
import uuid
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Callable, Dict, Optional
from urllib.parse import parse_qs, urlparse


DEFAULT_BRIDGE_HOST = "127.0.0.1"
DEFAULT_BRIDGE_PORT = 17865
VALID_TARGETS = ("auto", "sd-webui", "seaart")


class _ReusableThreadingHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True


class PromptBridgeServer:
    """Thread-safe loopback HTTP bridge between KENZEN SeaArt Helper and browser userscript."""

    def __init__(
        self,
        host: str = DEFAULT_BRIDGE_HOST,
        port: int = DEFAULT_BRIDGE_PORT,
        app_version: str = "5.4.0",
        on_ack: Optional[Callable[[int, str, bool, bool, bool, bool, str], None]] = None,
    ):
        self.host = host
        self.port = int(port)
        self.app_version = app_version
        self.session_id = uuid.uuid4().hex[:12]
        self._on_ack = on_ack

        self._lock = threading.Lock()
        self._seq: int = 0
        self._positive: str = ""
        self._negative: str = ""
        self._target: str = "auto"
        self._live_positive: str = ""
        self._live_negative: str = ""
        self._timestamp: float = 0.0
        self._last_poll_time: float = 0.0
        self._last_visible_poll_time: float = 0.0
        self._last_visible_poll_by_site: Dict[str, float] = {}
        self._last_ack: Optional[Dict[str, Any]] = None

        self._httpd: Optional[_ReusableThreadingHTTPServer] = None
        self._thread: Optional[threading.Thread] = None
        self.last_error: str = ""

    def start(self) -> bool:
        """Starts the background HTTP server bound strictly to 127.0.0.1."""
        if self._httpd is not None:
            return True

        bridge = self

        class BridgeRequestHandler(BaseHTTPRequestHandler):
            def log_message(self, format: str, *args: Any) -> None:
                # Silence standard stderr access logs
                return

            def _send_common_headers(self, status: int, content_type: str = "application/json; charset=utf-8") -> None:
                self.send_response(status)
                self.send_header("Content-Type", content_type)
                self.send_header("Access-Control-Allow-Origin", "*")
                self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
                self.send_header("Access-Control-Allow-Headers", "Content-Type")
                self.send_header("Access-Control-Allow-Private-Network", "true")
                self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
                self.end_headers()

            def _send_json(self, status: int, payload: Dict[str, Any]) -> None:
                body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self._send_common_headers(status)
                self.wfile.write(body)

            def do_OPTIONS(self) -> None:
                self._send_common_headers(204)

            def do_GET(self) -> None:
                parsed = urlparse(self.path)
                path = parsed.path
                qs = parse_qs(parsed.query)
                if path == "/health":
                    snap = bridge.get_latest()
                    self._send_json(
                        200,
                        {
                            "status": "ok",
                            "app": "KENZEN SeaArt Helper",
                            "version": bridge.app_version,
                            "session_id": bridge.session_id,
                            "seq": snap["seq"],
                            "port": bridge.port,
                        },
                    )
                elif path == "/latest":
                    vis_vals = qs.get("visible", ["1"])
                    is_visible = str(vis_vals[0]).strip().lower() not in ("0", "false", "no")
                    site_vals = qs.get("site", [""])
                    site_key = str(site_vals[0]).strip().lower()
                    bridge._record_poll(is_visible=is_visible, site_key=site_key)
                    self._send_json(200, bridge.get_latest())
                elif path == "/pull":
                    site_vals = qs.get("site", [""])
                    site_key = str(site_vals[0]).strip().lower()
                    bridge._record_poll(is_visible=True, site_key=site_key)
                    self._send_json(200, bridge.get_pull_payload())
                else:
                    self._send_json(404, {"status": "not_found"})

            def do_POST(self) -> None:
                path = self.path.split("?", 1)[0]
                if path == "/ack":
                    try:
                        length = int(self.headers.get("Content-Length", "0") or "0")
                        raw = self.rfile.read(min(max(length, 0), 65536)) if length > 0 else b"{}"
                        data = json.loads(raw.decode("utf-8", errors="replace"))
                        if not isinstance(data, dict):
                            data = {}
                    except Exception:
                        data = {}

                    seq = int(data.get("seq", 0) or 0)
                    site = str(data.get("site", "Browser") or "Browser").strip()[:64]
                    url = str(data.get("url", "") or "").strip()[:256]
                    pos_applied = bool(data.get("pos_applied", True))
                    neg_applied = bool(data.get("neg_applied", False))
                    neg_missing = bool(data.get("neg_missing", False))
                    aborted = bool(data.get("aborted", False))
                    reason = str(data.get("reason", "") or "").strip()[:64]
                    bridge._record_ack(seq, site, url, pos_applied, neg_applied, neg_missing, aborted, reason)
                    self._send_json(200, {"status": "ok", "seq": seq})
                else:
                    self._send_json(404, {"status": "not_found"})

        try:
            self._httpd = _ReusableThreadingHTTPServer((self.host, self.port), BridgeRequestHandler)
            self._thread = threading.Thread(
                target=self._httpd.serve_forever,
                kwargs={"poll_interval": 0.25},
                name="KENZENBridgeServer",
                daemon=True,
            )
            self._thread.start()
            self.last_error = ""
            return True
        except Exception as e:
            self._httpd = None
            self._thread = None
            self.last_error = str(e)
            print(f"[PromptBridgeServer] Failed to start on {self.host}:{self.port}: {e}")
            return False

    def stop(self) -> None:
        """Cleanly shuts down the local HTTP server."""
        httpd = self._httpd
        self._httpd = None
        if httpd is not None:
            try:
                httpd.shutdown()
            except Exception:
                pass
            try:
                httpd.server_close()
            except Exception:
                pass
        self._thread = None

    def is_running(self) -> bool:
        return self._httpd is not None and self._thread is not None and self._thread.is_alive()

    def publish(self, positive: str, negative: str = "", target: str = "auto") -> int:
        """Publishes a new Positive + Negative prompt payload and increments sequence ID."""
        norm_target = target if target in VALID_TARGETS else "auto"
        with self._lock:
            self._seq += 1
            self._positive = positive
            self._negative = negative
            self._target = norm_target
            self._live_positive = positive
            self._live_negative = negative
            self._timestamp = time.time()
            return self._seq

    def update_live_snapshot(self, positive: str, negative: str) -> None:
        """Updates the live current editor snapshot served by manual GET /pull without incrementing seq."""
        with self._lock:
            self._live_positive = positive
            self._live_negative = negative

    def get_latest(self) -> Dict[str, Any]:
        """Returns the latest explicitly published payload snapshot."""
        with self._lock:
            return {
                "session_id": self.session_id,
                "seq": self._seq,
                "timestamp": self._timestamp,
                "target": self._target,
                "positive": self._positive,
                "negative": self._negative,
            }

    def get_pull_payload(self) -> Dict[str, Any]:
        """Returns the live current Cockpit + Negative snapshot for manual Pull Latest (fallback to last published)."""
        with self._lock:
            pos = self._live_positive if (self._live_positive.strip() or self._live_negative.strip()) else self._positive
            neg = self._live_negative if (self._live_positive.strip() or self._live_negative.strip()) else self._negative
            return {
                "session_id": self.session_id,
                "seq": self._seq,
                "timestamp": time.time(),
                "target": "auto",
                "positive": pos,
                "negative": neg,
            }

    def seconds_since_last_poll(self, visible_only: bool = True, target: str = "auto") -> float:
        """Returns seconds elapsed since the last matching browser userscript poll, or inf if never polled."""
        with self._lock:
            if visible_only and target in ("sd-webui", "seaart"):
                ts = self._last_visible_poll_by_site.get(target, 0.0)
                # Backward-compat fallback if an older userscript polled without &site=...
                if ts <= 0.0 and not self._last_visible_poll_by_site:
                    ts = self._last_visible_poll_time
            else:
                ts = self._last_visible_poll_time if visible_only else self._last_poll_time
            if ts <= 0.0:
                return float("inf")
            return max(0.0, time.time() - ts)

    def has_active_client(self, max_age_seconds: float = 5.0, visible_only: bool = True, target: str = "auto") -> bool:
        return self.seconds_since_last_poll(visible_only=visible_only, target=target) <= max_age_seconds

    def is_ack_received(self, seq: int) -> bool:
        with self._lock:
            return bool(self._last_ack and self._last_ack.get("seq", 0) >= seq)

    def get_last_ack(self) -> Optional[Dict[str, Any]]:
        with self._lock:
            return dict(self._last_ack) if self._last_ack else None

    def _record_poll(self, is_visible: bool = True, site_key: str = "") -> None:
        now = time.time()
        with self._lock:
            self._last_poll_time = now
            if is_visible:
                self._last_visible_poll_time = now
                if site_key in ("sd-webui", "seaart"):
                    self._last_visible_poll_by_site[site_key] = now

    def _record_ack(
        self,
        seq: int,
        site: str,
        url: str,
        pos_applied: bool,
        neg_applied: bool,
        neg_missing: bool,
        aborted: bool = False,
        reason: str = "",
    ) -> None:
        with self._lock:
            self._last_ack = {
                "seq": seq,
                "site": site,
                "url": url,
                "pos_applied": pos_applied,
                "neg_applied": neg_applied,
                "neg_missing": neg_missing,
                "aborted": aborted,
                "reason": reason,
                "timestamp": time.time(),
            }
        if self._on_ack:
            try:
                self._on_ack(seq, site, pos_applied, neg_applied, neg_missing, aborted, reason)
            except Exception:
                pass
