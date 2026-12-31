#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
NetTelnet Web Manager v2 - Windows 11 / macOS 공용 웹 기반 Telnet · 시리얼(COM) · 진단 도구

실행 방법:
  python net_telnet_web.py
  → 자동으로 기본 브라우저에서 http://127.0.0.1:8765 열림
  (핵심 기능은 Python 3.10+ / 3.13+ 표준 라이브러리만 사용,
   시리얼(COM) 실제 통신 시에만 선택적으로 `pip install pyserial` 필요)

주요 기능:
  1. 지역별 접속 장비 관리 (Telnet / Serial 통합 트리, 검색, 즐겨찾기, JSON 자동 저장, CSV 가져오기/내보내기)
  2. 장비 일괄 등록 (엑셀/CSV 복사-붙여넣기 다중 등록 + IP 대역 자동 생성, 중복 건너뛰기)
  3. 백업 및 복원 (backups/ 폴더 타임스탬프 JSON 스냅샷 생성, 원클릭 복원, 파일 다운로드/업로드 복원, 삭제)
  4. 멀티 탭 Telnet 터미널 (순수 socket IAC 협상, UTF-8/CP949, ANSI 색상, 히스토리, 매크로, 로그 다운로드)
  5. 시리얼(COM) 콘솔 접속 (Windows 레지스트리/pyserial COM 포트 자동 탐색, Baudrate/Data/Parity/StopBits 설정, SSE 실시간)
  6. 로컬 TCP Ping (3-way handshake RTT, 통계, 무한 반복)
  7. 로컬 TCP Tracert (관리자 권한 Raw TTL TCP, 일반 권한 Windows tracert + 대상 TCP 포트 RTT 하이브리드)
"""

from __future__ import annotations

import csv
import io
import ipaddress
import json
import os
import platform
import queue
import re
import socket
import struct
import subprocess
import sys
import threading
import time
import urllib.parse
import uuid
import webbrowser
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

# 선택적 pyserial 로드 (없어도 프로그램 전체는 정상 동작)
try:
    import serial  # type: ignore
    import serial.tools.list_ports  # type: ignore

    HAS_PYSERIAL = True
except ImportError:
    serial = None  # type: ignore
    HAS_PYSERIAL = False


# ---------------------------------------------------------------------------
# 기본 설정 및 경로
# ---------------------------------------------------------------------------
HOST_BIND = os.environ.get("NETTELNET_HOST", "127.0.0.1")
PORT_BIND = int(os.environ.get("NETTELNET_PORT", "8765"))
IS_WINDOWS = platform.system() == "Windows"
IS_MAC = platform.system() == "Darwin"
DEFAULT_REGION = "기본 지역"
MAX_AUTO_BACKUPS = 30


def get_data_dir() -> Path:
    base = Path(__file__).resolve().parent
    test_file = base / ".write_test_tmp"
    try:
        test_file.write_text("ok", encoding="utf-8")
        test_file.unlink(missing_ok=True)
        return base
    except OSError:
        if IS_WINDOWS:
            fallback = Path(os.environ.get("APPDATA", Path.home())) / "NetTelnetWeb"
        elif IS_MAC:
            fallback = Path.home() / "Library" / "Application Support" / "NetTelnetWeb"
        else:
            fallback = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")) / "NetTelnetWeb"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


DATA_DIR = get_data_dir()
HOSTS_FILE = DATA_DIR / "net_telnet_hosts.json"
SCRIPTS_FILE = DATA_DIR / "net_telnet_scripts.json"
BACKUP_DIR = DATA_DIR / "backups"


# ---------------------------------------------------------------------------
# 데이터 모델 & 저장소 + 백업 관리자
# ---------------------------------------------------------------------------
@dataclass
class HostEntry:
    id: str
    region: str
    name: str
    host: str
    port: int = 23
    protocol: str = "telnet"  # "telnet" | "serial"
    baudrate: int = 9600
    encoding: str = "utf-8"
    line_ending: str = "CRLF"
    tags: str = ""
    memo: str = ""
    favorite: bool = False
    last_connected: str = ""
    username: str = ""
    password: str = ""
    enable_cmd: str = "enable"
    enable_password: str = ""
    auto_login: bool = False
    init_script: str = ""
    macros: Optional[List[Dict]] = None

    def to_dict(self) -> Dict:
        return asdict(self)

    @staticmethod
    def from_dict(data: Dict) -> "HostEntry":
        proto = str(data.get("protocol") or "telnet").strip().lower()
        if proto not in ("telnet", "serial"):
            proto = "telnet"
        port_raw = data.get("port", 23 if proto == "telnet" else 0)
        try:
            port_val = max(0, min(65535, int(port_raw)))
        except (ValueError, TypeError):
            port_val = 23 if proto == "telnet" else 0
        if proto == "telnet" and port_val == 0:
            port_val = 23
        try:
            baud_val = int(data.get("baudrate") or 9600)
        except (ValueError, TypeError):
            baud_val = 9600
        return HostEntry(
            id=str(data.get("id") or f"h_{uuid.uuid4().hex[:8]}"),
            region=str(data.get("region") or DEFAULT_REGION).strip() or DEFAULT_REGION,
            name=str(data.get("name") or data.get("host") or "이름 없음").strip(),
            host=str(data.get("host") or "").strip(),
            port=port_val,
            protocol=proto,
            baudrate=baud_val,
            encoding=str(data.get("encoding") or "utf-8").strip().lower(),
            line_ending=str(data.get("line_ending") or "CRLF").strip().upper(),
            tags=str(data.get("tags") or "").strip(),
            memo=str(data.get("memo") or "").strip(),
            favorite=bool(data.get("favorite", False)),
            last_connected=str(data.get("last_connected") or ""),
            username=str(data.get("username") or "").strip(),
            password=str(data.get("password") or ""),
            enable_cmd=str(data.get("enable_cmd") or "enable").strip() or "enable",
            enable_password=str(data.get("enable_password") or ""),
            auto_login=bool(data.get("auto_login", False)),
            init_script=str(data.get("init_script") or ""),
            macros=[
                {"label": str(m.get("label") or m.get("cmd") or "").strip(), "cmd": str(m.get("cmd") or m.get("label") or "").strip()}
                for m in (data.get("macros") or [])
                if isinstance(m, dict) and str(m.get("cmd") or m.get("label") or "").strip()
            ] if isinstance(data.get("macros"), list) else [],
        )


def default_sample_hosts() -> List[HostEntry]:
    return [
        HostEntry(
            id="sample_1",
            region="수도권 / 서울 본사",
            name="[예시] 코어 스위치-01",
            host="192.0.2.10",
            port=23,
            protocol="telnet",
            encoding="utf-8",
            line_ending="CRLF",
            tags="Core,L3",
            memo="RFC 5737 예시 IP입니다. 실제 장비 IP로 수정하세요.",
            favorite=True,
        ),
        HostEntry(
            id="sample_2",
            region="수도권 / 남양주 지사",
            name="[예시] 액세스 스위치-01",
            host="198.51.100.20",
            port=23,
            protocol="telnet",
            encoding="cp949",
            line_ending="CRLF",
            tags="Access,L2",
            memo="국산/레거시 장비 CP949 인코딩 예시입니다.",
        ),
        HostEntry(
            id="sample_3",
            region="영남권 / 부산 센터",
            name="[예시] 방화벽 콘솔",
            host="203.0.113.30",
            port=23,
            protocol="telnet",
            encoding="utf-8",
            line_ending="CRLF",
            tags="FW,보안",
            memo="로컬 테스트용으로 127.0.0.1 등을 추가해 TCP Ping을 확인해 보세요.",
        ),
        HostEntry(
            id="sample_com1",
            region="현장 콘솔 (Serial)",
            name="[예시] COM3 시리얼 콘솔",
            host="COM3",
            port=0,
            protocol="serial",
            baudrate=9600,
            encoding="utf-8",
            line_ending="CRLF",
            tags="Console,COM",
            memo="시리얼 접속 예시입니다. 실제 COM 포트 번호로 수정하세요.",
        ),
    ]


class HostStore:
    def __init__(self, path: Path = HOSTS_FILE, backup_dir: Path = BACKUP_DIR):
        self.path = path
        self.backup_dir = backup_dir
        self.lock = threading.Lock()
        self.hosts: List[HostEntry] = []
        self.load()

    def load(self) -> None:
        with self.lock:
            if not self.path.exists():
                self.hosts = default_sample_hosts()
                self._save_locked()
                return
            try:
                raw = json.loads(self.path.read_text(encoding="utf-8"))
                if isinstance(raw, list):
                    self.hosts = [HostEntry.from_dict(x) for x in raw if isinstance(x, dict)]
                else:
                    self.hosts = default_sample_hosts()
            except Exception:
                self.hosts = default_sample_hosts()

    def _save_locked(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        payload = [h.to_dict() for h in self.hosts]
        self.path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    def list_all(self) -> List[Dict]:
        with self.lock:
            return [h.to_dict() for h in self.hosts]

    def upsert(self, data: Dict) -> HostEntry:
        entry = HostEntry.from_dict(data)
        with self.lock:
            for i, old in enumerate(self.hosts):
                if old.id == entry.id:
                    self.hosts[i] = entry
                    self._save_locked()
                    return entry
            self.hosts.append(entry)
            self._save_locked()
            return entry

    def bulk_add(self, items: List[Dict], skip_duplicates: bool = True) -> Tuple[int, int]:
        added = 0
        skipped = 0
        with self.lock:
            existing_keys = {(h.protocol, h.host.lower(), h.port) for h in self.hosts}
            for raw in items:
                host_val = str(raw.get("host") or "").strip()
                if not host_val:
                    skipped += 1
                    continue
                entry = HostEntry.from_dict({**raw, "id": f"blk_{uuid.uuid4().hex[:8]}"})
                key = (entry.protocol, entry.host.lower(), entry.port)
                if skip_duplicates and key in existing_keys:
                    skipped += 1
                    continue
                self.hosts.append(entry)
                existing_keys.add(key)
                added += 1
            if added:
                self._save_locked()
        return added, skipped

    def delete(self, host_id: str) -> bool:
        with self.lock:
            before = len(self.hosts)
            self.hosts = [h for h in self.hosts if h.id != host_id]
            if len(self.hosts) != before:
                self._save_locked()
                return True
            return False

    def touch_connected(self, host_id: str) -> None:
        with self.lock:
            for h in self.hosts:
                if h.id == host_id:
                    h.last_connected = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    self._save_locked()
                    return

    def update_macros(self, host_id: str, macros: List[Dict]) -> Optional[HostEntry]:
        cleaned = [
            {"label": str(m.get("label") or m.get("cmd") or "").strip(), "cmd": str(m.get("cmd") or m.get("label") or "").strip()}
            for m in macros
            if isinstance(m, dict) and str(m.get("cmd") or m.get("label") or "").strip()
        ]
        with self.lock:
            for h in self.hosts:
                if h.id == host_id:
                    h.macros = cleaned
                    self._save_locked()
                    return h
        return None

    # --- 백업 / 복원 ---
    def _create_backup_locked(self, label: str = "manual") -> Dict:
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        safe_label = re.sub(r"[^0-9A-Za-z가-힣_-]+", "_", label).strip("_") or "backup"
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = f"hosts_{ts}_{safe_label}.json"
        target = self.backup_dir / fname
        counter = 1
        while target.exists():
            fname = f"hosts_{ts}_{safe_label}_{counter}.json"
            target = self.backup_dir / fname
            counter += 1
        payload = [h.to_dict() for h in self.hosts]
        target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

        # 오래된 백업 정리
        files = sorted(self.backup_dir.glob("hosts_*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in files[MAX_AUTO_BACKUPS:]:
            try:
                old.unlink()
            except OSError:
                pass
        return {
            "name": fname,
            "count": len(payload),
            "size": target.stat().st_size,
            "modified": datetime.fromtimestamp(target.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
        }

    def create_backup(self, label: str = "manual") -> Dict:
        with self.lock:
            return self._create_backup_locked(label)

    def list_backups(self) -> List[Dict]:
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        result = []
        for p in sorted(self.backup_dir.glob("hosts_*.json"), key=lambda x: x.stat().st_mtime, reverse=True):
            try:
                raw = json.loads(p.read_text(encoding="utf-8"))
                cnt = len(raw) if isinstance(raw, list) else 0
            except Exception:
                cnt = -1
            st = p.stat()
            result.append(
                {
                    "name": p.name,
                    "count": cnt,
                    "size": st.st_size,
                    "modified": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                }
            )
        return result

    def get_backup_path(self, name: str) -> Optional[Path]:
        safe = Path(name).name
        if not safe.startswith("hosts_") or not safe.endswith(".json"):
            return None
        p = (self.backup_dir / safe).resolve()
        if p.parent != self.backup_dir.resolve() or not p.exists():
            return None
        return p

    def restore_backup_file(self, name: str) -> Tuple[bool, str, int]:
        p = self.get_backup_path(name)
        if not p:
            return False, "백업 파일을 찾을 수 없습니다.", 0
        try:
            raw = json.loads(p.read_text(encoding="utf-8"))
            if not isinstance(raw, list):
                return False, "올바른 백업 JSON 배열 형식이 아닙니다.", 0
            restored = [HostEntry.from_dict(x) for x in raw if isinstance(x, dict)]
        except Exception as exc:
            return False, f"백업 파싱 실패: {exc}", 0
        with self.lock:
            self._create_backup_locked("pre_restore")
            self.hosts = restored
            self._save_locked()
        return True, "", len(restored)

    def restore_from_json_text(self, text: str) -> Tuple[bool, str, int]:
        try:
            raw = json.loads(text)
            if not isinstance(raw, list):
                return False, "JSON 최상위가 배열([])이어야 합니다.", 0
            restored = [HostEntry.from_dict(x) for x in raw if isinstance(x, dict)]
        except Exception as exc:
            return False, f"JSON 파싱 실패: {exc}", 0
        with self.lock:
            self._create_backup_locked("pre_upload")
            self.hosts = restored
            self._save_locked()
        return True, "", len(restored)

    def delete_backup(self, name: str) -> bool:
        p = self.get_backup_path(name)
        if not p:
            return False
        try:
            p.unlink()
            return True
        except OSError:
            return False

    # --- CSV 가져오기/내보내기 ---
    def export_csv_text(self) -> str:
        fields = ["region", "name", "protocol", "host", "port", "baudrate", "encoding", "line_ending", "tags", "memo", "favorite"]
        buf = io.StringIO()
        writer = csv.DictWriter(buf, fieldnames=fields)
        writer.writeheader()
        with self.lock:
            for h in self.hosts:
                row = h.to_dict()
                writer.writerow({k: row.get(k, "") for k in fields})
        return "\ufeff" + buf.getvalue()

    def import_csv_text(self, text: str) -> int:
        cleaned = text.lstrip("\ufeff")
        reader = csv.DictReader(io.StringIO(cleaned))
        items = []
        for row in reader:
            host_val = str(row.get("host") or "").strip()
            if not host_val:
                continue
            fav_raw = str(row.get("favorite") or "").strip().lower()
            items.append(
                {
                    "region": row.get("region") or DEFAULT_REGION,
                    "name": row.get("name") or host_val,
                    "protocol": row.get("protocol") or "telnet",
                    "host": host_val,
                    "port": row.get("port") or 23,
                    "baudrate": row.get("baudrate") or 9600,
                    "encoding": row.get("encoding") or "utf-8",
                    "line_ending": row.get("line_ending") or "CRLF",
                    "tags": row.get("tags") or "",
                    "memo": row.get("memo") or "",
                    "favorite": fav_raw in ("1", "true", "yes", "y", "예"),
                }
            )
        if items:
            with self.lock:
                self._create_backup_locked("pre_csv_import")
        added, _ = self.bulk_add(items, skip_duplicates=False)
        return added


STORE = HostStore()


def default_scripts() -> List[Dict]:
    return [
        {
            "id": "preset_cisco_check",
            "name": "Cisco 기본 점검",
            "content": "@echo === Cisco 기본 점검 시작 ===\nterminal length 0\n@sleep 0.3\nshow version\n@sleep 0.5\nshow ip interface brief\n@sleep 0.4\n@echo === 점검 완료 ===",
        },
        {
            "id": "preset_enable_only",
            "name": "Enable 권한 상승",
            "content": "@send {enable_cmd}\n@wait (?i)password:\n@send {enable_pw}",
        },
        {
            "id": "preset_save_cfg",
            "name": "장비 설정 저장 (write memory)",
            "content": "write memory\n@sleep 1.0\n@echo 설정 저장 명령 전송 완료",
        },
    ]


class ScriptStore:
    def __init__(self, path: Path = SCRIPTS_FILE):
        self.path = path
        self.lock = threading.Lock()
        self.scripts: List[Dict] = []
        self.load()

    def load(self) -> None:
        with self.lock:
            if not self.path.exists():
                self.scripts = default_scripts()
                self._save_locked()
                return
            try:
                raw = json.loads(self.path.read_text(encoding="utf-8"))
                self.scripts = raw if isinstance(raw, list) else default_scripts()
            except Exception:
                self.scripts = default_scripts()

    def _save_locked(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(self.scripts, ensure_ascii=False, indent=2), encoding="utf-8")

    def list_all(self) -> List[Dict]:
        with self.lock:
            return list(self.scripts)

    def upsert(self, data: Dict) -> Dict:
        sid = str(data.get("id") or f"scr_{uuid.uuid4().hex[:8]}")
        item = {
            "id": sid,
            "name": str(data.get("name") or "이름 없는 스크립트").strip(),
            "content": str(data.get("content") or ""),
        }
        with self.lock:
            for i, old in enumerate(self.scripts):
                if old.get("id") == sid:
                    self.scripts[i] = item
                    self._save_locked()
                    return item
            self.scripts.append(item)
            self._save_locked()
            return item

    def delete(self, sid: str) -> bool:
        with self.lock:
            before = len(self.scripts)
            self.scripts = [s for s in self.scripts if s.get("id") != sid]
            if len(self.scripts) != before:
                self._save_locked()
                return True
            return False


SCRIPTS = ScriptStore()


# ---------------------------------------------------------------------------
# 순수 Python Telnet 프로토콜 (IAC 협상)
# ---------------------------------------------------------------------------
IAC, DONT, DO, WONT, WILL, SB, SE = 255, 254, 253, 252, 251, 250, 240
OPT_ECHO, OPT_SGA, OPT_TTYPE, OPT_NAWS = 1, 3, 24, 31


def process_telnet_bytes(
    data: bytes,
    send_raw: Callable[[bytes], None],
    term_type: bytes = b"VT100",
    cols: int = 120,
    rows: int = 36,
) -> bytes:
    out = bytearray()
    i = 0
    n = len(data)
    while i < n:
        b = data[i]
        if b != IAC:
            out.append(b)
            i += 1
            continue
        if i + 1 >= n:
            break
        cmd = data[i + 1]
        if cmd == IAC:
            out.append(IAC)
            i += 2
            continue
        if cmd in (DO, DONT, WILL, WONT):
            if i + 2 >= n:
                break
            opt = data[i + 2]
            if cmd == DO:
                if opt == OPT_TTYPE:
                    send_raw(bytes([IAC, WILL, opt]))
                elif opt == OPT_NAWS:
                    send_raw(bytes([IAC, WILL, opt]))
                    send_raw(bytes([IAC, SB, OPT_NAWS]) + struct.pack("!HH", cols, rows) + bytes([IAC, SE]))
                elif opt == OPT_SGA:
                    send_raw(bytes([IAC, WILL, opt]))
                else:
                    send_raw(bytes([IAC, WONT, opt]))
            elif cmd == WILL:
                if opt in (OPT_ECHO, OPT_SGA):
                    send_raw(bytes([IAC, DO, opt]))
                else:
                    send_raw(bytes([IAC, DONT, opt]))
            i += 3
            continue
        if cmd == SB:
            se_idx = data.find(bytes([IAC, SE]), i + 2)
            if se_idx == -1:
                break
            sub = data[i + 2 : se_idx]
            if len(sub) >= 2 and sub[0] == OPT_TTYPE and sub[1] == 1:
                send_raw(bytes([IAC, SB, OPT_TTYPE, 0]) + term_type + bytes([IAC, SE]))
            i = se_idx + 2
            continue
        i += 2
    return bytes(out)


# ---------------------------------------------------------------------------
# 로컬 PC 유선/무선 IP 및 서브넷 탐색
# ---------------------------------------------------------------------------
def classify_adapter_kind(name: str) -> str:
    low = name.lower()
    if any(k in low for k in ("wi-fi", "wifi", "wireless", "wlan", "무선", "802.11")):
        return "wireless"
    if any(k in low for k in ("virtual", "vmware", "virtualbox", "hyper-v", "vethernet", "docker", "wsl", "loopback", "tap", "tun", "vpn", "가상")):
        return "virtual"
    if any(k in low for k in ("ethernet", "이더넷", "lan", "유선")) or low.startswith(("eth", "en", "eno", "enp", "ens")):
        return "wired"
    if low.startswith("wl"):
        return "wireless"
    if low == "lo" or low.startswith("lo"):
        return "loopback"
    return "other"


def _netmask_to_prefix(mask: str) -> Optional[int]:
    try:
        return ipaddress.IPv4Network(f"0.0.0.0/{mask}", strict=False).prefixlen
    except ValueError:
        return None


def _compute_cidr(ip: str, mask_or_prefix: str) -> str:
    try:
        net = ipaddress.IPv4Network(f"{ip}/{mask_or_prefix}", strict=False)
        return str(net)
    except ValueError:
        return ""


def parse_windows_ipconfig(text: str) -> List[Dict]:
    """Windows 한글/영문 ipconfig 출력에서 어댑터별 유선/무선, IPv4, 서브넷, 게이트웨이, IPv6 파싱."""
    adapters: List[Dict] = []
    cur: Optional[Dict] = None

    def flush():
        if cur and (cur.get("ipv4") or cur.get("ipv6")):
            adapters.append(cur)

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        if not line.strip():
            continue
        # 들여쓰기 없는 헤더 줄 = 어댑터 이름
        if not raw_line.startswith((" ", "\t")) and line.endswith(":"):
            flush()
            name = line[:-1].strip()
            for prefix in ("이더넷 어댑터 ", "무선 LAN 어댑터 ", "Ethernet adapter ", "Wireless LAN adapter ", "알 수 없는 어댑터 ", "Unknown adapter "):
                if name.startswith(prefix):
                    name = name[len(prefix):].strip()
            kind = classify_adapter_kind(raw_line)
            cur = {"name": name, "kind": kind, "ipv4": "", "netmask": "", "prefix": None, "cidr": "", "gateway": "", "mac": "", "ipv6": []}
            continue

        if cur is None:
            continue

        m_v4 = re.search(r"(?:IPv4\s*(?:주소|Address))[^:]*:\s*(\d{1,3}(?:\.\d{1,3}){3})", line, re.IGNORECASE)
        if m_v4:
            cur["ipv4"] = m_v4.group(1)
            continue

        m_mask = re.search(r"(?:서브넷\s*마스크|Subnet\s*Mask)[^:]*:\s*(\d{1,3}(?:\.\d{1,3}){3})", line, re.IGNORECASE)
        if m_mask:
            cur["netmask"] = m_mask.group(1)
            cur["prefix"] = _netmask_to_prefix(cur["netmask"])
            if cur["ipv4"]:
                cur["cidr"] = _compute_cidr(cur["ipv4"], cur["netmask"])
            continue

        m_gw = re.search(r"(?:기본\s*게이트웨이|Default\s*Gateway)[^:]*:\s*([0-9a-fA-F.:]+)", line, re.IGNORECASE)
        if m_gw:
            gw = m_gw.group(1).strip()
            if gw and gw != "::":
                cur["gateway"] = gw
            continue

        m_mac = re.search(r"(?:물리적\s*주소|Physical\s*Address)[^:]*:\s*([0-9a-fA-F]{2}(?:[:-][0-9a-fA-F]{2}){5})", line, re.IGNORECASE)
        if m_mac:
            cur["mac"] = m_mac.group(1).upper().replace("-", ":")
            continue

        m_v6 = re.search(r"(?:IPv6\s*(?:주소|Address))[^:]*:\s*([0-9a-fA-F:%]+)", line, re.IGNORECASE)
        if m_v6:
            addr6 = m_v6.group(1).strip()
            if addr6 and addr6 not in cur["ipv6"]:
                cur["ipv6"].append(addr6)
            continue

    flush()
    # 유선/무선/기타 우선 정렬 (가상/루프백 뒤로)
    order = {"wired": 0, "wireless": 1, "other": 2, "virtual": 3, "loopback": 4}
    adapters.sort(key=lambda a: order.get(a["kind"], 9))
    return adapters


def parse_macos_hw_ports(text: str) -> Dict[str, str]:
    """macOS `networksetup -listallhardwareports` 출력 -> {device: hardware_port_name}."""
    mapping: Dict[str, str] = {}
    cur_port = ""
    for line in text.splitlines():
        s = line.strip()
        if s.startswith("Hardware Port:"):
            cur_port = s.split(":", 1)[1].strip()
        elif s.startswith("Device:") and cur_port:
            dev = s.split(":", 1)[1].strip()
            mapping[dev] = cur_port
            cur_port = ""
    return mapping


def parse_macos_ifconfig(text: str, hw_map: Optional[Dict[str, str]] = None) -> List[Dict]:
    """macOS `ifconfig` 출력에서 IPv4/hex netmask/CIDR/MAC/IPv6 파싱."""
    hw_map = hw_map or {}
    adapters: List[Dict] = []
    cur: Optional[Dict] = None

    def flush():
        if cur and cur["kind"] != "loopback" and (cur.get("ipv4") or cur.get("ipv6")):
            adapters.append(cur)

    for raw in text.splitlines():
        if not raw.strip():
            continue
        if not raw.startswith((" ", "\t")):
            m_hdr = re.match(r"^([A-Za-z0-9._-]+):", raw)
            if m_hdr:
                flush()
                dev = m_hdr.group(1)
                label = hw_map.get(dev, dev)
                kind = classify_adapter_kind(f"{label} {dev}")
                if kind == "other" and dev.startswith("en") and label == dev:
                    kind = "wired"
                display_name = f"{label} ({dev})" if label != dev else dev
                cur = {"name": display_name, "kind": kind, "ipv4": "", "netmask": "", "prefix": None, "cidr": "", "gateway": "", "mac": "", "ipv6": []}
            continue
        if cur is None:
            continue
        s = raw.strip()
        m_mac = re.match(r"^ether\s+([0-9a-fA-F:]{17})", s)
        if m_mac:
            cur["mac"] = m_mac.group(1).upper()
            continue
        m_v4 = re.match(r"^inet\s+(\d{1,3}(?:\.\d{1,3}){3})(?:\s+netmask\s+(0x[0-9a-fA-F]+|\d{1,3}(?:\.\d{1,3}){3}))?", s)
        if m_v4 and not cur["ipv4"]:
            cur["ipv4"] = m_v4.group(1)
            mask_raw = m_v4.group(2)
            if mask_raw:
                if mask_raw.lower().startswith("0x"):
                    mask_str = str(ipaddress.IPv4Address(int(mask_raw, 16)))
                else:
                    mask_str = mask_raw
                cur["netmask"] = mask_str
                cur["prefix"] = _netmask_to_prefix(mask_str)
                cur["cidr"] = _compute_cidr(cur["ipv4"], mask_str)
            continue
        m_v6 = re.match(r"^inet6\s+([0-9a-fA-F:%]+)(?:\s+prefixlen\s+(\d+))?", s)
        if m_v6:
            addr6 = m_v6.group(1)
            if addr6 != "::1":
                plen = m_v6.group(2)
                cur["ipv6"].append(f"{addr6}/{plen}" if plen else addr6)
            continue
    flush()
    order = {"wired": 0, "wireless": 1, "other": 2, "virtual": 3, "loopback": 4}
    adapters.sort(key=lambda a: order.get(a["kind"], 9))
    return adapters


def get_local_network_info() -> Dict:
    adapters: List[Dict] = []
    if IS_WINDOWS:
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            proc = subprocess.run(
                ["ipconfig", "/all"],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                timeout=4.0,
                creationflags=creation_flags,
            )
            text = (proc.stdout or b"").decode("cp949", errors="replace")
            adapters = parse_windows_ipconfig(text)
        except Exception:
            pass
    elif IS_MAC:
        try:
            hw_map: Dict[str, str] = {}
            try:
                hp = subprocess.run(["networksetup", "-listallhardwareports"], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=3.0)
                if hp.returncode == 0:
                    hw_map = parse_macos_hw_ports((hp.stdout or b"").decode("utf-8", errors="replace"))
            except Exception:
                pass
            proc = subprocess.run(["ifconfig"], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=3.0)
            if proc.returncode == 0:
                adapters = parse_macos_ifconfig((proc.stdout or b"").decode("utf-8", errors="replace"), hw_map)
        except Exception:
            pass
    else:
        # Linux ip -j addr
        try:
            proc = subprocess.run(["ip", "-j", "addr"], stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=3.0)
            if proc.returncode == 0:
                raw_list = json.loads((proc.stdout or b"[]").decode("utf-8", errors="replace"))
                for iface in raw_list:
                    name = str(iface.get("ifname") or "")
                    kind = classify_adapter_kind(name)
                    if kind == "loopback":
                        continue
                    item = {"name": name, "kind": kind, "ipv4": "", "netmask": "", "prefix": None, "cidr": "", "gateway": "", "mac": str(iface.get("address") or "").upper(), "ipv6": []}
                    for ai in iface.get("addr_info") or []:
                        fam = ai.get("family")
                        loc = str(ai.get("local") or "")
                        plen = ai.get("prefixlen")
                        if fam == "inet" and not item["ipv4"] and loc:
                            item["ipv4"] = loc
                            item["prefix"] = plen
                            if plen is not None:
                                net = ipaddress.IPv4Network(f"{loc}/{plen}", strict=False)
                                item["netmask"] = str(net.netmask)
                                item["cidr"] = str(net)
                        elif fam == "inet6" and loc and loc != "::1":
                            item["ipv6"].append(f"{loc}/{plen}" if plen is not None else loc)
                    if item["ipv4"] or item["ipv6"]:
                        adapters.append(item)
        except Exception:
            pass

    if not adapters:
        # 최소 fallback: 기본 라우트용 소켓 IP
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("192.0.2.1", 80))
            lip = s.getsockname()[0]
            s.close()
            adapters.append({"name": "기본 어댑터", "kind": "other", "ipv4": lip, "netmask": "", "prefix": None, "cidr": "", "gateway": "", "mac": "", "ipv6": []})
        except Exception:
            pass

    return {"hostname": socket.gethostname(), "adapters": adapters}


# ---------------------------------------------------------------------------
# 시리얼(COM) 포트 검색
# ---------------------------------------------------------------------------
def list_serial_ports() -> List[Dict]:
    ports: List[Dict] = []
    if HAS_PYSERIAL:
        try:
            for p in serial.tools.list_ports.comports():
                ports.append({"device": p.device, "description": p.description or p.device})
            return sorted(ports, key=lambda x: x["device"])
        except Exception:
            pass
    if IS_WINDOWS:
        try:
            import winreg  # type: ignore

            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DEVICEMAP\SERIALCOMM")
            i = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, i)
                    ports.append({"device": str(value), "description": f"{value} ({name})"})
                    i += 1
                except OSError:
                    break
            winreg.CloseKey(key)
        except Exception:
            pass
    elif IS_MAC:
        cu_list = sorted(Path("/dev").glob("cu.usbserial*")) + sorted(Path("/dev").glob("cu.usbmodem*")) + sorted(Path("/dev").glob("cu.*"))
        seen = set()
        for dev in cu_list:
            ds = str(dev)
            if ds not in seen:
                seen.add(ds)
                ports.append({"device": ds, "description": dev.name})
    else:
        for dev in sorted(Path("/dev").glob("ttyUSB*")) + sorted(Path("/dev").glob("ttyACM*")):
            ports.append({"device": str(dev), "description": str(dev)})
    return sorted(ports, key=lambda x: x["device"])


# ---------------------------------------------------------------------------
# 공통 터미널 세션 (Telnet / Serial)
# ---------------------------------------------------------------------------
class BaseConsoleSession:
    def __init__(self, kind: str, target: str, encoding: str = "utf-8", line_ending: str = "CRLF", name: str = ""):
        self.id = f"{kind}_{uuid.uuid4().hex[:10]}"
        self.kind = kind
        self.target = target
        self.encoding = encoding if encoding in ("utf-8", "cp949", "euc-kr", "latin-1") else "utf-8"
        self.line_ending = line_ending.upper()
        self.name = name or target
        self.connected = False
        self.closed = False
        self.stop_event = threading.Event()
        self.events: "queue.Queue[Dict]" = queue.Queue()
        self.transcript: List[str] = []
        self._buf_lock = threading.Lock()
        self._rx_buf = ""
        self._script_running = False
        self.creds: Dict = {
            "username": "",
            "password": "",
            "enable_cmd": "enable",
            "enable_password": "",
            "auto_login": False,
            "init_script": "",
        }

    def set_credentials(self, creds: Optional[Dict]) -> None:
        if not isinstance(creds, dict):
            return
        self.creds.update({
            "username": str(creds.get("username") or ""),
            "password": str(creds.get("password") or ""),
            "enable_cmd": str(creds.get("enable_cmd") or "enable").strip() or "enable",
            "enable_password": str(creds.get("enable_password") or ""),
            "auto_login": bool(creds.get("auto_login", False)),
            "init_script": str(creds.get("init_script") or ""),
        })

    def _emit(self, kind: str, text: str) -> None:
        if kind == "data":
            with self._buf_lock:
                self._rx_buf = (self._rx_buf + text)[-4000:]
        if kind in ("data", "sys", "err"):
            self.transcript.append(text)
        self.events.put({"type": kind, "text": text, "ts": datetime.now().strftime("%H:%M:%S")})

    def _clear_rx_buf(self) -> None:
        with self._buf_lock:
            self._rx_buf = ""

    def _wait_pattern(self, pattern: str, timeout: float = 10.0) -> bool:
        rx = re.compile(pattern)
        deadline = time.time() + timeout
        while time.time() < deadline and not self.stop_event.is_set() and self.connected:
            with self._buf_lock:
                if rx.search(self._rx_buf):
                    return True
            time.sleep(0.08)
        return False

    def _render_vars(self, line: str) -> Tuple[str, bool]:
        """{id}, {pw}, {enable_pw}, {enable_cmd} 치환. 비밀값 포함 여부를 함께 반환."""
        has_secret = ("{pw}" in line) or ("{enable_pw}" in line)
        rendered = (
            line.replace("{id}", self.creds.get("username", ""))
                .replace("{pw}", self.creds.get("password", ""))
                .replace("{enable_pw}", self.creds.get("enable_password", ""))
                .replace("{enable_cmd}", self.creds.get("enable_cmd", "enable"))
        )
        return rendered, has_secret

    def start_auto_login(self, run_init_script: bool = True, timeout: float = 15.0) -> None:
        threading.Thread(target=self._auto_login_worker, args=(run_init_script, timeout), daemon=True).start()

    def _auto_login_worker(self, run_init_script: bool, timeout: float) -> None:
        # 연결 완료 대기 (최대 9초)
        conn_deadline = time.time() + 9.0
        while not self.connected and not self.closed and time.time() < conn_deadline:
            time.sleep(0.1)
        if not self.connected:
            return

        username = self.creds.get("username", "")
        password = self.creds.get("password", "")
        enable_cmd = self.creds.get("enable_cmd", "enable") or "enable"
        enable_pw = self.creds.get("enable_password", "")
        init_script = self.creds.get("init_script", "").strip()

        if not (username or password or enable_pw):
            if run_init_script and init_script:
                self._script_worker(init_script)
            return

        self._emit("sys", f"[{datetime.now():%H:%M:%S}] [자동 로그인] 프롬프트 감지 시작...\n")
        sent_user = False
        sent_pw = False
        sent_enable_cmd = False
        sent_enable_pw = False
        deadline = time.time() + timeout

        re_user = re.compile(r"(?i)(username|login|user)\s*:\s*$")
        re_pw = re.compile(r"(?i)password\s*:\s*$")
        re_user_prompt = re.compile(r"[^\r\n]{1,64}>\s*$")
        re_priv_prompt = re.compile(r"[^\r\n]{1,64}[#]\s*$")

        while time.time() < deadline and self.connected and not self.stop_event.is_set():
            with self._buf_lock:
                tail = self._rx_buf[-300:]

            if not sent_user and username and re_user.search(tail):
                self._clear_rx_buf()
                self.send_text(username, True)
                self._emit("sys", f"[자동 로그인] ID 전송: {username}\n")
                sent_user = True
                time.sleep(0.2)
                continue

            if not sent_pw and password and not sent_enable_cmd and re_pw.search(tail):
                self._clear_rx_buf()
                self.send_text(password, True)
                self._emit("sys", "[자동 로그인] PW 전송: ***\n")
                sent_pw = True
                time.sleep(0.25)
                continue

            if sent_enable_cmd and not sent_enable_pw and enable_pw and re_pw.search(tail):
                self._clear_rx_buf()
                self.send_text(enable_pw, True)
                self._emit("sys", "[자동 로그인] Enable PW 전송: ***\n")
                sent_enable_pw = True
                time.sleep(0.25)
                continue

            if not sent_enable_cmd and enable_pw and re_user_prompt.search(tail):
                self._clear_rx_buf()
                self.send_text(enable_cmd, True)
                self._emit("sys", f"[자동 로그인] Enable 명령 전송: {enable_cmd}\n")
                sent_enable_cmd = True
                time.sleep(0.2)
                continue

            if re_priv_prompt.search(tail) and (sent_enable_pw or not enable_pw or (sent_pw and not sent_enable_cmd)):
                self._emit("sys", "[자동 로그인] 권한 프롬프트(#) 도달 완료.\n")
                break

            time.sleep(0.1)

        if run_init_script and init_script and self.connected and not self.stop_event.is_set():
            self._script_worker(init_script)

    def start_script(self, script_text: str, delay_s: float = 0.35) -> Tuple[bool, str]:
        if not self.connected:
            return False, "연결되어 있지 않습니다."
        if self._script_running:
            return False, "이미 스크립트가 실행 중입니다."
        threading.Thread(target=self._script_worker, args=(script_text, delay_s), daemon=True).start()
        return True, ""

    def _script_worker(self, script_text: str, delay_s: float = 0.35) -> None:
        self._script_running = True
        self._emit("sys", f"[{datetime.now():%H:%M:%S}] [스크립트] 실행 시작\n")
        try:
            for raw_line in script_text.splitlines():
                if not self.connected or self.stop_event.is_set():
                    break
                line = raw_line.strip()
                if not line or line.startswith("#") or line.startswith("//"):
                    continue
                if line.lower().startswith("@echo "):
                    msg, _ = self._render_vars(line[6:])
                    self._emit("sys", f"[스크립트] {msg}\n")
                    continue
                if line.lower().startswith("@sleep "):
                    try:
                        sec = max(0.0, min(30.0, float(line[7:].strip())))
                    except ValueError:
                        sec = 0.5
                    time.sleep(sec)
                    continue
                if line.lower().startswith("@wait "):
                    pattern = line[6:].strip()
                    matched = self._wait_pattern(pattern, timeout=10.0)
                    if not matched:
                        self._emit("err", f"[스크립트] 대기 시간 초과: {pattern}\n")
                    continue
                if line.lower().startswith("@send "):
                    payload_tpl = line[6:]
                    rendered, has_secret = self._render_vars(payload_tpl)
                    self._clear_rx_buf()
                    self.send_text(rendered, True)
                    self._emit("sys", f"[스크립트 전송] {'***' if has_secret else rendered}\n")
                    time.sleep(delay_s)
                    continue
                # 일반 명령어 라인
                rendered, has_secret = self._render_vars(line)
                self._clear_rx_buf()
                self.send_text(rendered, True)
                if has_secret:
                    self._emit("sys", "[스크립트 전송] ***\n")
                time.sleep(delay_s)
            self._emit("sys", f"[{datetime.now():%H:%M:%S}] [스크립트] 실행 완료\n")
        finally:
            self._script_running = False

    def _eol_bytes(self, line_ending: Optional[str] = None) -> bytes:
        eol_key = (line_ending or self.line_ending).upper()
        return b"\n" if eol_key == "LF" else (b"\r" if eol_key == "CR" else b"\r\n")

    def send_text(self, text: str, append_eol: bool = True, line_ending: Optional[str] = None) -> Tuple[bool, str]:
        raise NotImplementedError

    def send_raw_bytes(self, raw_bytes: bytes) -> Tuple[bool, str]:
        raise NotImplementedError

    def close(self) -> None:
        raise NotImplementedError


class TelnetSession(BaseConsoleSession):
    def __init__(self, host: str, port: int, encoding: str = "utf-8", line_ending: str = "CRLF", name: str = ""):
        super().__init__("telnet", f"{host}:{port}", encoding, line_ending, name or f"{host}:{port}")
        self.host = host
        self.port = port
        self.sock: Optional[socket.socket] = None
        threading.Thread(target=self._run, daemon=True).start()

    def _send_raw_safe(self, data: bytes) -> None:
        if self.sock and self.connected:
            try:
                self.sock.sendall(data)
            except OSError:
                pass

    def _run(self) -> None:
        self._emit("status", "connecting")
        self._emit("sys", f"[{datetime.now():%H:%M:%S}] Telnet {self.host}:{self.port} 접속 시도 중...\n")
        clean_host = strip_brackets(self.host)
        sock = None
        try:
            addrinfo = socket.getaddrinfo(clean_host, self.port, socket.AF_UNSPEC, socket.SOCK_STREAM)
            last_err = None
            for fam, stype, proto, _, sa in addrinfo:
                try:
                    cand = socket.socket(fam, stype, proto)
                    cand.settimeout(8.0)
                    cand.connect(sa)
                    sock = cand
                    break
                except OSError as exc:
                    last_err = exc
                    try:
                        cand.close()
                    except Exception:
                        pass
            if sock is None:
                raise last_err or OSError("연결할 수 있는 주소를 찾지 못했습니다.")
            sock.settimeout(0.5)
            self.sock = sock
            self.connected = True
            self._emit("status", "connected")
            self._emit("sys", f"[{datetime.now():%H:%M:%S}] 연결되었습니다 ({self.encoding.upper()}).\n")
            while not self.stop_event.is_set():
                try:
                    raw = sock.recv(4096)
                    if not raw:
                        self._emit("sys", f"\n[{datetime.now():%H:%M:%S}] 원격 호스트가 연결을 종료했습니다.\n")
                        break
                    clean = process_telnet_bytes(raw, self._send_raw_safe)
                    if clean:
                        self._emit("data", clean.decode(self.encoding, errors="replace"))
                except socket.timeout:
                    continue
                except OSError as exc:
                    if not self.stop_event.is_set():
                        self._emit("err", f"\n[수신 오류] {exc}\n")
                    break
        except Exception as exc:
            self._emit("err", f"[{datetime.now():%H:%M:%S}] 연결 실패: {exc}\n")
        finally:
            self.connected = False
            if self.sock:
                try:
                    self.sock.close()
                except OSError:
                    pass
                self.sock = None
            self.closed = True
            self._emit("status", "disconnected")

    def send_text(self, text: str, append_eol: bool = True, line_ending: Optional[str] = None) -> Tuple[bool, str]:
        if not self.connected or not self.sock:
            return False, "연결되어 있지 않습니다."
        payload = text.encode(self.encoding, errors="replace") + (self._eol_bytes(line_ending) if append_eol else b"")
        return self.send_raw_bytes(payload)

    def send_raw_bytes(self, raw_bytes: bytes) -> Tuple[bool, str]:
        if not self.connected or not self.sock:
            return False, "연결되어 있지 않습니다."
        try:
            self.sock.sendall(raw_bytes)
            return True, ""
        except OSError as exc:
            return False, str(exc)

    def close(self) -> None:
        self.stop_event.set()
        self.connected = False
        if self.sock:
            try:
                self.sock.close()
            except OSError:
                pass
            self.sock = None
        self.closed = True


class SerialSession(BaseConsoleSession):
    def __init__(
        self,
        port_name: str,
        baudrate: int = 9600,
        bytesize: int = 8,
        parity: str = "N",
        stopbits: float = 1,
        encoding: str = "utf-8",
        line_ending: str = "CRLF",
        name: str = "",
    ):
        super().__init__("serial", f"{port_name}@{baudrate}", encoding, line_ending, name or port_name)
        self.port_name = port_name
        self.baudrate = baudrate
        self.bytesize = bytesize
        self.parity = parity
        self.stopbits = stopbits
        self.ser = None
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self) -> None:
        self._emit("status", "connecting")
        if not HAS_PYSERIAL:
            self._emit("err", f"[{datetime.now():%H:%M:%S}] pyserial 패키지가 설치되어 있지 않습니다.\n")
            self._emit("sys", "PowerShell 또는 CMD에서 아래 명령을 실행한 뒤 다시 접속하세요:\n    pip install pyserial\n")
            self.closed = True
            self._emit("status", "disconnected")
            return

        self._emit("sys", f"[{datetime.now():%H:%M:%S}] 시리얼 {self.port_name} ({self.baudrate} {self.bytesize}{self.parity}{self.stopbits}) 열기...\n")
        try:
            self.ser = serial.Serial(
                port=self.port_name,
                baudrate=self.baudrate,
                bytesize=self.bytesize,
                parity=self.parity,
                stopbits=self.stopbits,
                timeout=0.3,
            )
            self.connected = True
            self._emit("status", "connected")
            self._emit("sys", f"[{datetime.now():%H:%M:%S}] 시리얼 포트 연결됨 ({self.encoding.upper()}).\n")
            while not self.stop_event.is_set():
                try:
                    data = self.ser.read(4096)
                    if data:
                        self._emit("data", data.decode(self.encoding, errors="replace"))
                except Exception as exc:
                    if not self.stop_event.is_set():
                        self._emit("err", f"\n[시리얼 수신 오류] {exc}\n")
                    break
        except Exception as exc:
            self._emit("err", f"[{datetime.now():%H:%M:%S}] 시리얼 연결 실패: {exc}\n")
        finally:
            self.connected = False
            if self.ser:
                try:
                    self.ser.close()
                except Exception:
                    pass
                self.ser = None
            self.closed = True
            self._emit("status", "disconnected")

    def send_text(self, text: str, append_eol: bool = True, line_ending: Optional[str] = None) -> Tuple[bool, str]:
        if not self.connected or not self.ser:
            return False, "시리얼 포트가 열려 있지 않습니다."
        payload = text.encode(self.encoding, errors="replace") + (self._eol_bytes(line_ending) if append_eol else b"")
        return self.send_raw_bytes(payload)

    def send_raw_bytes(self, raw_bytes: bytes) -> Tuple[bool, str]:
        if not self.connected or not self.ser:
            return False, "시리얼 포트가 열려 있지 않습니다."
        try:
            self.ser.write(raw_bytes)
            self.ser.flush()
            return True, ""
        except Exception as exc:
            return False, str(exc)

    def close(self) -> None:
        self.stop_event.set()
        self.connected = False
        if self.ser:
            try:
                self.ser.close()
            except Exception:
                pass
            self.ser = None
        self.closed = True


class SessionManager:
    def __init__(self):
        self.lock = threading.Lock()
        self.sessions: Dict[str, BaseConsoleSession] = {}

    def register(self, sess: BaseConsoleSession) -> BaseConsoleSession:
        with self.lock:
            self.sessions[sess.id] = sess
        return sess

    def get(self, sid: str) -> Optional[BaseConsoleSession]:
        with self.lock:
            return self.sessions.get(sid)

    def close(self, sid: str) -> None:
        with self.lock:
            sess = self.sessions.pop(sid, None)
        if sess:
            sess.close()


SESSIONS = SessionManager()


# ---------------------------------------------------------------------------
# TCP Ping & TCP Tracert 엔진
# ---------------------------------------------------------------------------
def strip_brackets(host: str) -> str:
    h = host.strip()
    if h.startswith("[") and h.endswith("]"):
        return h[1:-1]
    return h


def is_ipv6_addr(addr: str) -> bool:
    try:
        return isinstance(ipaddress.ip_address(strip_brackets(addr)), ipaddress.IPv6Address)
    except ValueError:
        return False


def format_endpoint(host: str, port: int) -> str:
    ch = strip_brackets(host)
    return f"[{ch}]:{port}" if ":" in ch else f"{ch}:{port}"


def parse_ip_targets(spec: str, max_hosts: int = 256) -> Tuple[List[str], Optional[str]]:
    """단일 IPv4/IPv6, 쉼표 구분, CIDR(192.168.0.0/24), IP 범위(192.168.0.1-192.168.0.20) 파싱."""
    hosts: List[str] = []
    seen = set()
    for token in re.split(r"[\s,;]+", spec.strip()):
        if not token:
            continue
        t = strip_brackets(token)
        if "/" in t:
            try:
                net = ipaddress.ip_network(t, strict=False)
                it = net.hosts() if net.num_addresses > 2 else iter(net)
                for ip_obj in it:
                    s = str(ip_obj)
                    if s not in seen:
                        hosts.append(s)
                        seen.add(s)
                    if len(hosts) > max_hosts:
                        return [], f"한 번에 최대 {max_hosts}개 IP까지 스캔할 수 있습니다."
            except ValueError:
                return [], f"잘못된 CIDR 표기: {token}"
        elif "-" in t and t.count("-") == 1 and ":" not in t:
            a_s, b_s = t.split("-", 1)
            try:
                a_ip = ipaddress.IPv4Address(a_s.strip())
                b_ip = ipaddress.IPv4Address(b_s.strip())
                if int(b_ip) < int(a_ip):
                    return [], f"끝 IP가 시작 IP보다 작습니다: {token}"
                cnt = int(b_ip) - int(a_ip) + 1
                if len(hosts) + cnt > max_hosts:
                    return [], f"한 번에 최대 {max_hosts}개 IP까지 스캔할 수 있습니다."
                for idx in range(cnt):
                    s = str(ipaddress.IPv4Address(int(a_ip) + idx))
                    if s not in seen:
                        hosts.append(s)
                        seen.add(s)
            except ValueError:
                # 호스트명에 하이픈이 포함된 경우 단일 대상으로 처리
                if t not in seen:
                    hosts.append(t)
                    seen.add(t)
        else:
            if t not in seen:
                hosts.append(t)
                seen.add(t)
            if len(hosts) > max_hosts:
                return [], f"한 번에 최대 {max_hosts}개 IP까지 스캔할 수 있습니다."
    if not hosts:
        return [], "스캔할 IP 또는 호스트를 입력하세요."
    return hosts, None


def tcp_ping_once(host: str, port: int, timeout: float = 2.0) -> Tuple[bool, float, str]:
    clean_host = strip_brackets(host)
    start = time.perf_counter()
    try:
        addrinfo = socket.getaddrinfo(clean_host, port, socket.AF_UNSPEC, socket.SOCK_STREAM)
    except socket.gaierror as exc:
        return False, (time.perf_counter() - start) * 1000.0, f"DNS 해석 실패: {exc}"

    last_msg = "연결 실패"
    for fam, stype, proto, _, sa in addrinfo:
        sock = socket.socket(fam, stype, proto)
        sock.settimeout(timeout)
        try:
            sock.connect(sa)
            elapsed_ms = (time.perf_counter() - start) * 1000.0
            peer_ip = sock.getpeername()[0]
            return True, elapsed_ms, f"{format_endpoint(peer_ip, port)} 연결 성공"
        except socket.timeout:
            last_msg = "시간 초과 (Timeout)"
        except ConnectionRefusedError:
            elapsed_ms = (time.perf_counter() - start) * 1000.0
            return False, elapsed_ms, "포트 닫힘 (Connection Refused)"
        except OSError as exc:
            last_msg = f"오류: {exc}"
        finally:
            sock.close()
    return False, (time.perf_counter() - start) * 1000.0, last_msg


def parse_icmp_ping_output(output: str) -> Tuple[bool, Optional[float], Optional[int], str]:
    """Windows(한글/영문) 및 Linux/macOS ping 단일 응답 출력에서 RTT(ms), TTL 파싱."""
    text = output.strip()
    rtt_ms: Optional[float] = None
    ttl: Optional[int] = None

    m_ttl = re.search(r"TTL\s*=\s*(\d+)", text, re.IGNORECASE)
    if m_ttl:
        ttl = int(m_ttl.group(1))

    m_time = re.search(r"(?:time|시간)\s*([=<])\s*([\d.]+)\s*ms", text, re.IGNORECASE)
    if m_time:
        op, val = m_time.group(1), float(m_time.group(2))
        rtt_ms = 0.5 if op == "<" else val
        return True, rtt_ms, ttl, f"time={op}{val:g}ms" + (f" TTL={ttl}" if ttl is not None else "")

    if re.search(r"unreachable|도달할 수 없", text, re.IGNORECASE):
        return False, None, ttl, "대상 호스트에 도달할 수 없음"
    if re.search(r"timed out|시간이 초과|100%.*loss|100% 손실", text, re.IGNORECASE):
        return False, None, ttl, "요청 시간 초과 (Timeout)"
    return False, None, ttl, (text.splitlines()[-1].strip() if text else "응답 없음")


def icmp_ping_once(host: str, timeout: float = 2.0) -> Tuple[bool, float, Optional[int], str]:
    """OS 기본 ping 명령을 이용한 무권한 ICMP/ICMPv6 Ping 단일 측정."""
    clean_host = strip_brackets(host)
    is_v6 = is_ipv6_addr(clean_host)
    timeout_ms = max(200, int(timeout * 1000))
    timeout_s = max(1, int(round(timeout)))
    if IS_WINDOWS:
        cmd = ["ping", "-6" if is_v6 else "-4", "-n", "1", "-w", str(timeout_ms), clean_host]
    elif IS_MAC:
        cmd = (["ping6", "-c", "1", clean_host] if is_v6 else ["ping", "-c", "1", "-W", str(timeout_ms), clean_host])
    else:
        cmd = ["ping", "-6" if is_v6 else "-4", "-c", "1", "-W", str(timeout_s), clean_host]
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if IS_WINDOWS else 0
    start = time.perf_counter()
    try:
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            timeout=timeout + 2.0,
            creationflags=creation_flags,
        )
        raw_out = proc.stdout or b""
        enc = "cp949" if IS_WINDOWS else "utf-8"
        text = raw_out.decode(enc, errors="replace")
        ok, parsed_rtt, ttl, msg = parse_icmp_ping_output(text)
        elapsed_ms = parsed_rtt if parsed_rtt is not None else (time.perf_counter() - start) * 1000.0
        if proc.returncode == 0 and ok:
            return True, elapsed_ms, ttl, msg
        return False, elapsed_ms, ttl, msg
    except FileNotFoundError:
        return False, 0.0, None, "시스템 ping 명령을 찾을 수 없습니다."
    except subprocess.TimeoutExpired:
        return False, timeout * 1000.0, None, "요청 시간 초과 (Timeout)"
    except Exception as exc:
        return False, (time.perf_counter() - start) * 1000.0, None, f"오류: {exc}"


def _ipv4_class(ip_obj: ipaddress.IPv4Address) -> str:
    first = int(str(ip_obj).split(".")[0])
    if first < 128:
        return "A"
    if first < 192:
        return "B"
    if first < 224:
        return "C"
    if first < 240:
        return "D (멀티캐스트)"
    return "E (예약)"


def calculate_cidr(raw_spec: str, split_prefix: Optional[int] = None) -> Tuple[Optional[Dict], Optional[str]]:
    """IPv4/IPv6 CIDR 및 서브넷 분할 계산."""
    spec = strip_brackets(raw_spec.strip())
    if not spec:
        return None, "IP 또는 CIDR을 입력하세요."
    if "/" not in spec:
        try:
            ip_obj = ipaddress.ip_address(spec)
            spec = f"{ip_obj}/{'128' if ip_obj.version == 6 else '32'}"
        except ValueError:
            return None, f"유효하지 않은 IP/CIDR 형식: {raw_spec}"

    try:
        net = ipaddress.ip_network(spec, strict=False)
    except ValueError as exc:
        return None, f"유효하지 않은 CIDR: {exc}"

    total = net.num_addresses
    if net.version == 4:
        if net.prefixlen == 32:
            first_u = last_u = str(net.network_address)
            usable = 1
        elif net.prefixlen == 31:
            first_u = str(net.network_address)
            last_u = str(net.broadcast_address)
            usable = 2
        else:
            first_u = str(ipaddress.IPv4Address(int(net.network_address) + 1))
            last_u = str(ipaddress.IPv4Address(int(net.broadcast_address) - 1))
            usable = max(0, total - 2)
        bcast = str(net.broadcast_address)
        wildcard = str(net.hostmask)
        ip_class = _ipv4_class(net.network_address)
        bin_mask = ".".join(f"{int(o):08b}" for o in str(net.netmask).split("."))
    else:
        first_u = str(net.network_address)
        last_u = str(ipaddress.IPv6Address(int(net.network_address) + total - 1))
        usable = total
        bcast = "-"
        wildcard = str(net.hostmask)
        ip_class = "IPv6"
        bin_mask = "-"

    subnets: List[Dict] = []
    split_note = ""
    if split_prefix is not None:
        max_p = 128 if net.version == 6 else 32
        if split_prefix <= net.prefixlen or split_prefix > max_p:
            return None, f"분할 프리픽스는 {net.prefixlen + 1} ~ {max_p} 사이여야 합니다."
        cap = 256
        total_sub = 1 << (split_prefix - net.prefixlen)
        for idx, sn in enumerate(net.subnets(new_prefix=split_prefix)):
            if idx >= cap:
                split_note = f"전체 {total_sub:,}개 중 상위 {cap}개만 표시됩니다."
                break
            if sn.version == 4:
                if sn.prefixlen == 32:
                    fu = lu = str(sn.network_address)
                    uc = 1
                elif sn.prefixlen == 31:
                    fu, lu, uc = str(sn.network_address), str(sn.broadcast_address), 2
                else:
                    fu = str(ipaddress.IPv4Address(int(sn.network_address) + 1))
                    lu = str(ipaddress.IPv4Address(int(sn.broadcast_address) - 1))
                    uc = max(0, sn.num_addresses - 2)
                bc = str(sn.broadcast_address)
            else:
                fu = str(sn.network_address)
                lu = str(ipaddress.IPv6Address(int(sn.network_address) + sn.num_addresses - 1))
                uc = sn.num_addresses
                bc = "-"
            subnets.append({
                "index": idx + 1,
                "cidr": str(sn),
                "network": str(sn.network_address),
                "broadcast": bc,
                "first_usable": fu,
                "last_usable": lu,
                "usable": f"{uc:,}",
            })

    return {
        "input": raw_spec.strip(),
        "version": net.version,
        "network_cidr": str(net),
        "network_address": str(net.network_address),
        "broadcast_address": bcast,
        "netmask": str(net.netmask),
        "wildcard_mask": wildcard,
        "prefixlen": net.prefixlen,
        "first_usable": first_u,
        "last_usable": last_u,
        "total_addresses": f"{total:,}",
        "usable_hosts": f"{usable:,}",
        "ip_class": ip_class,
        "is_private": bool(net.is_private),
        "is_loopback": bool(net.is_loopback),
        "is_global": bool(net.is_global),
        "binary_netmask": bin_mask,
        "subnets": subnets,
        "split_note": split_note,
    }, None


COMMON_PORTS = {
    21: "FTP", 22: "SSH", 23: "Telnet", 25: "SMTP", 53: "DNS", 69: "TFTP",
    80: "HTTP", 110: "POP3", 123: "NTP", 143: "IMAP", 161: "SNMP", 389: "LDAP",
    443: "HTTPS", 445: "SMB", 514: "Syslog", 636: "LDAPS", 830: "NETCONF",
    1433: "MSSQL", 1521: "Oracle", 2049: "NFS", 3306: "MySQL", 3389: "RDP",
    5432: "PostgreSQL", 5900: "VNC", 6379: "Redis", 8000: "HTTP-Alt",
    8080: "HTTP-Proxy", 8443: "HTTPS-Alt", 9000: "Mgmt/App", 9100: "JetDirect",
}


def parse_port_spec(spec: str, max_ports: int = 1024) -> Tuple[List[int], Optional[str]]:
    ports = set()
    for token in re.split(r"[\s,;]+", spec.strip()):
        if not token:
            continue
        if "-" in token:
            parts = token.split("-", 1)
            try:
                start_p, end_p = int(parts[0]), int(parts[1])
            except ValueError:
                return [], f"잘못된 포트 범위: {token}"
            if start_p > end_p or start_p < 1 or end_p > 65535:
                return [], f"유효하지 않은 포트 범위(1~65535): {token}"
            if len(ports) + (end_p - start_p + 1) > max_ports:
                return [], f"한 번에 최대 {max_ports}개 포트까지 스캔할 수 있습니다."
            ports.update(range(start_p, end_p + 1))
        else:
            try:
                pv = int(token)
            except ValueError:
                return [], f"잘못된 포트 번호: {token}"
            if not (1 <= pv <= 65535):
                return [], f"유효하지 않은 포트 번호(1~65535): {pv}"
            ports.add(pv)
            if len(ports) > max_ports:
                return [], f"한 번에 최대 {max_ports}개 포트까지 스캔할 수 있습니다."
    if not ports:
        return [], "스캔할 포트를 입력하세요."
    return sorted(ports), None


def guess_service(port: int) -> str:
    if port in COMMON_PORTS:
        return COMMON_PORTS[port]
    try:
        return socket.getservbyport(port, "tcp").upper()
    except OSError:
        return "-"


def resolve_hostname(host: str) -> Tuple[Optional[str], Optional[str]]:
    clean = strip_brackets(host)
    try:
        infos = socket.getaddrinfo(clean, None, socket.AF_UNSPEC, socket.SOCK_STREAM)
        # IPv4 우선, 없으면 IPv6 반환 (명시적 IPv6 입력은 IPv6 그대로 반환)
        if is_ipv6_addr(clean):
            return str(ipaddress.IPv6Address(clean)), None
        for fam, _, _, _, sa in infos:
            if fam == socket.AF_INET:
                return sa[0], None
        return infos[0][4][0], None
    except (socket.gaierror, ValueError) as exc:
        return None, f"DNS/주소 해석 실패: {exc}"


def reverse_dns(ip: str) -> str:
    try:
        return socket.gethostbyaddr(ip)[0]
    except Exception:
        return ""


def parse_windows_tracert_line(line: str) -> Optional[Dict]:
    stripped = line.strip()
    m = re.match(r"^(\d+)\s+(.*)$", stripped)
    if not m:
        return None
    hop = int(m.group(1))
    rest = m.group(2)
    ip_match = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", rest)
    v6_match = re.search(r"([0-9a-fA-F:]*:[0-9a-fA-F:]*:[0-9a-fA-F:]*)", rest)
    rtt_matches = re.findall(r"(<?\d+(?:\.\d+)?)\s*ms", rest)
    if ip_match:
        return {"hop": hop, "ip": ip_match.group(1), "rtts": rtt_matches, "timeout": False}
    if v6_match and ":" in v6_match.group(1):
        cand_v6 = v6_match.group(1).strip()
        try:
            return {"hop": hop, "ip": str(ipaddress.IPv6Address(cand_v6)), "rtts": rtt_matches, "timeout": False}
        except ValueError:
            pass
    if "*" in rest:
        return {"hop": hop, "ip": "*", "rtts": [], "timeout": True}
    return None


def try_raw_tcp_tracert_hop(dest_ip: str, port: int, ttl: int, timeout: float) -> Tuple[Optional[str], Optional[float], bool]:
    icmp_sock = socket.socket(socket.AF_INET, socket.SOCK_RAW, socket.IPPROTO_ICMP)
    icmp_sock.settimeout(timeout)
    try:
        if IS_WINDOWS:
            icmp_sock.bind(("0.0.0.0", 0))
            icmp_sock.ioctl(socket.SIO_RCVALL, socket.RCVALL_ON)
        tcp_sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        tcp_sock.setsockopt(socket.IPPROTO_IP, socket.IP_TTL, ttl)
        tcp_sock.settimeout(timeout)
        start = time.perf_counter()
        reached = False
        try:
            if tcp_sock.connect_ex((dest_ip, port)) == 0:
                reached = True
        except Exception:
            pass
        finally:
            tcp_sock.close()
        if reached:
            return dest_ip, (time.perf_counter() - start) * 1000.0, True
        try:
            _, addr = icmp_sock.recvfrom(1024)
            return addr[0], (time.perf_counter() - start) * 1000.0, addr[0] == dest_ip
        except socket.timeout:
            return None, None, False
    finally:
        if IS_WINDOWS:
            try:
                icmp_sock.ioctl(socket.SIO_RCVALL, socket.RCVALL_OFF)
            except Exception:
                pass
        icmp_sock.close()


# ---------------------------------------------------------------------------
# 내장 단일 파일 웹 UI (HTML / CSS / JS)
# ---------------------------------------------------------------------------
INDEX_HTML = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>NetTelnet Web Manager v2</title>
<style>
  :root {
    /* Apple macOS Light (기본) */
    --bg: #f5f5f7;
    --panel: rgba(255, 255, 255, 0.88);
    --sidebar: rgba(242, 242, 247, 0.78);
    --header-bg: rgba(255, 255, 255, 0.76);
    --subbar-bg: rgba(248, 248, 250, 0.72);
    --surface: #ffffff;
    --surface-soft: rgba(0, 0, 0, 0.045);
    --surface-hover: rgba(0, 0, 0, 0.075);
    --border: rgba(0, 0, 0, 0.09);
    --text: #1d1d1f;
    --muted: #6e6e73;
    --accent: #007aff;
    --accent-hover: #0062cc;
    --accent-soft: rgba(0, 122, 255, 0.12);
    --serial: #af52de;
    --ok: #34c759;
    --warn: #ff9f0a;
    --err: #ff3b30;
    --term-bg: #111214;
    --term-fg: #e5e7eb;
    --shadow-sm: 0 1px 3px rgba(0, 0, 0, 0.05);
    --shadow-md: 0 4px 16px rgba(0, 0, 0, 0.07);
    --shadow-lg: 0 22px 60px rgba(0, 0, 0, 0.18);
    --mono: "SF Mono", "Cascadia Mono", "Consolas", "Menlo", "D2Coding", monospace;
    --sans: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Pretendard", "Malgun Gothic", "Segoe UI", sans-serif;
  }
  [data-theme="dark"] {
    --bg: #1c1c1e;
    --panel: rgba(36, 36, 38, 0.9);
    --sidebar: rgba(44, 44, 46, 0.78);
    --header-bg: rgba(28, 28, 30, 0.78);
    --subbar-bg: rgba(36, 36, 38, 0.72);
    --surface: #2c2c2e;
    --surface-soft: rgba(255, 255, 255, 0.07);
    --surface-hover: rgba(255, 255, 255, 0.12);
    --border: rgba(255, 255, 255, 0.11);
    --text: #f5f5f7;
    --muted: #98989d;
    --accent: #0a84ff;
    --accent-hover: #409cff;
    --accent-soft: rgba(10, 132, 255, 0.22);
    --serial: #bf5af2;
    --ok: #30d158;
    --warn: #ffd60a;
    --err: #ff453a;
    --term-bg: #0e0e10;
    --term-fg: #e5e7eb;
    --shadow-sm: 0 1px 3px rgba(0, 0, 0, 0.28);
    --shadow-md: 0 4px 16px rgba(0, 0, 0, 0.32);
    --shadow-lg: 0 24px 70px rgba(0, 0, 0, 0.55);
  }
  [data-theme="classic"] {
    /* 기존 클래식 다크 슬레이트 디자인 */
    --bg: #0f172a;
    --panel: #111827;
    --sidebar: #111827;
    --header-bg: #020617;
    --subbar-bg: #1e293b;
    --surface: #1e293b;
    --surface-soft: rgba(30, 41, 59, 0.65);
    --surface-hover: #293548;
    --border: #334155;
    --text: #f1f5f9;
    --muted: #94a3b8;
    --accent: #3b82f6;
    --accent-hover: #2563eb;
    --accent-soft: rgba(59, 130, 246, 0.2);
    --serial: #a855f7;
    --ok: #10b981;
    --warn: #f59e0b;
    --err: #ef4444;
    --term-bg: #020617;
    --term-fg: #e2e8f0;
    --shadow-sm: none;
    --shadow-md: none;
    --shadow-lg: 0 24px 60px rgba(0, 0, 0, 0.55);
  }
  [data-theme="classic"] header,
  [data-theme="classic"] aside,
  [data-theme="classic"] .tabs-bar {
    backdrop-filter: none; -webkit-backdrop-filter: none;
  }
  [data-theme="classic"] .card,
  [data-theme="classic"] .terminal,
  [data-theme="classic"] .stats-bar,
  [data-theme="classic"] .modal {
    border-radius: 8px;
  }
  [data-theme="classic"] .btn,
  [data-theme="classic"] input[type="text"],
  [data-theme="classic"] input[type="number"],
  [data-theme="classic"] input[type="password"],
  [data-theme="classic"] select,
  [data-theme="classic"] textarea {
    border-radius: 6px;
  }
  [data-theme="classic"] .tab {
    border-radius: 7px 7px 0 0;
  }
  [data-theme="classic"] .host-actions {
    opacity: 0.9;
  }
  [data-theme="classic"] .c-ok { color: #4ade80; }
  [data-theme="classic"] .c-warn { color: #facc15; }
  [data-theme="classic"] .c-err { color: #f87171; }
  [data-theme="classic"] .c-info { color: #38bdf8; }
  * { box-sizing: border-box; }
  html, body {
    height: 100%; margin: 0; font-family: var(--sans);
    background: var(--bg); color: var(--text); font-size: 13px;
    -webkit-font-smoothing: antialiased;
    transition: background 0.2s ease, color 0.2s ease;
  }
  button, input, select, textarea { font-family: inherit; font-size: 13px; }
  code {
    font-family: var(--mono); font-size: 11.5px;
    background: var(--surface-soft); padding: 1px 5px; border-radius: 5px;
  }

  .app { display: flex; flex-direction: column; height: 100vh; overflow: hidden; }
  header {
    display: flex; align-items: center; justify-content: space-between;
    padding: 0 18px; height: 50px;
    background: var(--header-bg); backdrop-filter: blur(22px); -webkit-backdrop-filter: blur(22px);
    border-bottom: 1px solid var(--border); flex-shrink: 0;
  }
  .brand { display: flex; align-items: center; gap: 10px; font-weight: 700; font-size: 15px; letter-spacing: -0.02em; }
  .brand-dot {
    width: 11px; height: 11px; border-radius: 50%;
    background: linear-gradient(135deg, #34c759, #007aff);
    box-shadow: 0 0 0 3px var(--accent-soft);
  }
  .header-meta { color: var(--muted); font-size: 12px; display: flex; gap: 8px; align-items: center; }

  .main { display: flex; flex: 1; min-height: 0; }

  /* Frosted macOS Sidebar */
  aside {
    width: 328px; min-width: 265px; max-width: 440px;
    background: var(--sidebar); backdrop-filter: blur(24px); -webkit-backdrop-filter: blur(24px);
    border-right: 1px solid var(--border);
    display: flex; flex-direction: column; flex-shrink: 0;
  }
  .side-top { padding: 14px 12px 10px; border-bottom: 1px solid var(--border); display: flex; flex-direction: column; gap: 9px; }
  .search-row { display: flex; gap: 6px; align-items: center; }
  input[type="text"], input[type="number"], input[type="password"], select, textarea {
    background: var(--surface); color: var(--text); border: 1px solid var(--border);
    border-radius: 10px; padding: 6px 10px; outline: none;
    transition: border-color 0.16s ease, box-shadow 0.16s ease;
    font-variant-numeric: tabular-nums;
  }
  input:focus, select:focus, textarea:focus {
    border-color: var(--accent);
    box-shadow: 0 0 0 3px var(--accent-soft);
  }
  .search-row input { flex: 1; min-width: 0; border-radius: 999px; padding: 6px 12px; }

  .btn {
    background: var(--surface); color: var(--text); border: 1px solid var(--border);
    border-radius: 9px; padding: 6px 11px; cursor: pointer; font-weight: 600;
    box-shadow: var(--shadow-sm);
    transition: background 0.15s ease, transform 0.08s ease, box-shadow 0.15s ease;
    display: inline-flex; align-items: center; justify-content: center; gap: 4px; white-space: nowrap;
  }
  .btn:hover { background: var(--surface-hover); }
  .btn:active { transform: scale(0.98); }
  .btn:disabled { opacity: 0.4; cursor: not-allowed; }
  .btn-primary {
    background: var(--accent); border-color: transparent; color: #fff;
    box-shadow: 0 2px 8px rgba(0, 122, 255, 0.28);
  }
  .btn-primary:hover { background: var(--accent-hover); }
  .btn-serial {
    background: rgba(175, 82, 222, 0.14); border-color: rgba(175, 82, 222, 0.35); color: var(--serial);
  }
  .btn-serial:hover { background: rgba(175, 82, 222, 0.24); }
  .btn-danger {
    background: rgba(255, 59, 48, 0.10); border-color: rgba(255, 59, 48, 0.28); color: var(--err);
  }
  .btn-danger:hover { background: rgba(255, 59, 48, 0.18); }
  .btn-sm { padding: 4px 9px; font-size: 12px; border-radius: 8px; }
  .row { display: flex; gap: 6px; }
  .row > .grow { flex: 1; }

  .tree { flex: 1; overflow-y: auto; padding: 8px 10px; }
  .region-group { margin-bottom: 5px; }
  .region-header {
    display: flex; align-items: center; justify-content: space-between;
    padding: 6px 10px; border-radius: 9px; cursor: pointer; user-select: none;
    font-weight: 600; font-size: 12.5px; color: var(--text);
    transition: background 0.14s ease;
  }
  .region-header:hover { background: var(--surface-soft); }
  .region-count {
    color: var(--muted); font-size: 11px; font-weight: 600;
    background: var(--surface-soft); padding: 1px 7px; border-radius: 999px;
    font-variant-numeric: tabular-nums;
  }
  .host-list { padding: 3px 0 3px 10px; display: flex; flex-direction: column; gap: 2px; }
  .host-item {
    display: flex; align-items: center; justify-content: space-between; gap: 6px;
    padding: 7px 10px; border-radius: 10px; cursor: pointer; border: 1px solid transparent;
    transition: background 0.14s ease, border-color 0.14s ease;
  }
  .host-item:hover { background: var(--surface-soft); }
  .host-item.active {
    background: var(--accent-soft); border-color: rgba(0, 122, 255, 0.25);
  }
  .host-main { min-width: 0; flex: 1; }
  .host-name { font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .host-sub {
    color: var(--muted); font-size: 11px; font-family: var(--mono);
    margin-top: 2px; display: flex; gap: 5px; align-items: center;
    font-variant-numeric: tabular-nums;
  }
  .star { color: var(--warn); margin-right: 3px; }
  .badge {
    font-size: 10px; padding: 1px 6px; border-radius: 999px;
    background: var(--surface-soft); color: var(--muted); font-family: var(--sans); font-weight: 600;
  }
  .badge-serial { background: rgba(175, 82, 222, 0.16); color: var(--serial); }
  .host-actions { display: flex; gap: 3px; opacity: 0; transition: opacity 0.15s ease; }
  .host-item:hover .host-actions, .host-item.active .host-actions { opacity: 1; }

  .side-bottom {
    padding: 10px 12px; border-top: 1px solid var(--border);
    display: flex; flex-direction: column; gap: 6px;
  }

  /* Workspace & Segmented Tab Bar */
  .workspace { flex: 1; display: flex; flex-direction: column; min-width: 0; }
  .tabs-bar {
    display: flex; align-items: center; gap: 4px;
    padding: 8px 14px; background: var(--subbar-bg);
    backdrop-filter: blur(18px); -webkit-backdrop-filter: blur(18px);
    border-bottom: 1px solid var(--border); overflow-x: auto; flex-shrink: 0;
  }
  .tab {
    padding: 6px 13px; border-radius: 999px; cursor: pointer;
    color: var(--muted); font-weight: 600; font-size: 12.5px;
    border: 1px solid transparent;
    display: inline-flex; align-items: center; gap: 7px; white-space: nowrap;
    transition: background 0.15s ease, color 0.15s ease, box-shadow 0.15s ease;
  }
  .tab:hover { color: var(--text); background: var(--surface-soft); }
  .tab.active {
    color: var(--text); background: var(--surface);
    border-color: var(--border); box-shadow: var(--shadow-sm);
  }
  .tab-dot { width: 8px; height: 8px; border-radius: 50%; background: var(--muted); }
  .tab-dot.ok { background: var(--ok); }
  .tab-dot.warn { background: var(--warn); }
  .tab-dot.err { background: var(--err); }
  .tab-close { font-size: 14px; color: var(--muted); margin-left: 2px; line-height: 1; }
  .tab-close:hover { color: var(--err); }

  .tab-panels { flex: 1; position: relative; min-height: 0; }
  .panel-view { position: absolute; inset: 0; display: none; flex-direction: column; padding: 14px; gap: 10px; }
  .panel-view.active { display: flex; }

  .card {
    background: var(--panel); border: 1px solid var(--border);
    border-radius: 14px; padding: 13px 16px;
    box-shadow: var(--shadow-md);
    display: flex; flex-direction: column; gap: 9px; flex-shrink: 0;
  }
  .card-title { font-weight: 700; font-size: 14px; letter-spacing: -0.015em; display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }
  .form-grid { display: flex; flex-wrap: wrap; gap: 9px; align-items: flex-end; }
  .field { display: flex; flex-direction: column; gap: 4px; }
  .field label { color: var(--muted); font-size: 11px; font-weight: 600; }

  .terminal {
    flex: 1; min-height: 0; background: var(--term-bg); color: var(--term-fg);
    border: 1px solid rgba(0,0,0,0.16); border-radius: 14px; padding: 14px 16px;
    font-family: var(--mono); font-size: 13px; line-height: 1.52;
    font-variant-numeric: tabular-nums;
    box-shadow: var(--shadow-md);
    overflow-y: auto; white-space: pre-wrap; word-break: break-word;
  }
  /* Soft Apple-inspired ANSI status palette */
  .c-ok { color: #5cd679; }
  .c-warn { color: #ffd454; }
  .c-err { color: #ff6961; }
  .c-info { color: #64b5ff; }

  .macro-bar { display: flex; gap: 6px; flex-wrap: wrap; align-items: center; }
  .stats-bar {
    display: flex; gap: 16px; flex-wrap: wrap; font-family: var(--mono); font-size: 12px;
    font-variant-numeric: tabular-nums;
    background: var(--panel); border: 1px solid var(--border); border-radius: 12px;
    padding: 9px 14px; box-shadow: var(--shadow-sm); flex-shrink: 0;
  }
  .stats-bar span b { color: var(--text); }

  /* Frosted Modals & Command Palette */
  .modal-backdrop {
    position: fixed; inset: 0; background: rgba(0, 0, 0, 0.36);
    backdrop-filter: blur(8px); -webkit-backdrop-filter: blur(8px);
    display: none; align-items: center; justify-content: center; z-index: 50; padding: 16px;
  }
  .modal-backdrop.open { display: flex; }
  .modal {
    width: 100%; max-width: 520px; background: var(--surface); border: 1px solid var(--border);
    border-radius: 16px; padding: 20px; display: flex; flex-direction: column; gap: 13px;
    box-shadow: var(--shadow-lg); max-height: 90vh; overflow-y: auto;
  }
  .modal h3 { margin: 0; font-size: 16px; font-weight: 700; letter-spacing: -0.02em; }
  .modal-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
  .modal-grid .full { grid-column: 1 / -1; }
  .modal-footer { display: flex; justify-content: flex-end; gap: 8px; margin-top: 4px; }

  .backup-list { display: flex; flex-direction: column; gap: 7px; max-height: 280px; overflow-y: auto; }
  .backup-item {
    display: flex; align-items: center; justify-content: space-between; gap: 8px;
    background: var(--surface-soft); border: 1px solid var(--border); border-radius: 10px; padding: 9px 12px;
  }
  .backup-meta { font-size: 11px; color: var(--muted); font-family: var(--mono); }
  .pill-tabs { display: flex; gap: 6px; }
  .hint { color: var(--muted); font-size: 11.5px; }
  .empty-state { color: var(--muted); text-align: center; padding: 24px 12px; }

  .cmd-list { display: flex; flex-direction: column; gap: 4px; max-height: 300px; overflow-y: auto; }
  .cmd-item {
    display: flex; align-items: center; justify-content: space-between;
    padding: 8px 11px; border-radius: 9px; cursor: pointer;
    transition: background 0.12s ease;
  }
  .cmd-item:hover { background: var(--accent-soft); }
  .cmd-item .sub { font-size: 11px; color: var(--muted); font-family: var(--mono); }

  /* Subtle macOS-style inline bars */
  .subbar-quick {
    display: flex; align-items: center; gap: 6px; padding: 7px 18px;
    background: var(--subbar-bg); border-bottom: 1px solid var(--border);
    flex-shrink: 0; flex-wrap: wrap;
  }
  .subbar-net {
    display: flex; align-items: center; gap: 8px; padding: 5px 18px;
    background: var(--subbar-bg); border-bottom: 1px solid var(--border);
    flex-shrink: 0; flex-wrap: wrap; font-size: 12px;
  }
</style>
</head>
<body>
<div class="app">
  <header>
    <div class="brand">
      <div class="brand-dot"></div>
      <span>NetTelnet Web Manager v2</span>
    </div>
    <div class="header-meta">
      <button class="btn btn-sm" id="btnCmdPalette" title="빠른 검색 및 이동 (Ctrl+K / ⌘K)">검색 ⌘K</button>
      <button class="btn btn-sm" id="btnHeaderBackup">백업 / 복원</button>
      <select id="themeSelect" title="디자인 테마 선택" style="padding:4px 8px;font-size:12px;font-weight:600;">
        <option value="light">Apple 라이트</option>
        <option value="dark">Apple 다크</option>
        <option value="classic">기존 클래식</option>
      </select>
    </div>
  </header>

  <div class="subbar-quick">
    <span style="font-weight:700;font-size:12px;color:var(--muted);">즉시 접속:</span>
    <select id="quickProto" style="padding:4px 8px;">
      <option value="telnet">Telnet (IPv4/IPv6)</option>
      <option value="serial">시리얼 (COM)</option>
    </select>
    <input type="text" id="quickHost" placeholder="IPv4/IPv6 또는 호스트 (예: 192.168.0.1, ::1)" style="width:240px;padding:4px 8px;" />
    <input type="number" id="quickPort" value="23" min="1" max="65535" style="width:76px;padding:4px 8px;" />
    <select id="quickBaud" style="padding:4px 8px;display:none;">
      <option>9600</option><option>19200</option><option>38400</option><option>57600</option><option>115200</option>
    </select>
    <select id="quickEnc" style="padding:4px 8px;">
      <option value="utf-8">UTF-8</option>
      <option value="cp949">CP949</option>
      <option value="euc-kr">EUC-KR</option>
      <option value="latin-1">Latin-1</option>
    </select>
    <button class="btn btn-primary btn-sm" id="btnManualTelnet">즉시 접속</button>
    <button class="btn btn-sm" id="btnManualPing">Ping</button>
  </div>

  <div id="localNetBar" class="subbar-net">
    <span style="font-weight:600;color:var(--muted);">내 PC 네트워크:</span>
    <span id="localNetItems" style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;color:var(--muted);">불러오는 중...</span>
    <button class="btn btn-sm" id="btnRefreshNet" style="margin-left:auto;padding:2px 8px;font-size:11px;">새로고침</button>
  </div>

  <div class="main">
    <!-- 좌측: 지역별 IP / 시리얼 관리 -->
    <aside>
      <div class="side-top">
        <div style="display:flex;align-items:center;justify-content:space-between;gap:6px;">
          <span style="font-weight:700; font-size:13px;">지역별 접속 장비 목록</span>
          <div class="row" style="gap:4px;">
            <button class="btn btn-sm" id="btnCollapseAll" style="padding:2px 6px;font-size:11px;">모두 접기</button>
            <button class="btn btn-sm" id="btnExpandAll" style="padding:2px 6px;font-size:11px;">모두 펼치기</button>
          </div>
        </div>
        <div class="search-row">
          <input type="text" id="searchInput" placeholder="지역, 장비명, IP, COM, 태그 검색..." />
          <label style="display:flex;align-items:center;gap:3px;font-size:12px;color:#fbbf24;cursor:pointer;white-space:nowrap;">
            <input type="checkbox" id="favOnly" /> ★만
          </label>
        </div>
        <div class="row">
          <button class="btn btn-primary btn-sm grow" id="btnAddHost">+ 추가</button>
          <button class="btn btn-sm grow" id="btnBulkHost">일괄 등록</button>
          <button class="btn btn-sm" id="btnEditHost">편집</button>
          <button class="btn btn-danger btn-sm" id="btnDelHost">삭제</button>
        </div>
      </div>

      <div class="tree" id="hostTree"></div>

      <div class="side-bottom">
        <div class="row">
          <button class="btn btn-primary btn-sm grow" id="btnQuickConnect">선택 접속</button>
          <button class="btn btn-sm grow" id="btnQuickPing">TCP Ping</button>
          <button class="btn btn-sm grow" id="btnQuickTracert">Tracert</button>
          <button class="btn btn-sm grow" id="btnQuickScan">포트 스캔</button>
        </div>
        <div class="row">
          <button class="btn btn-sm grow" id="btnImportCsv">CSV 가져오기</button>
          <button class="btn btn-sm grow" id="btnExportCsv">CSV 내보내기</button>
          <button class="btn btn-sm grow" id="btnOpenBackup">백업/복원</button>
          <input type="file" id="csvFileInput" accept=".csv,text/csv" style="display:none" />
        </div>
      </div>
    </aside>

    <!-- 우측: 멀티 탭 워크스페이스 -->
    <section class="workspace">
      <div class="tabs-bar" id="tabsBar">
        <div class="tab active" data-tab="ping">Ping (ICMP/TCP)</div>
        <div class="tab" data-tab="tracert">Tracert (ICMP/TCP)</div>
        <div class="tab" data-tab="portscan">IP / 포트 스캔</div>
        <div class="tab" data-tab="cidr">CIDR 계산기</div>
        <div class="tab" data-tab="serial">시리얼(COM)</div>
      </div>

      <div class="tab-panels" id="tabPanels">
        <!-- TCP Ping 탭 -->
        <div class="panel-view active" id="panel-ping">
          <div class="card">
            <div class="card-title">
              <span>Ping 진단 — ICMP 기본 Ping 및 TCP 포트 Ping</span>
              <span class="hint">관리자 권한 불필요</span>
            </div>
            <div class="form-grid">
              <div class="field">
                <label>방식</label>
                <select id="pingMode" style="width:110px">
                  <option value="icmp">ICMP (기본)</option>
                  <option value="tcp">TCP (포트)</option>
                </select>
              </div>
              <div class="field"><label>IP / 호스트</label><input type="text" id="pingHost" value="127.0.0.1" style="width:190px" /></div>
              <div class="field" id="pingPortWrap"><label>포트 (TCP)</label><input type="number" id="pingPort" value="23" min="1" max="65535" style="width:82px" /></div>
              <div class="field"><label>횟수</label><input type="number" id="pingCount" value="5" min="1" max="100" style="width:72px" /></div>
              <div class="field"><label>타임아웃(초)</label><input type="number" id="pingTimeout" value="2.0" step="0.5" min="0.5" max="15" style="width:88px" /></div>
              <label style="display:flex;align-items:center;gap:5px;padding-bottom:6px;cursor:pointer;">
                <input type="checkbox" id="pingContinuous" /> 무한 반복
              </label>
              <button class="btn btn-primary" id="btnPingStart">TCP Ping 시작</button>
              <button class="btn btn-danger" id="btnPingStop" disabled>중지</button>
              <button class="btn" id="btnPingClear">지우기</button>
            </div>
          </div>
          <div class="stats-bar" id="pingStats">
            <span>전송: <b>0</b></span><span>성공: <b class="c-ok">0</b></span>
            <span>손실: <b class="c-err">0 (0.0%)</b></span><span>최소: <b>-</b></span>
            <span>평균: <b>-</b></span><span>최대: <b>-</b></span>
          </div>
          <div class="terminal" id="pingOutput"></div>
        </div>

        <!-- TCP Tracert 탭 -->
        <div class="panel-view" id="panel-tracert">
          <div class="card">
            <div class="card-title">
              <span>Tracert 경로 추적 — ICMP (IPv4/IPv6) 및 TCP 하이브리드</span>
              <span class="hint">일반 권한 동작 지원</span>
            </div>
            <div class="form-grid">
              <div class="field">
                <label>방식</label>
                <select id="trMode" style="width:125px">
                  <option value="icmp">ICMP (기본)</option>
                  <option value="tcp">TCP (하이브리드)</option>
                </select>
              </div>
              <div class="field"><label>IPv4 / IPv6 / 호스트</label><input type="text" id="trHost" value="127.0.0.1" style="width:200px" /></div>
              <div class="field" id="trPortWrap"><label>대상 포트</label><input type="number" id="trPort" value="23" min="1" max="65535" style="width:82px" /></div>
              <div class="field"><label>최대 홉</label><input type="number" id="trMaxHops" value="20" min="1" max="64" style="width:72px" /></div>
              <div class="field"><label>타임아웃(ms)</label><input type="number" id="trTimeoutMs" value="1000" min="100" max="10000" style="width:94px" /></div>
              <label style="display:flex;align-items:center;gap:5px;padding-bottom:6px;cursor:pointer;">
                <input type="checkbox" id="trRdns" checked /> 역방향 DNS
              </label>
              <button class="btn btn-primary" id="btnTrStart">TCP Tracert 시작</button>
              <button class="btn btn-danger" id="btnTrStop" disabled>중지</button>
              <button class="btn" id="btnTrClear">지우기</button>
            </div>
          </div>
          <div class="terminal" id="trOutput"></div>
        </div>

        <!-- 포트 스캔 탭 -->
        <div class="panel-view" id="panel-portscan">
          <div class="card">
            <div class="card-title">
              <span>IP / 포트 스캔 — 대역 생존 스캔(ICMP) 및 다중 IP/포트 스캔(TCP)</span>
              <span class="hint">IPv4/IPv6 · CIDR(/24) · 범위(-) 지원 (최대 256 IP, 2,048 프로브)</span>
            </div>
            <div class="form-grid">
              <div class="field">
                <label>스캔 방식</label>
                <select id="psMode" style="width:140px">
                  <option value="tcp">TCP 포트 스캔</option>
                  <option value="icmp">ICMP IP 생존 스캔</option>
                </select>
              </div>
              <div class="field"><label>IP / CIDR / 범위 (예: 192.168.0.1-20, ::1)</label><input type="text" id="psHost" value="127.0.0.1" style="width:230px;font-family:var(--mono);" /></div>
              <div class="field" id="psPortsWrap"><label>포트 범위 (예: 22,23,80-90,443)</label><input type="text" id="psPorts" value="21,22,23,25,53,80,110,123,143,161,443,445,514,3306,3389,5432,8080,8443" style="width:250px;font-family:var(--mono);" /></div>
              <div class="field"><label>타임아웃(초)</label><input type="number" id="psTimeout" value="0.6" step="0.1" min="0.1" max="5" style="width:82px" /></div>
              <div class="field"><label>동시 스레드</label><input type="number" id="psWorkers" value="40" min="1" max="100" style="width:82px" /></div>
              <label style="display:flex;align-items:center;gap:5px;padding-bottom:6px;cursor:pointer;">
                <input type="checkbox" id="psOpenOnly" checked /> 열린 포트만
              </label>
              <button class="btn btn-primary" id="btnPsStart">스캔 시작</button>
              <button class="btn btn-danger" id="btnPsStop" disabled>중지</button>
              <button class="btn" id="btnPsClear">지우기</button>
            </div>
            <div class="macro-bar">
              <span class="hint">프리셋:</span>
              <button class="btn btn-sm" data-pspreset="21,22,23,25,53,80,110,123,143,161,443,445,514,3306,3389,5432,8080,8443">주요 네트워크</button>
              <button class="btn btn-sm" data-pspreset="22,23,80,443,8000,8080,8443,9000">웹/관리</button>
              <button class="btn btn-sm" data-pspreset="1-1024">Well-Known (1-1024)</button>
            </div>
          </div>
          <div class="stats-bar" id="psStats">
            <span>진행: <b>0 / 0</b></span>
            <span>열림: <b class="c-ok">0</b></span>
            <span>상태: <b>대기</b></span>
          </div>
          <div class="terminal" id="psOutput"></div>
        </div>

        <!-- CIDR IP 계산기 탭 -->
        <div class="panel-view" id="panel-cidr">
          <div class="card">
            <div class="card-title">
              <span>CIDR IP 계산기 — IPv4 / IPv6 서브넷 및 대역 분할</span>
              <span class="hint">예: 192.168.10.25/24, 10.0.0.1/255.255.255.0, 2001:db8::/48</span>
            </div>
            <div class="form-grid">
              <div class="field"><label>IP / CIDR (또는 서브넷 마스크)</label><input type="text" id="cidrInput" value="192.168.10.0/24" style="width:240px;font-family:var(--mono);" /></div>
              <div class="field"><label>서브넷 분할 프리픽스 (선택)</label><input type="number" id="cidrSplit" placeholder="예: 26" min="1" max="128" style="width:120px" /></div>
              <button class="btn btn-primary" id="btnCidrCalc">계산</button>
              <button class="btn" id="btnCidrToScan">IP/포트 스캔에 입력</button>
              <button class="btn" id="btnCidrToBulk">일괄 등록에 입력</button>
            </div>
          </div>
          <div id="cidrSummary" class="card" style="display:none;"></div>
          <div class="terminal" id="cidrOutput" style="white-space:normal;"></div>
        </div>

        <!-- 시리얼(COM) 빠른 접속 탭 -->
        <div class="panel-view" id="panel-serial">
          <div class="card">
            <div class="card-title">
              <span>시리얼(COM) 콘솔 접속 설정</span>
              <span class="hint" id="serialStatusHint">pyserial 설치 여부 확인 중...</span>
            </div>
            <div class="form-grid">
              <div class="field">
                <label>COM 포트</label>
                <div class="row">
                  <input type="text" id="serPort" list="serPortList" placeholder="예: COM3" style="width:140px" />
                  <datalist id="serPortList"></datalist>
                  <button class="btn btn-sm" id="btnRefreshPorts">새로고침</button>
                </div>
              </div>
              <div class="field">
                <label>Baudrate</label>
                <select id="serBaud">
                  <option>9600</option><option>19200</option><option>38400</option><option>57600</option><option>115200</option>
                </select>
              </div>
              <div class="field">
                <label>Data Bits</label>
                <select id="serByteSize"><option value="8" selected>8</option><option value="7">7</option></select>
              </div>
              <div class="field">
                <label>Parity</label>
                <select id="serParity"><option value="N" selected>None (N)</option><option value="E">Even (E)</option><option value="O">Odd (O)</option></select>
              </div>
              <div class="field">
                <label>Stop Bits</label>
                <select id="serStop"><option value="1" selected>1</option><option value="2">2</option></select>
              </div>
              <div class="field">
                <label>인코딩</label>
                <select id="serEnc"><option value="utf-8">UTF-8</option><option value="cp949">CP949</option><option value="latin-1">Latin-1</option></select>
              </div>
              <button class="btn btn-serial" id="btnSerialConnect">시리얼 열기</button>
            </div>
          </div>
          <div class="card">
            <div class="card-title"><span>감지된 로컬 COM 포트</span></div>
            <div id="serDetectedList" class="hint">새로고침 버튼을 눌러 연결된 USB-to-Serial 어댑터나 COM 포트를 확인하세요.</div>
          </div>
        </div>
      </div>
    </section>
  </div>
</div>

<!-- 단일 장비 추가/편집 모달 -->
<div class="modal-backdrop" id="hostModal">
  <div class="modal">
    <h3 id="modalTitle">새 장비 추가</h3>
    <input type="hidden" id="mId" />
    <div class="modal-grid">
      <div class="field full">
        <label>지역 (그룹) *</label>
        <input type="text" id="mRegion" list="regionDatalist" placeholder="예: 수도권 / 서울 본사" />
        <datalist id="regionDatalist"></datalist>
      </div>
      <div class="field full"><label>장비 이름 *</label><input type="text" id="mName" placeholder="예: 코어 스위치-01" /></div>
      <div class="field">
        <label>접속 방식</label>
        <select id="mProtocol">
          <option value="telnet">Telnet (TCP)</option>
          <option value="serial">시리얼 (COM)</option>
        </select>
      </div>
      <div class="field"><label id="mHostLabel">IP / 호스트 *</label><input type="text" id="mHost" placeholder="예: 192.168.0.1" /></div>
      <div class="field" id="mPortWrap"><label>포트 (기본 23)</label><input type="number" id="mPort" value="23" min="1" max="65535" /></div>
      <div class="field" id="mBaudWrap" style="display:none"><label>Baudrate</label><select id="mBaud"><option>9600</option><option>19200</option><option>38400</option><option>57600</option><option>115200</option></select></div>
      <div class="field">
        <label>문자 인코딩</label>
        <select id="mEncoding"><option value="utf-8">UTF-8</option><option value="cp949">CP949 (EUC-KR)</option><option value="euc-kr">EUC-KR</option><option value="latin-1">Latin-1</option></select>
      </div>
      <div class="field">
        <label>줄바꿈 문자</label>
        <select id="mLineEnding"><option value="CRLF">CRLF (\r\n)</option><option value="LF">LF (\n)</option><option value="CR">CR (\r)</option></select>
      </div>
      <div class="field full"><label>태그 (쉼표 구분)</label><input type="text" id="mTags" placeholder="예: Core,L3,Cisco" /></div>
      <div class="field full"><label>메모</label><textarea id="mMemo" rows="2" placeholder="장비 위치, 담당자 등"></textarea></div>
      <div class="full" style="border-top:1px solid var(--border);padding-top:8px;margin-top:2px;">
        <div style="font-weight:700;font-size:12px;margin-bottom:6px;color:#cbd5e1;">자동 로그인 및 시작 스크립트 (선택)</div>
        <div class="hint" style="margin-bottom:6px;">입력한 비밀번호는 로컬 <code>net_telnet_hosts.json</code>에 저장됩니다(CSV 내보내기에는 제외됨). 터미널 로그에는 <code>***</code>로 마스킹됩니다.</div>
      </div>
      <div class="field"><label>ID (Username)</label><input type="text" id="mUser" placeholder="예: admin" /></div>
      <div class="field"><label>PW (Password)</label><input type="password" id="mPass" placeholder="접속 비밀번호" /></div>
      <div class="field"><label>Enable 명령</label><input type="text" id="mEnableCmd" value="enable" /></div>
      <div class="field"><label>Enable PW</label><input type="password" id="mEnablePass" placeholder="관리자 비밀번호" /></div>
      <label class="full" style="display:flex;align-items:center;gap:6px;cursor:pointer;">
        <input type="checkbox" id="mAutoLogin" /> 접속 시 자동 로그인 및 시작 스크립트 실행
      </label>
      <div class="field full">
        <label>시작/점검 스크립트 (<code>{id}</code>, <code>{pw}</code>, <code>{enable_pw}</code>, <code>@sleep</code>, <code>@wait</code>, <code>@send</code>, <code>@echo</code>)</label>
        <textarea id="mInitScript" rows="3" style="font-family:var(--mono);font-size:12px;" placeholder="terminal length 0&#10;@sleep 0.3&#10;show ip interface brief"></textarea>
      </div>
      <label class="full" style="display:flex;align-items:center;gap:6px;cursor:pointer;">
        <input type="checkbox" id="mFav" /> 즐겨찾기 상단 표시
      </label>
    </div>
    <div class="modal-footer">
      <button class="btn" id="btnModalCancel">취소</button>
      <button class="btn btn-primary" id="btnModalSave">저장</button>
    </div>
  </div>
</div>

<!-- 일괄 등록 모달 -->
<div class="modal-backdrop" id="bulkModal">
  <div class="modal" style="max-width:600px">
    <h3>장비 일괄 등록</h3>
    <div class="pill-tabs">
      <button class="btn btn-sm btn-primary" id="bulkTabPaste">텍스트 / 엑셀 붙여넣기</button>
      <button class="btn btn-sm" id="bulkTabRange">IP 대역 자동 생성</button>
    </div>

    <div id="bulkPastePane" style="display:flex;flex-direction:column;gap:8px;">
      <div class="hint">
        한 줄에 한 장비씩 쉼표(<code>,</code>) 또는 탭(엑셀 복사)으로 구분해 붙여 넣으세요.<br/>
        형식: <code>지역, 장비명, IP또는COM, 포트(기본23), 인코딩(utf-8/cp949), 태그, 메모</code> (최소 <code>IP</code>만 입력해도 등록됨)
      </div>
      <textarea id="bulkText" rows="8" style="font-family:var(--mono);font-size:12px;" placeholder="수도권 / 서울 본사, SW-01, 192.0.2.11, 23, utf-8, Access, 1층&#10;수도권 / 서울 본사, SW-02, 192.0.2.12, 23, cp949, Access, 2층&#10;현장 콘솔, COM4장비, COM4, 9600, utf-8, Console, 현장"></textarea>
      <div class="row" style="justify-content:space-between;align-items:center;">
        <div class="field" style="flex:1"><label>지역 비어있을 때 기본값</label><input type="text" id="bulkDefaultRegion" value="일괄 등록" /></div>
        <label style="display:flex;align-items:center;gap:5px;padding-top:16px;cursor:pointer;"><input type="checkbox" id="bulkSkipDup" checked /> 중복 IP:포트 건너뛰기</label>
      </div>
    </div>

    <div id="bulkRangePane" style="display:none;flex-direction:column;gap:8px;">
      <div class="modal-grid">
        <div class="field full"><label>지역 (그룹)</label><input type="text" id="brRegion" value="수도권 / 신규 지사" /></div>
        <div class="field"><label>시작 IP</label><input type="text" id="brStart" value="192.0.2.1" /></div>
        <div class="field"><label>끝 IP (최대 254개)</label><input type="text" id="brEnd" value="192.0.2.10" /></div>
        <div class="field"><label>이름 접두사</label><input type="text" id="brPrefix" value="장비-" /></div>
        <div class="field"><label>포트</label><input type="number" id="brPort" value="23" min="1" max="65535" /></div>
        <div class="field"><label>인코딩</label><select id="brEnc"><option value="utf-8">UTF-8</option><option value="cp949">CP949</option></select></div>
        <div class="field"><label>태그</label><input type="text" id="brTags" value="Auto" /></div>
      </div>
    </div>

    <div id="bulkPreview" class="hint"></div>
    <div class="modal-footer">
      <button class="btn" id="btnBulkCancel">취소</button>
      <button class="btn btn-primary" id="btnBulkSubmit">일괄 등록 실행</button>
    </div>
  </div>
</div>

<!-- Command Palette (Ctrl+K / ⌘K) -->
<div class="modal-backdrop" id="cmdModal">
  <div class="modal" style="max-width:500px;padding:14px;">
    <input type="text" id="cmdSearch" placeholder="장비 이름, IP, 기능 검색... (Esc 닫기)" style="padding:10px 14px;border-radius:11px;font-size:14px;" />
    <div class="cmd-list" id="cmdList"></div>
  </div>
</div>

<!-- 장비별 빠른 명령어 편집 모달 -->
<div class="modal-backdrop" id="macroModal">
  <div class="modal" style="max-width:520px">
    <h3 id="macroModalTitle">빠른 명령어 편집</h3>
    <div class="hint">한 줄에 하나씩 <code>표시명|명령어</code> 형식으로 입력하세요. (<code>|</code> 생략 시 명령어를 그대로 버튼 이름으로 사용)</div>
    <textarea id="macroEditorText" rows="9" style="font-family:var(--mono);font-size:12px;" placeholder="인터페이스|show ip int brief&#10;버전|show version&#10;설정 보기|show running-config&#10;uname -a"></textarea>
    <div class="row" style="justify-content:space-between;align-items:center;">
      <button class="btn btn-sm" id="btnMacroResetDefault">기본값 채우기</button>
      <div class="row">
        <button class="btn" id="btnMacroCancel">취소</button>
        <button class="btn btn-primary" id="btnMacroSave">저장 및 적용</button>
      </div>
    </div>
  </div>
</div>

<!-- 스크립트 실행 / 프리셋 모달 -->
<div class="modal-backdrop" id="scriptModal">
  <div class="modal" style="max-width:580px">
    <h3>명령어 스크립트 실행</h3>
    <div class="row">
      <select id="scrPresetSelect" style="flex:1"></select>
      <button class="btn btn-sm" id="btnScrLoad">불러오기</button>
      <button class="btn btn-sm" id="btnScrSave">프리셋 저장</button>
      <button class="btn btn-sm btn-danger" id="btnScrDel">삭제</button>
    </div>
    <div class="field">
      <label>프리셋 이름 (저장 시)</label>
      <input type="text" id="scrName" placeholder="예: 스위치 정기 점검" />
    </div>
    <div class="field">
      <label>스크립트 내용 (<code>{id}</code>, <code>{pw}</code>, <code>{enable_pw}</code>, <code>{enable_cmd}</code>, <code>@wait 정규식</code>, <code>@sleep 초</code>, <code>@send 명령</code>, <code>@echo 메시지</code>)</label>
      <textarea id="scrContent" rows="9" style="font-family:var(--mono);font-size:12px;"></textarea>
    </div>
    <div class="modal-footer">
      <button class="btn" id="btnScrClose">닫기</button>
      <button class="btn btn-primary" id="btnScrRun">현재 탭에서 실행</button>
    </div>
  </div>
</div>

<!-- 백업 / 복원 모달 -->
<div class="modal-backdrop" id="backupModal">
  <div class="modal" style="max-width:560px">
    <h3>장비 목록 백업 및 복원</h3>
    <div class="row">
      <input type="text" id="backupLabel" placeholder="백업 메모 (예: before_migration)" style="flex:1" />
      <button class="btn btn-primary btn-sm" id="btnCreateBackup">새 백업 생성</button>
      <button class="btn btn-sm" id="btnUploadBackup">JSON 파일 복원</button>
      <input type="file" id="backupFileInput" accept=".json,application/json" style="display:none" />
    </div>
    <div class="hint">복원 및 CSV 가져오기 실행 전에는 현재 상태가 <code>pre_restore</code> / <code>pre_csv_import</code>로 자동 백업됩니다.</div>
    <div class="backup-list" id="backupList"></div>
    <div class="modal-footer">
      <button class="btn" id="btnBackupClose">닫기</button>
    </div>
  </div>
</div>

<script>
const state = {
  hosts: [],
  selectedId: null,
  collapsedRegions: new Set(),
  initialCollapsedDone: false,
  sessions: new Map(),
  pingES: null,
  trES: null,
  psES: null,
  bulkMode: "paste",
};

const MACROS = [
  { label: "show ip int brief", cmd: "show ip int brief" },
  { label: "show ver", cmd: "show version" },
  { label: "show run", cmd: "show running-config" },
  { label: "uname -a", cmd: "uname -a" },
];

const $ = (id) => document.getElementById(id);

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }[c]));
}

function ansiToHtml(raw) {
  const colorMap = {
    30:"#64748b", 31:"#f87171", 32:"#4ade80", 33:"#facc15", 34:"#60a5fa", 35:"#c084fc", 36:"#22d3ee", 37:"#f8fafc",
    90:"#94a3b8", 91:"#fca5a5", 92:"#86efac", 93:"#fde047", 94:"#93c5fd", 95:"#d8b4fe", 96:"#67e8f9", 97:"#ffffff",
  };
  let text = String(raw).replace(/\x1b\][^\x07]*\x07/g, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  text = text.replace(/\x1b\[([0-9;]*)([A-Za-z])/g, (m, codes, fn) => fn === "m" ? m : "");
  let html = "", openSpan = false, last = 0;
  const re = /\x1b\[([0-9;]*)m/g;
  let match;
  while ((match = re.exec(text)) !== null) {
    html += escapeHtml(text.slice(last, match.index));
    if (openSpan) { html += "</span>"; openSpan = false; }
    const parts = (match[1] || "0").split(";");
    let color = null, bold = false;
    for (const p of parts) {
      if (p === "1") bold = true;
      else if (colorMap[p]) color = colorMap[p];
    }
    if (color || bold) {
      const style = [color ? `color:${color}` : "", bold ? "font-weight:700" : ""].filter(Boolean).join(";");
      html += `<span style="${style}">`;
      openSpan = true;
    }
    last = re.lastIndex;
  }
  html += escapeHtml(text.slice(last));
  if (openSpan) html += "</span>";
  return html;
}

function appendTerm(el, text, cls = "") {
  const span = document.createElement("span");
  if (cls) span.className = cls;
  span.innerHTML = cls ? escapeHtml(text) : ansiToHtml(text);
  el.appendChild(span);
  el.scrollTop = el.scrollHeight;
}

// ---------------- Host CRUD & Tree ----------------
async function loadHosts() {
  const res = await fetch("/api/hosts");
  const data = await res.json();
  state.hosts = data.hosts || [];
  if (!state.initialCollapsedDone) {
    state.hosts.forEach((h) => state.collapsedRegions.add(h.region));
    state.initialCollapsedDone = true;
  }
  renderTree();
  const regions = [...new Set(state.hosts.map((h) => h.region))].sort();
  $("regionDatalist").innerHTML = regions.map((r) => `<option value="${escapeHtml(r)}"></option>`).join("");
}

function renderTree() {
  const q = $("searchInput").value.trim().toLowerCase();
  const favOnly = $("favOnly").checked;
  const groups = {};
  for (const h of state.hosts) {
    if (favOnly && !h.favorite) continue;
    const hay = `${h.region} ${h.name} ${h.protocol} ${h.host} ${h.port} ${h.tags} ${h.memo}`.toLowerCase();
    if (q && !hay.includes(q)) continue;
    (groups[h.region] = groups[h.region] || []).push(h);
  }
  const tree = $("hostTree");
  const regions = Object.keys(groups).sort();
  if (!regions.length) {
    tree.innerHTML = `<div class="empty-state">조건에 맞는 장비가 없습니다.</div>`;
    return;
  }
  tree.innerHTML = "";
  for (const region of regions) {
    const items = groups[region].sort((a, b) => (b.favorite - a.favorite) || a.name.localeCompare(b.name));
    const grp = document.createElement("div");
    grp.className = "region-group";
    const hdr = document.createElement("div");
    hdr.className = "region-header";
    const collapsed = (!q && !favOnly) && state.collapsedRegions.has(region);
    hdr.innerHTML = `<span>${collapsed ? "▸" : "▾"} ${escapeHtml(region)}</span><span class="region-count">${items.length}</span>`;
    hdr.onclick = () => {
      if (state.collapsedRegions.has(region)) state.collapsedRegions.delete(region);
      else state.collapsedRegions.add(region);
      renderTree();
    };
    grp.appendChild(hdr);

    if (!collapsed) {
      const list = document.createElement("div");
      list.className = "host-list";
      for (const h of items) {
        const isSerial = h.protocol === "serial";
        const el = document.createElement("div");
        el.className = "host-item" + (h.id === state.selectedId ? " active" : "");
        const firstTag = h.tags ? h.tags.split(",")[0].trim() : "";
        const subText = isSerial ? `${h.host} @ ${h.baudrate || 9600}` : `${h.host}:${h.port}`;
        el.innerHTML = `
          <div class="host-main">
            <div class="host-name">${h.favorite ? '<span class="star">★</span>' : ""}${escapeHtml(h.name)}</div>
            <div class="host-sub">
              <span>${escapeHtml(subText)}</span>
              ${isSerial ? '<span class="badge badge-serial">COM</span>' : (firstTag ? `<span class="badge">${escapeHtml(firstTag)}</span>` : "")}
            </div>
          </div>
          <div class="host-actions">
            ${isSerial ? "" : `<button class="btn btn-sm" title="TCP Ping" data-act="ping">P</button>`}
            <button class="btn btn-sm ${isSerial ? "btn-serial" : "btn-primary"}" title="접속" data-act="connect">${isSerial ? "S" : "T"}</button>
          </div>
        `;
        el.onclick = (e) => {
          const act = e.target.getAttribute("data-act");
          state.selectedId = h.id;
          renderTree();
          if (act === "ping") runPingFor(h);
          else if (act === "connect") connectHost(h);
        };
        el.ondblclick = () => connectHost(h);
        list.appendChild(el);
      }
      grp.appendChild(list);
    }
    tree.appendChild(grp);
  }
}

function getSelectedHost() {
  return state.hosts.find((h) => h.id === state.selectedId) || null;
}

function syncProtocolFields() {
  const isSerial = $("mProtocol").value === "serial";
  $("mHostLabel").textContent = isSerial ? "COM 포트 *" : "IP / 호스트 *";
  $("mHost").placeholder = isSerial ? "예: COM3" : "예: 192.168.0.1";
  $("mPortWrap").style.display = isSerial ? "none" : "flex";
  $("mBaudWrap").style.display = isSerial ? "flex" : "none";
}
$("mProtocol").addEventListener("change", syncProtocolFields);

function openModal(entry = null) {
  $("modalTitle").textContent = entry ? "장비 편집" : "새 장비 추가";
  $("mId").value = entry ? entry.id : "";
  $("mRegion").value = entry ? entry.region : (state.hosts[0]?.region || "기본 지역");
  $("mName").value = entry ? entry.name : "";
  $("mProtocol").value = entry ? (entry.protocol || "telnet") : "telnet";
  $("mHost").value = entry ? entry.host : "";
  $("mPort").value = entry ? (entry.port || 23) : 23;
  $("mBaud").value = String(entry ? (entry.baudrate || 9600) : 9600);
  $("mEncoding").value = entry ? entry.encoding : "utf-8";
  $("mLineEnding").value = entry ? entry.line_ending : "CRLF";
  $("mTags").value = entry ? entry.tags : "";
  $("mMemo").value = entry ? entry.memo : "";
  $("mUser").value = entry ? (entry.username || "") : "";
  $("mPass").value = entry ? (entry.password || "") : "";
  $("mEnableCmd").value = entry ? (entry.enable_cmd || "enable") : "enable";
  $("mEnablePass").value = entry ? (entry.enable_password || "") : "";
  $("mAutoLogin").checked = entry ? !!entry.auto_login : false;
  $("mInitScript").value = entry ? (entry.init_script || "") : "";
  $("mFav").checked = entry ? !!entry.favorite : false;
  syncProtocolFields();
  $("hostModal").classList.add("open");
  (entry ? $("mName") : $("mHost")).focus();
}

async function saveModal() {
  const host = $("mHost").value.trim();
  if (!host) { alert("IP/호스트 또는 COM 포트를 입력하세요."); return; }
  const proto = $("mProtocol").value;
  const payload = {
    id: $("mId").value || undefined,
    region: $("mRegion").value.trim() || "기본 지역",
    name: $("mName").value.trim() || host,
    protocol: proto,
    host,
    port: proto === "serial" ? 0 : Math.max(1, Math.min(65535, parseInt($("mPort").value || "23", 10))),
    baudrate: parseInt($("mBaud").value || "9600", 10),
    encoding: $("mEncoding").value,
    line_ending: $("mLineEnding").value,
    tags: $("mTags").value.trim(),
    memo: $("mMemo").value.trim(),
    username: $("mUser").value.trim(),
    password: $("mPass").value,
    enable_cmd: $("mEnableCmd").value.trim() || "enable",
    enable_password: $("mEnablePass").value,
    auto_login: $("mAutoLogin").checked,
    init_script: $("mInitScript").value,
    favorite: $("mFav").checked,
  };
  const res = await fetch("/api/hosts", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const saved = await res.json();
  if (saved.host?.id) state.selectedId = saved.host.id;
  $("hostModal").classList.remove("open");
  await loadHosts();
}

async function deleteSelected() {
  const h = getSelectedHost();
  if (!h) { alert("삭제할 장비를 선택하세요."); return; }
  if (!confirm(`'${h.name}' (${h.host}) 항목을 삭제할까요?`)) return;
  await fetch(`/api/hosts/${encodeURIComponent(h.id)}`, { method: "DELETE" });
  state.selectedId = null;
  await loadHosts();
}

// ---------------- Bulk Registration ----------------
function setBulkMode(mode) {
  state.bulkMode = mode;
  $("bulkPastePane").style.display = mode === "paste" ? "flex" : "none";
  $("bulkRangePane").style.display = mode === "range" ? "flex" : "none";
  $("bulkTabPaste").classList.toggle("btn-primary", mode === "paste");
  $("bulkTabRange").classList.toggle("btn-primary", mode === "range");
  $("bulkPreview").textContent = "";
}

async function submitBulk() {
  if (state.bulkMode === "paste") {
    const text = $("bulkText").value.trim();
    if (!text) { alert("등록할 장비 목록을 입력하세요."); return; }
    const defRegion = $("bulkDefaultRegion").value.trim() || "일괄 등록";
    const items = [];
    for (const rawLine of text.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line) continue;
      const cols = line.includes("\t") ? line.split("\t") : line.split(",");
      const c = cols.map((x) => x.trim());
      if (c.length === 1) {
        const isCom = /^COM\d+$/i.test(c[0]) || c[0].startsWith("/dev/tty");
        items.push({ region: defRegion, name: c[0], host: c[0], protocol: isCom ? "serial" : "telnet", port: isCom ? 0 : 23 });
      } else {
        const region = c[0] || defRegion;
        const name = c[1] || c[2];
        const host = c[2] || c[1];
        const isCom = /^COM\d+$/i.test(host) || host.startsWith("/dev/tty");
        const pNum = parseInt(c[3] || "", 10);
        items.push({
          region, name, host,
          protocol: isCom ? "serial" : "telnet",
          port: isCom ? 0 : (isNaN(pNum) ? 23 : pNum),
          baudrate: isCom ? (isNaN(pNum) ? 9600 : pNum) : 9600,
          encoding: (c[4] || "utf-8").toLowerCase(),
          tags: c[5] || "",
          memo: c[6] || "",
        });
      }
    }
    const res = await fetch("/api/hosts/bulk", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ items, skip_duplicates: $("bulkSkipDup").checked }),
    });
    const data = await res.json();
    alert(`일괄 등록 완료: 추가 ${data.added}건, 건너뜀 ${data.skipped}건`);
    $("bulkModal").classList.remove("open");
    await loadHosts();
  } else {
    const res = await fetch("/api/hosts/bulk_range", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        region: $("brRegion").value.trim() || "일괄 등록",
        start_ip: $("brStart").value.trim(),
        end_ip: $("brEnd").value.trim(),
        prefix: $("brPrefix").value,
        port: parseInt($("brPort").value || "23", 10),
        encoding: $("brEnc").value,
        tags: $("brTags").value.trim(),
        skip_duplicates: true,
      }),
    });
    const data = await res.json();
    if (!res.ok) { alert(data.error || "IP 대역 오류"); return; }
    alert(`IP 대역 등록 완료: 추가 ${data.added}건, 건너뜀 ${data.skipped}건`);
    $("bulkModal").classList.remove("open");
    await loadHosts();
  }
}

// ---------------- Backups ----------------
async function refreshBackups() {
  const res = await fetch("/api/backups");
  const data = await res.json();
  const list = $("backupList");
  const items = data.backups || [];
  if (!items.length) {
    list.innerHTML = `<div class="empty-state">저장된 백업이 없습니다.</div>`;
    return;
  }
  list.innerHTML = items.map((b) => `
    <div class="backup-item">
      <div style="min-width:0;flex:1">
        <div style="font-weight:600;word-break:break-all">${escapeHtml(b.name)}</div>
        <div class="backup-meta">${escapeHtml(b.modified)} · ${b.count}대 · ${b.size} bytes</div>
      </div>
      <div class="row">
        <button class="btn btn-sm btn-primary" data-bact="restore" data-name="${escapeHtml(b.name)}">복원</button>
        <button class="btn btn-sm" data-bact="dl" data-name="${escapeHtml(b.name)}">다운로드</button>
        <button class="btn btn-sm btn-danger" data-bact="del" data-name="${escapeHtml(b.name)}">삭제</button>
      </div>
    </div>
  `).join("");
}

$("backupList").addEventListener("click", async (e) => {
  const act = e.target.getAttribute("data-bact");
  const name = e.target.getAttribute("data-name");
  if (!act || !name) return;
  if (act === "dl") {
    window.location.href = `/api/backups/download/${encodeURIComponent(name)}`;
  } else if (act === "del") {
    if (!confirm(`${name} 백업을 삭제할까요?`)) return;
    await fetch(`/api/backups/${encodeURIComponent(name)}`, { method: "DELETE" });
    await refreshBackups();
  } else if (act === "restore") {
    if (!confirm(`${name} 백업으로 현재 장비 목록을 복원할까요?\n(현재 상태는 pre_restore로 자동 백업됩니다.)`)) return;
    const res = await fetch("/api/backups/restore", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name }),
    });
    const data = await res.json();
    if (!res.ok) { alert(data.error || "복원 실패"); return; }
    alert(`${data.count}개 장비를 복원했습니다.`);
    await loadHosts();
    await refreshBackups();
  }
});

// ---------------- Tabs ----------------
function switchTab(tabId) {
  document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === tabId));
  document.querySelectorAll(".panel-view").forEach((p) => p.classList.toggle("active", p.id === `panel-${tabId}`));
}

$("tabsBar").addEventListener("click", (e) => {
  const closeEl = e.target.closest(".tab-close");
  if (closeEl) { e.stopPropagation(); closeSessionTab(closeEl.dataset.close); return; }
  const tab = e.target.closest(".tab");
  if (tab) switchTab(tab.dataset.tab);
});

// ---------------- Console Session (Telnet / Serial) ----------------
function connectHost(h) {
  if (h.protocol === "serial") {
    openSerialSession({
      host_id: h.id,
      port_name: h.host,
      baudrate: h.baudrate || 9600,
      bytesize: 8,
      parity: "N",
      stopbits: 1,
      encoding: h.encoding || "utf-8",
      line_ending: h.line_ending || "CRLF",
      name: h.name,
      username: h.username || "",
      password: h.password || "",
      enable_cmd: h.enable_cmd || "enable",
      enable_password: h.enable_password || "",
      auto_login: !!h.auto_login,
      init_script: h.init_script || "",
    });
  } else {
    openTelnetSession(h);
  }
}

function mountConsoleTab(sid, title, subtitle, defaultEol, isSerial, initScript = "", hostObj = null) {
  const tab = document.createElement("div");
  tab.className = "tab";
  tab.dataset.tab = sid;
  tab.innerHTML = `<span class="tab-dot warn" id="dot-${sid}"></span><span>${isSerial ? "[COM] " : ""}${escapeHtml(title.slice(0,16))}</span><span class="tab-close" data-close="${sid}">×</span>`;
  $("tabsBar").appendChild(tab);

  const panel = document.createElement("div");
  panel.className = "panel-view";
  panel.id = `panel-${sid}`;
  const initMacros = (hostObj && Array.isArray(hostObj.macros) && hostObj.macros.length) ? hostObj.macros : MACROS;
  panel.innerHTML = `
    <div class="card">
      <div class="card-title">
        <span>${escapeHtml(title)} <span class="hint">${escapeHtml(subtitle)}</span></span>
        <div class="row">
          <button class="btn btn-sm btn-primary" data-act="autologin">자동 로그인</button>
          <button class="btn btn-sm" data-act="script">스크립트 실행</button>
          <button class="btn btn-sm" data-act="log">로그 다운로드</button>
          <button class="btn btn-sm" data-act="clear">화면 지우기</button>
          <button class="btn btn-sm btn-danger" data-act="close">세션 닫기</button>
        </div>
      </div>
      <div class="macro-bar" id="macros-${sid}"></div>
    </div>
    <div class="terminal" id="term-${sid}"></div>
    <div class="card" style="padding:9px 11px;">
      <div class="row">
        <input type="text" id="cmd-${sid}" placeholder="명령 입력 후 Enter (↑/↓ 히스토리)" style="flex:1;font-family:var(--mono);" />
        <select id="eol-${sid}">
          <option value="CRLF" ${defaultEol==="CRLF"?"selected":""}>CRLF</option>
          <option value="LF" ${defaultEol==="LF"?"selected":""}>LF</option>
          <option value="CR" ${defaultEol==="CR"?"selected":""}>CR</option>
        </select>
        <button class="btn btn-primary btn-sm" id="send-${sid}">전송</button>
        <button class="btn btn-sm" id="ctrlc-${sid}">Ctrl+C</button>
        <button class="btn btn-sm" id="enter-${sid}">Enter</button>
      </div>
    </div>
  `;
  $("tabPanels").appendChild(panel);

  const ctx = { sessionId: sid, history: [], histIdx: 0, es: null, initScript, hostId: hostObj?.id || "", hostName: title, macros: initMacros.slice() };
  const renderMacroBar = () => {
    const bar = $(`macros-${sid}`);
    if (!bar) return;
    const btns = ctx.macros.map((m) => `<button class="btn btn-sm" data-macro="${escapeHtml(m.cmd)}" title="${escapeHtml(m.cmd)}">${escapeHtml(m.label)}</button>`).join("");
    bar.innerHTML = `<span class="hint">빠른 명령:</span>${btns}<button class="btn btn-sm" data-act="edit_macros" style="padding:2px 7px;font-size:11px;border-style:dashed;">+ 수정/추가</button>`;
  };
  ctx.renderMacroBar = renderMacroBar;
  renderMacroBar();
  state.sessions.set(sid, ctx);

  const termEl = $(`term-${sid}`);
  const cmdEl = $(`cmd-${sid}`);
  const dotEl = $(`dot-${sid}`);

  const sendCmd = async (text, appendEol = true) => {
    await fetch("/api/session/send", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ session_id: sid, text, append_eol: appendEol, line_ending: $(`eol-${sid}`).value }),
    });
  };
  const handleSend = async () => {
    const val = cmdEl.value;
    await sendCmd(val, true);
    if (val && ctx.history[ctx.history.length - 1] !== val) ctx.history.push(val);
    ctx.histIdx = ctx.history.length;
    cmdEl.value = "";
  };

  $(`send-${sid}`).onclick = handleSend;
  $(`enter-${sid}`).onclick = () => sendCmd("", true);
  $(`ctrlc-${sid}`).onclick = async () => {
    await fetch("/api/session/ctrl", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ session_id: sid, key: "ctrl_c" }),
    });
    cmdEl.focus();
  };
  cmdEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") handleSend();
    else if (e.key === "ArrowUp") { if (ctx.histIdx > 0) { ctx.histIdx--; cmdEl.value = ctx.history[ctx.histIdx] || ""; } e.preventDefault(); }
    else if (e.key === "ArrowDown") {
      if (ctx.histIdx < ctx.history.length - 1) { ctx.histIdx++; cmdEl.value = ctx.history[ctx.histIdx] || ""; }
      else { ctx.histIdx = ctx.history.length; cmdEl.value = ""; }
      e.preventDefault();
    }
  });
  panel.addEventListener("click", (e) => {
    const macro = e.target.getAttribute("data-macro");
    if (macro) { sendCmd(macro, true); cmdEl.focus(); return; }
    const act = e.target.getAttribute("data-act");
    if (act === "clear") termEl.innerHTML = "";
    else if (act === "close") closeSessionTab(sid);
    else if (act === "log") window.open(`/api/session/log/${encodeURIComponent(sid)}`, "_blank");
    else if (act === "autologin") {
      fetch("/api/session/autologin", {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ session_id: sid }),
      });
    } else if (act === "script") {
      openScriptModal(sid, ctx.initScript || "");
    } else if (act === "edit_macros") {
      openMacroModal(ctx);
    }
  });

  const es = new EventSource(`/api/session/stream/${encodeURIComponent(sid)}`);
  ctx.es = es;
  es.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.type === "status") {
      dotEl.className = "tab-dot " + (msg.text === "connected" ? "ok" : (msg.text === "connecting" ? "warn" : "err"));
      if (msg.text === "disconnected") es.close();
    } else if (msg.type === "data") appendTerm(termEl, msg.text);
    else if (msg.type === "sys") appendTerm(termEl, msg.text, "c-info");
    else if (msg.type === "err") appendTerm(termEl, msg.text, "c-err");
  };
  es.onerror = () => { es.close(); dotEl.className = "tab-dot err"; };

  switchTab(sid);
  cmdEl.focus();
}

async function openTelnetSession(h) {
  const res = await fetch("/api/telnet/open", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      host_id: h.id, host: h.host, port: h.port, encoding: h.encoding, line_ending: h.line_ending, name: h.name,
      username: h.username || "", password: h.password || "", enable_cmd: h.enable_cmd || "enable",
      enable_password: h.enable_password || "", auto_login: !!h.auto_login, init_script: h.init_script || "",
    }),
  });
  const data = await res.json();
  mountConsoleTab(data.session_id, h.name, `(${h.host}:${h.port} · ${h.encoding.toUpperCase()})`, h.line_ending || "CRLF", false, h.init_script || "", h);
}

async function openSerialSession(payload) {
  const res = await fetch("/api/serial/open", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  mountConsoleTab(
    data.session_id,
    payload.name || payload.port_name,
    `(Serial ${payload.port_name} @ ${payload.baudrate} · ${payload.encoding.toUpperCase()})`,
    payload.line_ending || "CRLF",
    true,
    payload.init_script || "",
    payload.host_id ? (state.hosts.find((x) => x.id === payload.host_id) || null) : null
  );
}

async function closeSessionTab(sid) {
  const ctx = state.sessions.get(sid);
  if (ctx) {
    if (ctx.es) ctx.es.close();
    await fetch(`/api/session/close/${encodeURIComponent(sid)}`, { method: "POST" });
    state.sessions.delete(sid);
  }
  document.querySelector(`.tab[data-tab="${sid}"]`)?.remove();
  $(`panel-${sid}`)?.remove();
  switchTab("ping");
}

// ---------------- Serial Port Discovery ----------------
async function refreshSerialPorts() {
  const res = await fetch("/api/serial/ports");
  const data = await res.json();
  $("serialStatusHint").innerHTML = data.has_pyserial
    ? `<span class="c-ok">pyserial 사용 가능</span>`
    : `<span class="c-warn">pyserial 미설치 (실제 연결 시 <code>pip install pyserial</code> 필요)</span>`;
  const ports = data.ports || [];
  $("serPortList").innerHTML = ports.map((p) => `<option value="${escapeHtml(p.device)}">${escapeHtml(p.description)}</option>`).join("");
  if (ports.length && !$("serPort").value) $("serPort").value = ports[0].device;
  $("serDetectedList").innerHTML = ports.length
    ? ports.map((p) => `<div style="margin:3px 0;font-family:var(--mono)">• <b>${escapeHtml(p.device)}</b> — ${escapeHtml(p.description)}</div>`).join("")
    : "현재 감지된 COM 포트가 없습니다. USB-to-Serial 어댑터 연결 후 새로고침하거나 포트명(예: COM3)을 직접 입력하세요.";
}

// ---------------- TCP Ping ----------------
function runPingFor(h) {
  if (h.protocol === "serial") { alert("시리얼 장비는 TCP Ping을 지원하지 않습니다."); return; }
  $("pingHost").value = h.host;
  $("pingPort").value = h.port;
  $("pingMode").value = "tcp";
  syncPingMode();
  switchTab("ping");
  startPing();
}
function stopPing() { if (state.pingES) { state.pingES.close(); state.pingES = null; } $("btnPingStart").disabled = false; $("btnPingStop").disabled = true; }
function syncPingMode() {
  const isTcp = $("pingMode").value === "tcp";
  $("pingPortWrap").style.display = isTcp ? "flex" : "none";
  $("btnPingStart").textContent = isTcp ? "TCP Ping 시작" : "ICMP Ping 시작";
}
$("pingMode").addEventListener("change", syncPingMode);
syncPingMode();

function startPing() {
  stopPing();
  const params = new URLSearchParams({
    mode: $("pingMode").value,
    host: $("pingHost").value.trim(),
    port: $("pingPort").value,
    count: $("pingCount").value,
    timeout: $("pingTimeout").value,
    continuous: $("pingContinuous").checked ? "1" : "0",
  });
  const out = $("pingOutput");
  $("btnPingStart").disabled = true; $("btnPingStop").disabled = false;
  const es = new EventSource(`/api/ping/stream?${params.toString()}`);
  state.pingES = es;
  es.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.type === "line") appendTerm(out, msg.text + "\n", msg.cls || "");
    else if (msg.type === "stats") {
      $("pingStats").innerHTML = `<span>전송: <b>${msg.sent}</b></span><span>성공: <b class="c-ok">${msg.ok}</b></span><span>손실: <b class="c-err">${msg.loss} (${msg.loss_pct}%)</b></span><span>최소: <b>${msg.min_ms}</b></span><span>평균: <b>${msg.avg_ms}</b></span><span>최대: <b>${msg.max_ms}</b></span>`;
    } else if (msg.type === "done") stopPing();
  };
  es.onerror = () => stopPing();
}

// ---------------- TCP Tracert ----------------
function runTracertFor(h) {
  if (h.protocol === "serial") { alert("시리얼 장비는 TCP Tracert를 지원하지 않습니다."); return; }
  $("trHost").value = h.host;
  $("trPort").value = h.port;
  switchTab("tracert");
  startTracert();
}
function stopTracert() { if (state.trES) { state.trES.close(); state.trES = null; } $("btnTrStart").disabled = false; $("btnTrStop").disabled = true; }
function syncTrMode() {
  const isTcp = $("trMode").value === "tcp";
  $("trPortWrap").style.display = isTcp ? "flex" : "none";
  $("btnTrStart").textContent = isTcp ? "TCP Tracert 시작" : "ICMP Tracert 시작";
}
$("trMode").addEventListener("change", syncTrMode);
syncTrMode();

function startTracert() {
  stopTracert();
  const params = new URLSearchParams({
    mode: $("trMode").value,
    host: $("trHost").value.trim(),
    port: $("trPort").value,
    max_hops: $("trMaxHops").value,
    timeout_ms: $("trTimeoutMs").value,
    rdns: $("trRdns").checked ? "1" : "0",
  });
  const out = $("trOutput");
  $("btnTrStart").disabled = true; $("btnTrStop").disabled = false;
  const es = new EventSource(`/api/tracert/stream?${params.toString()}`);
  state.trES = es;
  es.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.type === "line") appendTerm(out, msg.text + "\n", msg.cls || "");
    else if (msg.type === "done") stopTracert();
  };
  es.onerror = () => stopTracert();
}

// ---------------- Wire Events ----------------
$("btnCollapseAll").onclick = () => {
  state.hosts.forEach((h) => state.collapsedRegions.add(h.region));
  renderTree();
};
$("btnExpandAll").onclick = () => {
  state.collapsedRegions.clear();
  renderTree();
};
$("searchInput").addEventListener("input", renderTree);
$("favOnly").addEventListener("change", renderTree);
$("btnAddHost").onclick = () => openModal(null);
$("btnEditHost").onclick = () => { const h = getSelectedHost(); if (!h) { alert("편집할 장비를 선택하세요."); return; } openModal(h); };
$("btnDelHost").onclick = deleteSelected;
$("btnModalCancel").onclick = () => $("hostModal").classList.remove("open");
$("btnModalSave").onclick = saveModal;

$("btnBulkHost").onclick = () => { setBulkMode("paste"); $("bulkModal").classList.add("open"); };
$("bulkTabPaste").onclick = () => setBulkMode("paste");
$("bulkTabRange").onclick = () => setBulkMode("range");
$("btnBulkCancel").onclick = () => $("bulkModal").classList.remove("open");
$("btnBulkSubmit").onclick = submitBulk;

const openBackupModal = () => { $("backupModal").classList.add("open"); refreshBackups(); };
$("btnOpenBackup").onclick = openBackupModal;
$("btnHeaderBackup").onclick = openBackupModal;
$("btnBackupClose").onclick = () => $("backupModal").classList.remove("open");
$("btnCreateBackup").onclick = async () => {
  const res = await fetch("/api/backups/create", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ label: $("backupLabel").value.trim() || "manual" }),
  });
  const data = await res.json();
  $("backupLabel").value = "";
  alert(`백업 생성 완료: ${data.backup?.name}`);
  await refreshBackups();
};
$("btnUploadBackup").onclick = () => $("backupFileInput").click();
$("backupFileInput").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const text = await file.text();
  const res = await fetch("/api/backups/upload", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: text,
  });
  const data = await res.json();
  e.target.value = "";
  if (!res.ok) { alert(data.error || "복원 실패"); return; }
  alert(`파일에서 ${data.count}개 장비를 복원했습니다.`);
  await loadHosts();
  await refreshBackups();
});

$("btnQuickConnect").onclick = () => { const h = getSelectedHost(); if (h) connectHost(h); else alert("장비를 선택하세요."); };
$("btnQuickPing").onclick = () => { const h = getSelectedHost(); if (h) runPingFor(h); else switchTab("ping"); };
$("btnQuickTracert").onclick = () => { const h = getSelectedHost(); if (h) runTracertFor(h); else switchTab("tracert"); };

$("btnExportCsv").onclick = () => { window.location.href = "/api/hosts/export.csv"; };
$("btnImportCsv").onclick = () => $("csvFileInput").click();
$("csvFileInput").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const text = await file.text();
  const res = await fetch("/api/hosts/import", {
    method: "POST",
    headers: { "Content-Type": "text/csv; charset=utf-8" },
    body: text,
  });
  const data = await res.json();
  alert(`${data.added || 0}개 장비를 가져왔습니다.`);
  e.target.value = "";
  loadHosts();
});

$("btnRefreshPorts").onclick = refreshSerialPorts;
$("btnSerialConnect").onclick = () => {
  const p = $("serPort").value.trim();
  if (!p) { alert("COM 포트를 입력하거나 선택하세요."); return; }
  openSerialSession({
    port_name: p,
    baudrate: parseInt($("serBaud").value, 10),
    bytesize: parseInt($("serByteSize").value, 10),
    parity: $("serParity").value,
    stopbits: parseFloat($("serStop").value),
    encoding: $("serEnc").value,
    line_ending: "CRLF",
    name: p,
  });
};

const syncQuickProto = () => {
  const isSer = $("quickProto").value === "serial";
  $("quickPort").style.display = isSer ? "none" : "inline-block";
  $("quickBaud").style.display = isSer ? "inline-block" : "none";
  $("quickHost").placeholder = isSer ? "COM 포트 (예: COM3)" : "IPv4/IPv6 또는 호스트 (예: 192.168.0.1, ::1)";
  $("btnManualPing").style.display = isSer ? "none" : "inline-flex";
};
$("quickProto").addEventListener("change", syncQuickProto);
syncQuickProto();

const doManualTelnet = () => {
  const host = $("quickHost").value.trim();
  if (!host) { alert("접속할 IP/호스트 또는 COM 포트를 입력하세요."); $("quickHost").focus(); return; }
  const encoding = $("quickEnc").value || "utf-8";
  if ($("quickProto").value === "serial") {
    openSerialSession({
      port_name: host, baudrate: parseInt($("quickBaud").value, 10),
      bytesize: 8, parity: "N", stopbits: 1, encoding, line_ending: "CRLF", name: host,
    });
  } else {
    const port = Math.max(1, Math.min(65535, parseInt($("quickPort").value || "23", 10)));
    const label = host.includes(":") && !host.startsWith("[") ? `[${host}]:${port}` : `${host}:${port}`;
    openTelnetSession({ id: "", name: label, host, port, encoding, line_ending: "CRLF" });
  }
};
$("btnManualTelnet").onclick = doManualTelnet;
$("quickHost").addEventListener("keydown", (e) => { if (e.key === "Enter") doManualTelnet(); });
$("quickPort").addEventListener("keydown", (e) => { if (e.key === "Enter") doManualTelnet(); });
$("btnManualPing").onclick = () => {
  const host = $("quickHost").value.trim();
  if (!host) { alert("IP 또는 호스트를 입력하세요."); $("quickHost").focus(); return; }
  $("pingHost").value = host;
  $("pingPort").value = $("quickPort").value || "23";
  switchTab("ping");
  startPing();
};

$("btnPingStart").onclick = startPing;
$("btnPingStop").onclick = stopPing;
$("btnPingClear").onclick = () => {
  $("pingOutput").innerHTML = "";
  $("pingStats").innerHTML = `<span>전송: <b>0</b></span><span>성공: <b class="c-ok">0</b></span><span>손실: <b class="c-err">0 (0.0%)</b></span><span>최소: <b>-</b></span><span>평균: <b>-</b></span><span>최대: <b>-</b></span>`;
};
// ---------------- Port Scan ----------------
function runScanFor(h) {
  if (h.protocol === "serial") { alert("시리얼 장비는 포트 스캔을 지원하지 않습니다."); return; }
  $("psHost").value = h.host;
  switchTab("portscan");
  startPortScan();
}
function stopPortScan() {
  if (state.psES) { state.psES.close(); state.psES = null; }
  $("btnPsStart").disabled = false;
  $("btnPsStop").disabled = true;
}
function syncPsMode() {
  const isTcp = $("psMode").value === "tcp";
  $("psPortsWrap").style.display = isTcp ? "flex" : "none";
}
$("psMode").addEventListener("change", syncPsMode);
syncPsMode();

function startPortScan() {
  stopPortScan();
  const mode = $("psMode").value;
  const host = $("psHost").value.trim();
  const ports = $("psPorts").value.trim();
  if (!host || (mode === "tcp" && !ports)) { alert("대상 IP 범위와 포트를 확인하세요."); return; }
  const params = new URLSearchParams({
    mode,
    host,
    ports,
    timeout: $("psTimeout").value,
    workers: $("psWorkers").value,
    open_only: $("psOpenOnly").checked ? "1" : "0",
  });
  const out = $("psOutput");
  $("btnPsStart").disabled = true;
  $("btnPsStop").disabled = false;
  const es = new EventSource(`/api/portscan/stream?${params.toString()}`);
  state.psES = es;
  es.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.type === "line") appendTerm(out, msg.text + "\n", msg.cls || "");
    else if (msg.type === "open_port") {
      const row = document.createElement("div");
      row.style.display = "flex";
      row.style.alignItems = "center";
      row.style.gap = "10px";
      row.style.padding = "2px 0";
      const ep = msg.endpoint || (msg.ip.includes(":") ? `[${msg.ip}]:${msg.port}` : `${msg.ip}:${msg.port}`);
      const label = msg.port ? `[OPEN] ${ep}  (${msg.service})  ${msg.rtt_ms}ms` : `[ALIVE] ${msg.ip}  ${msg.detail || ""}  ${msg.rtt_ms}ms`;
      row.innerHTML = `<span class="c-ok" style="min-width:300px">${escapeHtml(label)}</span>`;
      const btn = document.createElement("button");
      btn.className = "btn btn-sm btn-primary";
      btn.textContent = "Telnet 접속";
      const targetPort = msg.port || 23;
      btn.onclick = () => openTelnetSession({ id: "", name: msg.ip.includes(":") ? `[${msg.ip}]:${targetPort}` : `${msg.ip}:${targetPort}`, host: msg.ip, port: targetPort, encoding: "utf-8", line_ending: "CRLF" });
      row.appendChild(btn);
      out.appendChild(row);
      out.scrollTop = out.scrollHeight;
    } else if (msg.type === "stats") {
      $("psStats").innerHTML = `<span>진행: <b>${msg.done} / ${msg.total}</b></span><span>열림: <b class="c-ok">${msg.open}</b></span><span>상태: <b>${escapeHtml(msg.state)}</b></span>`;
    } else if (msg.type === "done") stopPortScan();
  };
  es.onerror = () => stopPortScan();
}
document.querySelectorAll("[data-pspreset]").forEach((btn) => {
  btn.onclick = () => { $("psPorts").value = btn.getAttribute("data-pspreset"); };
});
$("btnPsStart").onclick = startPortScan;
$("btnPsStop").onclick = stopPortScan;
$("btnPsClear").onclick = () => {
  $("psOutput").innerHTML = "";
  $("psStats").innerHTML = `<span>진행: <b>0 / 0</b></span><span>열림: <b class="c-ok">0</b></span><span>상태: <b>대기</b></span>`;
};
$("btnQuickScan").onclick = () => { const h = getSelectedHost(); if (h) runScanFor(h); else switchTab("portscan"); };

$("btnTrStart").onclick = startTracert;
$("btnTrStop").onclick = stopTracert;
$("btnTrClear").onclick = () => { $("trOutput").innerHTML = ""; };

let activeMacroCtx = null;
function openMacroModal(ctx) {
  activeMacroCtx = ctx;
  $("macroModalTitle").textContent = `빠른 명령어 편집 — ${ctx.hostName || "현재 탭"}${ctx.hostId ? " (장비별 저장)" : " (임시)"}`;
  $("macroEditorText").value = (ctx.macros || []).map((m) => m.label === m.cmd ? m.cmd : `${m.label}|${m.cmd}`).join("\n");
  $("macroModal").classList.add("open");
}
$("btnMacroCancel").onclick = () => $("macroModal").classList.remove("open");
$("btnMacroResetDefault").onclick = () => {
  $("macroEditorText").value = MACROS.map((m) => m.label === m.cmd ? m.cmd : `${m.label}|${m.cmd}`).join("\n");
};
$("btnMacroSave").onclick = async () => {
  if (!activeMacroCtx) return;
  const parsed = [];
  for (const raw of $("macroEditorText").value.split(/\r?\n/)) {
    const line = raw.trim();
    if (!line) continue;
    if (line.includes("|")) {
      const idx = line.indexOf("|");
      const label = line.slice(0, idx).trim();
      const cmd = line.slice(idx + 1).trim();
      if (cmd) parsed.push({ label: label || cmd, cmd });
    } else {
      parsed.push({ label: line, cmd: line });
    }
  }
  activeMacroCtx.macros = parsed;
  activeMacroCtx.renderMacroBar();
  if (activeMacroCtx.hostId) {
    const res = await fetch(`/api/hosts/${encodeURIComponent(activeMacroCtx.hostId)}/macros`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ macros: parsed }),
    });
    if (res.ok) {
      const d = await res.json();
      const h = state.hosts.find((x) => x.id === activeMacroCtx.hostId);
      if (h && d.host) h.macros = d.host.macros;
    }
  }
  $("macroModal").classList.remove("open");
};

let activeScriptSid = null;
let cachedScripts = [];
async function refreshScripts() {
  const res = await fetch("/api/scripts");
  const data = await res.json();
  cachedScripts = data.scripts || [];
  $("scrPresetSelect").innerHTML = cachedScripts.map((s) => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}</option>`).join("");
}
async function openScriptModal(sid, initText = "") {
  activeScriptSid = sid;
  await refreshScripts();
  $("scrContent").value = initText || (cachedScripts[0]?.content || "");
  $("scrName").value = "";
  $("scriptModal").classList.add("open");
}
$("btnScrClose").onclick = () => $("scriptModal").classList.remove("open");
$("btnScrLoad").onclick = () => {
  const s = cachedScripts.find((x) => x.id === $("scrPresetSelect").value);
  if (s) { $("scrName").value = s.name; $("scrContent").value = s.content; }
};
$("btnScrSave").onclick = async () => {
  const name = $("scrName").value.trim();
  const content = $("scrContent").value;
  if (!name) { alert("저장할 프리셋 이름을 입력하세요."); return; }
  await fetch("/api/scripts", {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, content }),
  });
  await refreshScripts();
  alert("프리셋을 저장했습니다.");
};
$("btnScrDel").onclick = async () => {
  const id = $("scrPresetSelect").value;
  if (!id || !confirm("선택한 프리셋을 삭제할까요?")) return;
  await fetch(`/api/scripts/${encodeURIComponent(id)}`, { method: "DELETE" });
  await refreshScripts();
};
$("btnScrRun").onclick = async () => {
  if (!activeScriptSid) return;
  const content = $("scrContent").value;
  if (!content.trim()) { alert("실행할 스크립트를 입력하세요."); return; }
  const res = await fetch("/api/session/script", {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ session_id: activeScriptSid, script: content }),
  });
  const data = await res.json();
  if (!res.ok) { alert(data.error || "실행 실패"); return; }
  $("scriptModal").classList.remove("open");
};

async function refreshLocalNetwork() {
  const box = $("localNetItems");
  try {
    const res = await fetch("/api/local/network");
    const data = await res.json();
    const list = (data.adapters || []).filter((a) => a.ipv4 || (a.ipv6 && a.ipv6.length));
    if (!list.length) {
      box.textContent = "활성 네트워크 어댑터 없음";
      return;
    }
    const kindLabel = { wired: "유선", wireless: "무선", virtual: "가상", other: "기타", loopback: "루프백" };
    const kindColor = { wired: "var(--accent)", wireless: "var(--ok)", virtual: "var(--muted)", other: "var(--muted)" };
    box.innerHTML = "";
    for (const a of list) {
      if (a.kind === "virtual" && list.some((x) => x.kind === "wired" || x.kind === "wireless")) continue;
      const chip = document.createElement("span");
      chip.style.cssText = "display:inline-flex;align-items:center;gap:5px;padding:2px 9px;border-radius:999px;background:var(--surface);border:1px solid var(--border);box-shadow:var(--shadow-sm);font-family:var(--mono);font-size:11px;font-variant-numeric:tabular-nums;";
      const kl = kindLabel[a.kind] || "기타";
      const kc = kindColor[a.kind] || "#cbd5e1";
      const ipText = a.ipv4
        ? `${a.ipv4}${a.prefix !== null && a.prefix !== undefined ? "/" + a.prefix : ""}${a.netmask ? " (" + a.netmask + ")" : ""}`
        : (a.ipv6?.[0] || "-");
      const macText = a.mac ? ` <span style="color:var(--warn)">MAC ${escapeHtml(a.mac)}</span>` : "";
      chip.innerHTML = `<b style="color:${kc};font-family:var(--sans)">[${kl}]</b> <span style="color:var(--muted)">${escapeHtml(a.name)}</span> <span style="color:var(--text)">${escapeHtml(ipText)}</span>${macText}`;
      if (a.cidr) {
        chip.title = `클릭 시 IP/포트 스캔에 ${a.cidr} 대역 입력`;
        chip.style.cursor = "pointer";
        chip.onclick = () => {
          $("psHost").value = a.cidr;
          switchTab("portscan");
        };
      }
      box.appendChild(chip);
    }
    if (data.hostname) {
      const hn = document.createElement("span");
      hn.className = "hint";
      hn.textContent = `(${data.hostname})`;
      box.appendChild(hn);
    }
  } catch (e) {
    box.textContent = "로컬 네트워크 조회 실패";
  }
}
$("btnRefreshNet").onclick = refreshLocalNetwork;

let lastCidrResult = null;
async function runCidrCalc() {
  const cidr = $("cidrInput").value.trim();
  const split = $("cidrSplit").value.trim();
  if (!cidr) { alert("IP 또는 CIDR을 입력하세요."); return; }
  const params = new URLSearchParams({ cidr });
  if (split) params.set("split_prefix", split);
  const res = await fetch(`/api/cidr/calc?${params.toString()}`);
  const data = await res.json();
  const sum = $("cidrSummary");
  const out = $("cidrOutput");
  if (!res.ok) {
    sum.style.display = "none";
    out.innerHTML = `<div class="c-err">[오류] ${escapeHtml(data.error || "계산 실패")}</div>`;
    lastCidrResult = null;
    return;
  }
  lastCidrResult = data;
  sum.style.display = "flex";
  const scope = data.is_loopback ? "루프백" : (data.is_private ? "사설(Private)" : (data.is_global ? "공인(Public)" : "특수"));
  sum.innerHTML = `
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:8px;font-family:var(--mono);font-size:12px;">
      <div><span class="hint">네트워크(CIDR)</span><div class="c-info" style="font-weight:700">${escapeHtml(data.network_cidr)}</div></div>
      <div><span class="hint">버전 / 클래스</span><div>IPv${data.version} · ${escapeHtml(data.ip_class)} (${scope})</div></div>
      <div><span class="hint">서브넷 마스크 (/${data.prefixlen})</span><div>${escapeHtml(data.netmask)}</div></div>
      <div><span class="hint">와일드카드 마스크</span><div>${escapeHtml(data.wildcard_mask)}</div></div>
      <div><span class="hint">사용 가능 IP 범위</span><div class="c-ok">${escapeHtml(data.first_usable)} ~ ${escapeHtml(data.last_usable)}</div></div>
      <div><span class="hint">브로드캐스트</span><div>${escapeHtml(data.broadcast_address)}</div></div>
      <div><span class="hint">총 IP / 사용 가능 호스트</span><div>${escapeHtml(data.total_addresses)} / <b class="c-ok">${escapeHtml(data.usable_hosts)}</b></div></div>
      ${data.binary_netmask !== "-" ? `<div><span class="hint">이진 서브넷 마스크</span><div style="font-size:11px">${escapeHtml(data.binary_netmask)}</div></div>` : ""}
    </div>
  `;
  if (data.subnets && data.subnets.length) {
    const rows = data.subnets.map((sn) => `
      <tr style="border-bottom:1px solid #1e293b;">
        <td style="padding:4px 8px;color:#94a3b8">${sn.index}</td>
        <td style="padding:4px 8px;color:#38bdf8">${escapeHtml(sn.cidr)}</td>
        <td style="padding:4px 8px;color:#4ade80">${escapeHtml(sn.first_usable)} ~ ${escapeHtml(sn.last_usable)}</td>
        <td style="padding:4px 8px">${escapeHtml(sn.broadcast)}</td>
        <td style="padding:4px 8px;text-align:right">${escapeHtml(sn.usable)}</td>
      </tr>`).join("");
    out.innerHTML = `
      <div class="hint" style="margin-bottom:6px;">서브넷 분할 결과 (${data.subnets.length}개${data.split_note ? " · " + escapeHtml(data.split_note) : ""})</div>
      <table style="width:100%;border-collapse:collapse;font-family:var(--mono);font-size:12px;">
        <thead><tr style="text-align:left;border-bottom:1px solid #334155;color:#cbd5e1;">
          <th style="padding:4px 8px">#</th><th style="padding:4px 8px">서브넷 CIDR</th>
          <th style="padding:4px 8px">사용 가능 범위</th><th style="padding:4px 8px">브로드캐스트</th>
          <th style="padding:4px 8px;text-align:right">가용 호스트</th>
        </tr></thead>
        <tbody>${rows}</tbody>
      </table>`;
  } else {
    out.innerHTML = `<div class="hint">상단의 '서브넷 분할 프리픽스'(예: 26)를 입력하고 계산하면 분할 테이블이 여기에 표시됩니다.</div>`;
  }
}
$("btnCidrCalc").onclick = runCidrCalc;
$("cidrInput").addEventListener("keydown", (e) => { if (e.key === "Enter") runCidrCalc(); });
$("cidrSplit").addEventListener("keydown", (e) => { if (e.key === "Enter") runCidrCalc(); });
$("btnCidrToScan").onclick = () => {
  if (!lastCidrResult) { alert("먼저 CIDR 계산을 실행하세요."); return; }
  $("psHost").value = lastCidrResult.network_cidr;
  switchTab("portscan");
};
$("btnCidrToBulk").onclick = () => {
  if (!lastCidrResult || lastCidrResult.version !== 4) { alert("먼저 IPv4 CIDR 계산을 실행하세요."); return; }
  setBulkMode("range");
  $("brStart").value = lastCidrResult.first_usable;
  $("brEnd").value = lastCidrResult.last_usable;
  $("bulkModal").classList.add("open");
};

// ---------------- Theme Toggle (Light / Dark) ----------------
function applyTheme(t) {
  const valid = ["light", "dark", "classic"].includes(t) ? t : "light";
  document.documentElement.setAttribute("data-theme", valid);
  if ($("themeSelect")) $("themeSelect").value = valid;
  try { localStorage.setItem("ntm_theme", valid); } catch (e) {}
}
applyTheme((() => { try { return localStorage.getItem("ntm_theme") || "light"; } catch (e) { return "light"; } })());
$("themeSelect").addEventListener("change", (e) => applyTheme(e.target.value));

// ---------------- Command Palette (Ctrl+K / ⌘K) ----------------
function openCmdPalette() {
  $("cmdModal").classList.add("open");
  $("cmdSearch").value = "";
  renderCmdList();
  $("cmdSearch").focus();
}
function renderCmdList() {
  const q = $("cmdSearch").value.trim().toLowerCase();
  const actions = [
    { label: "Ping (ICMP / TCP) 탭", sub: "이동", run: () => switchTab("ping") },
    { label: "Tracert (ICMP / TCP) 탭", sub: "이동", run: () => switchTab("tracert") },
    { label: "IP / 포트 스캔 탭", sub: "이동", run: () => switchTab("portscan") },
    { label: "CIDR 계산기 탭", sub: "이동", run: () => switchTab("cidr") },
    { label: "시리얼(COM) 탭", sub: "이동", run: () => switchTab("serial") },
    { label: "백업 / 복원 열기", sub: "관리", run: () => openBackupModal() },
    { label: "모든 지역 펼치기", sub: "목록", run: () => $("btnExpandAll").click() },
    { label: "모든 지역 접기", sub: "목록", run: () => $("btnCollapseAll").click() },
    { label: "테마: Apple 라이트", sub: "디자인", run: () => applyTheme("light") },
    { label: "테마: Apple 다크", sub: "디자인", run: () => applyTheme("dark") },
    { label: "테마: 기존 클래식", sub: "디자인", run: () => applyTheme("classic") },
  ];
  const hostItems = state.hosts.map((h) => ({
    label: `${h.favorite ? "★ " : ""}${h.name}`,
    sub: `${h.region} · ${h.protocol === "serial" ? h.host : (h.host + ":" + h.port)}`,
    run: () => connectHost(h),
  }));
  const all = [...hostItems, ...actions].filter((it) => !q || `${it.label} ${it.sub}`.toLowerCase().includes(q)).slice(0, 20);
  const box = $("cmdList");
  box.innerHTML = "";
  if (!all.length) {
    box.innerHTML = `<div class="empty-state" style="padding:16px">검색 결과 없음</div>`;
    return;
  }
  all.forEach((it) => {
    const el = document.createElement("div");
    el.className = "cmd-item";
    el.innerHTML = `<span><b>${escapeHtml(it.label)}</b></span><span class="sub">${escapeHtml(it.sub)}</span>`;
    el.onclick = () => { $("cmdModal").classList.remove("open"); it.run(); };
    box.appendChild(el);
  });
}
$("btnCmdPalette").onclick = openCmdPalette;
$("cmdSearch").addEventListener("input", renderCmdList);
$("cmdSearch").addEventListener("keydown", (e) => {
  if (e.key === "Escape") $("cmdModal").classList.remove("open");
  else if (e.key === "Enter") {
    const first = $("cmdList").querySelector(".cmd-item");
    if (first) first.click();
  }
});
$("cmdModal").addEventListener("click", (e) => {
  if (e.target === $("cmdModal")) $("cmdModal").classList.remove("open");
});
document.addEventListener("keydown", (e) => {
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
    e.preventDefault();
    openCmdPalette();
  }
});

loadHosts();
refreshSerialPorts();
refreshLocalNetwork();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# HTTP 요청 핸들러
# ---------------------------------------------------------------------------
class NetTelnetHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args) -> None:
        return

    def _send_json(self, payload: Dict, status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_body(self) -> bytes:
        length = int(self.headers.get("Content-Length", "0"))
        return self.rfile.read(length) if length > 0 else b""

    def _sse_headers(self) -> None:
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream; charset=utf-8")
        self.send_header("Cache-Control", "no-cache")
        self.send_header("Connection", "close")
        self.send_header("X-Accel-Buffering", "no")
        self.close_connection = True
        self.end_headers()

    def _sse_send(self, payload: Dict) -> None:
        msg = f"data: {json.dumps(payload, ensure_ascii=False)}\n\n".encode("utf-8")
        self.wfile.write(msg)
        self.wfile.flush()

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            body = INDEX_HTML.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if path == "/api/hosts":
            self._send_json({"hosts": STORE.list_all()})
            return

        if path == "/api/hosts/export.csv":
            csv_bytes = STORE.export_csv_text().encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/csv; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="net_telnet_hosts.csv"')
            self.send_header("Content-Length", str(len(csv_bytes)))
            self.end_headers()
            self.wfile.write(csv_bytes)
            return

        if path == "/api/backups":
            self._send_json({"backups": STORE.list_backups()})
            return

        if path.startswith("/api/backups/download/"):
            name = urllib.parse.unquote(path.split("/api/backups/download/", 1)[1])
            p = STORE.get_backup_path(name)
            if not p:
                self._send_json({"error": "백업을 찾을 수 없습니다."}, status=404)
                return
            raw = p.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Disposition", f'attachment; filename="{p.name}"')
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
            return

        if path == "/api/scripts":
            self._send_json({"scripts": SCRIPTS.list_all()})
            return

        if path == "/api/cidr/calc":
            cidr_val = (qs.get("cidr") or [""])[0]
            sp_raw = (qs.get("split_prefix") or [""])[0].strip()
            sp_int = None
            if sp_raw:
                try:
                    sp_int = int(sp_raw)
                except ValueError:
                    self._send_json({"error": "분할 프리픽스는 숫자여야 합니다."}, status=400)
                    return
            res, err = calculate_cidr(cidr_val, sp_int)
            if err:
                self._send_json({"error": err}, status=400)
                return
            self._send_json(res)
            return

        if path == "/api/local/network":
            self._send_json(get_local_network_info())
            return

        if path == "/api/serial/ports":
            self._send_json({"has_pyserial": HAS_PYSERIAL, "ports": list_serial_ports()})
            return

        if path.startswith("/api/session/stream/") or path.startswith("/api/telnet/stream/"):
            sid = urllib.parse.unquote(path.split("/stream/", 1)[1])
            sess = SESSIONS.get(sid)
            if not sess:
                self._send_json({"error": "세션을 찾을 수 없습니다."}, status=404)
                return
            self._sse_headers()
            try:
                while True:
                    try:
                        ev = sess.events.get(timeout=0.5)
                        self._sse_send(ev)
                        if ev.get("type") == "status" and ev.get("text") == "disconnected":
                            break
                    except queue.Empty:
                        if sess.closed:
                            self._sse_send({"type": "status", "text": "disconnected"})
                            break
                        self.wfile.write(b": keepalive\n\n")
                        self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError, OSError):
                pass
            return

        if path.startswith("/api/session/log/") or path.startswith("/api/telnet/log/"):
            sid = urllib.parse.unquote(path.split("/log/", 1)[1])
            sess = SESSIONS.get(sid)
            if not sess:
                self._send_json({"error": "세션을 찾을 수 없습니다."}, status=404)
                return
            content = "".join(sess.transcript).encode("utf-8")
            fname = re.sub(r"[^0-9A-Za-z_-]+", "_", sess.target) + f"_{datetime.now():%Y%m%d_%H%M%S}.log"
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        if path == "/api/ping/stream":
            self._handle_ping_stream(qs)
            return

        if path == "/api/tracert/stream":
            self._handle_tracert_stream(qs)
            return

        if path == "/api/portscan/stream":
            self._handle_portscan_stream(qs)
            return

        self._send_json({"error": "Not Found"}, status=HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/hosts":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                if not str(data.get("host") or "").strip():
                    self._send_json({"error": "host 필수"}, status=400)
                    return
                entry = STORE.upsert(data)
                self._send_json({"host": entry.to_dict()})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path.startswith("/api/hosts/") and path.endswith("/macros"):
            hid = urllib.parse.unquote(path[len("/api/hosts/"):-len("/macros")])
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                macros = data.get("macros") or []
                if not isinstance(macros, list):
                    self._send_json({"error": "macros 배열 필요"}, status=400)
                    return
                updated = STORE.update_macros(hid, macros)
                if not updated:
                    self._send_json({"error": "장비를 찾을 수 없습니다."}, status=404)
                    return
                self._send_json({"ok": True, "host": updated.to_dict()})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/hosts/bulk":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                items = data.get("items") or []
                if not isinstance(items, list):
                    self._send_json({"error": "items 배열 필요"}, status=400)
                    return
                added, skipped = STORE.bulk_add(items, bool(data.get("skip_duplicates", True)))
                self._send_json({"added": added, "skipped": skipped})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/hosts/bulk_range":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                start_ip = ipaddress.IPv4Address(str(data.get("start_ip") or "").strip())
                end_ip = ipaddress.IPv4Address(str(data.get("end_ip") or "").strip())
                if int(end_ip) < int(start_ip):
                    self._send_json({"error": "끝 IP가 시작 IP보다 작습니다."}, status=400)
                    return
                count = int(end_ip) - int(start_ip) + 1
                if count > 254:
                    self._send_json({"error": "한 번에 최대 254개까지만 생성할 수 있습니다."}, status=400)
                    return
                region = str(data.get("region") or DEFAULT_REGION).strip()
                prefix = str(data.get("prefix") or "장비-")
                port = max(1, min(65535, int(data.get("port") or 23)))
                encoding = str(data.get("encoding") or "utf-8")
                tags = str(data.get("tags") or "")
                items = []
                for idx in range(count):
                    ip_str = str(ipaddress.IPv4Address(int(start_ip) + idx))
                    items.append(
                        {
                            "region": region,
                            "name": f"{prefix}{ip_str.split('.')[-1]}",
                            "protocol": "telnet",
                            "host": ip_str,
                            "port": port,
                            "encoding": encoding,
                            "tags": tags,
                        }
                    )
                added, skipped = STORE.bulk_add(items, bool(data.get("skip_duplicates", True)))
                self._send_json({"added": added, "skipped": skipped})
            except Exception as exc:
                self._send_json({"error": f"IP 대역 처리 오류: {exc}"}, status=400)
            return

        if path == "/api/hosts/import":
            try:
                text = self._read_body().decode("utf-8", errors="replace")
                added = STORE.import_csv_text(text)
                self._send_json({"added": added})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/backups/create":
            try:
                data = json.loads(self._read_body().decode("utf-8") or "{}")
                info = STORE.create_backup(str(data.get("label") or "manual"))
                self._send_json({"backup": info})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/backups/restore":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                ok, err, cnt = STORE.restore_backup_file(str(data.get("name") or ""))
                if not ok:
                    self._send_json({"error": err}, status=400)
                    return
                self._send_json({"ok": True, "count": cnt})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/backups/upload":
            try:
                text = self._read_body().decode("utf-8", errors="replace")
                ok, err, cnt = STORE.restore_from_json_text(text)
                if not ok:
                    self._send_json({"error": err}, status=400)
                    return
                self._send_json({"ok": True, "count": cnt})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/telnet/open":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                host = str(data.get("host") or "").strip()
                port = max(1, min(65535, int(data.get("port") or 23)))
                encoding = str(data.get("encoding") or "utf-8")
                line_ending = str(data.get("line_ending") or "CRLF")
                name = str(data.get("name") or f"{host}:{port}")
                host_id = str(data.get("host_id") or "")
                if host_id:
                    STORE.touch_connected(host_id)
                sess = TelnetSession(host, port, encoding, line_ending, name)
                sess.set_credentials(data)
                SESSIONS.register(sess)
                if data.get("auto_login"):
                    sess.start_auto_login(run_init_script=True)
                self._send_json({"session_id": sess.id})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/serial/open":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                port_name = str(data.get("port_name") or "").strip()
                baudrate = int(data.get("baudrate") or 9600)
                bytesize = int(data.get("bytesize") or 8)
                parity = str(data.get("parity") or "N")
                stopbits = float(data.get("stopbits") or 1)
                encoding = str(data.get("encoding") or "utf-8")
                line_ending = str(data.get("line_ending") or "CRLF")
                name = str(data.get("name") or port_name)
                host_id = str(data.get("host_id") or "")
                if host_id:
                    STORE.touch_connected(host_id)
                sess = SerialSession(port_name, baudrate, bytesize, parity, stopbits, encoding, line_ending, name)
                sess.set_credentials(data)
                SESSIONS.register(sess)
                if data.get("auto_login"):
                    sess.start_auto_login(run_init_script=True)
                self._send_json({"session_id": sess.id})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path in ("/api/session/send", "/api/telnet/send"):
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                sess = SESSIONS.get(str(data.get("session_id") or ""))
                if not sess:
                    self._send_json({"error": "세션 없음"}, status=404)
                    return
                ok, err = sess.send_text(
                    str(data.get("text") or ""),
                    bool(data.get("append_eol", True)),
                    data.get("line_ending"),
                )
                self._send_json({"ok": ok, "error": err}, status=200 if ok else 400)
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/scripts":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                self._send_json({"script": SCRIPTS.upsert(data)})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/session/autologin":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                sess = SESSIONS.get(str(data.get("session_id") or ""))
                if not sess:
                    self._send_json({"error": "세션 없음"}, status=404)
                    return
                if data.get("creds"):
                    sess.set_credentials(data["creds"])
                sess.start_auto_login(run_init_script=bool(data.get("run_init_script", False)))
                self._send_json({"ok": True})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path == "/api/session/script":
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                sess = SESSIONS.get(str(data.get("session_id") or ""))
                if not sess:
                    self._send_json({"error": "세션 없음"}, status=404)
                    return
                ok, err = sess.start_script(str(data.get("script") or ""), float(data.get("delay_s") or 0.35))
                self._send_json({"ok": ok, "error": err}, status=200 if ok else 400)
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path in ("/api/session/ctrl", "/api/telnet/ctrl"):
            try:
                data = json.loads(self._read_body().decode("utf-8"))
                sess = SESSIONS.get(str(data.get("session_id") or ""))
                if not sess:
                    self._send_json({"error": "세션 없음"}, status=404)
                    return
                key = str(data.get("key") or "")
                seq = b"\x03" if key == "ctrl_c" else b"\x04"
                ok, err = sess.send_raw_bytes(seq)
                self._send_json({"ok": ok, "error": err}, status=200 if ok else 400)
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=400)
            return

        if path.startswith("/api/session/close/") or path.startswith("/api/telnet/close/"):
            sid = urllib.parse.unquote(path.split("/close/", 1)[1])
            SESSIONS.close(sid)
            self._send_json({"ok": True})
            return

        self._send_json({"error": "Not Found"}, status=HTTPStatus.NOT_FOUND)

    def do_DELETE(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path.startswith("/api/hosts/"):
            host_id = urllib.parse.unquote(parsed.path.split("/api/hosts/", 1)[1])
            self._send_json({"ok": STORE.delete(host_id)})
            return
        if parsed.path.startswith("/api/scripts/"):
            sid = urllib.parse.unquote(parsed.path.split("/api/scripts/", 1)[1])
            self._send_json({"ok": SCRIPTS.delete(sid)})
            return
        if parsed.path.startswith("/api/backups/"):
            name = urllib.parse.unquote(parsed.path.split("/api/backups/", 1)[1])
            self._send_json({"ok": STORE.delete_backup(name)})
            return
        self._send_json({"error": "Not Found"}, status=HTTPStatus.NOT_FOUND)

    def _handle_ping_stream(self, qs: Dict[str, List[str]]) -> None:
        host = (qs.get("host") or [""])[0].strip()
        mode = (qs.get("mode") or ["tcp"])[0].strip().lower()
        if mode not in ("tcp", "icmp"):
            mode = "tcp"
        try:
            port = max(1, min(65535, int((qs.get("port") or ["23"])[0])))
            count = max(1, min(200, int((qs.get("count") or ["5"])[0])))
            timeout = max(0.3, min(15.0, float((qs.get("timeout") or ["2.0"])[0])))
            continuous = (qs.get("continuous") or ["0"])[0] == "1"
        except ValueError:
            self._send_json({"error": "파라미터 오류"}, status=400)
            return

        self._sse_headers()
        try:
            ip, err = resolve_hostname(host)
            if err or not ip:
                self._sse_send({"type": "line", "text": f"[오류] {err}", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            if mode == "icmp":
                self._sse_send({"type": "line", "text": f"ICMP Ping 시작: {host} [{ip}] (타임아웃 {timeout:.1f}s)", "cls": "c-info"})
            else:
                self._sse_send({"type": "line", "text": f"TCP Ping 시작: {host} [{ip}]:{port} (타임아웃 {timeout:.1f}s)", "cls": "c-info"})
            sent, rtts, seq = 0, [], 0
            while continuous or seq < count:
                seq += 1
                sent += 1
                ts = datetime.now().strftime("%H:%M:%S")
                if mode == "icmp":
                    ok, rtt_ms, ttl, msg = icmp_ping_once(ip, timeout)
                    if ok:
                        rtts.append(rtt_ms)
                        ttl_str = f"  TTL={ttl}" if ttl is not None else ""
                        self._sse_send({"type": "line", "text": f"[{ts}] seq={seq}  {ip}  응답 성공  time={rtt_ms:.2f}ms{ttl_str}", "cls": "c-ok"})
                    else:
                        self._sse_send({"type": "line", "text": f"[{ts}] seq={seq}  {ip}  {msg}", "cls": "c-err"})
                else:
                    ok, rtt_ms, msg = tcp_ping_once(ip, port, timeout)
                    if ok:
                        rtts.append(rtt_ms)
                        self._sse_send({"type": "line", "text": f"[{ts}] seq={seq}  {ip}:{port}  연결 성공  time={rtt_ms:.2f}ms", "cls": "c-ok"})
                    else:
                        self._sse_send({"type": "line", "text": f"[{ts}] seq={seq}  {ip}:{port}  {msg}  time={rtt_ms:.2f}ms", "cls": "c-err"})
                loss = sent - len(rtts)
                self._sse_send(
                    {
                        "type": "stats",
                        "sent": sent,
                        "ok": len(rtts),
                        "loss": loss,
                        "loss_pct": f"{(loss / sent) * 100:.1f}",
                        "min_ms": f"{min(rtts):.2f}ms" if rtts else "-",
                        "avg_ms": f"{sum(rtts)/len(rtts):.2f}ms" if rtts else "-",
                        "max_ms": f"{max(rtts):.2f}ms" if rtts else "-",
                    }
                )
                if continuous or seq < count:
                    time.sleep(0.8)
            done_label = f"ICMP Ping 완료 ({host})" if mode == "icmp" else f"TCP Ping 완료 ({host}:{port})"
            self._sse_send({"type": "line", "text": f"--- {done_label} ---\n", "cls": "c-info"})
            self._sse_send({"type": "done"})
        except (BrokenPipeError, ConnectionResetError, OSError):
            pass

    def _handle_tracert_stream(self, qs: Dict[str, List[str]]) -> None:
        host = (qs.get("host") or [""])[0].strip()
        mode = (qs.get("mode") or ["tcp"])[0].strip().lower()
        if mode not in ("tcp", "icmp"):
            mode = "tcp"
        try:
            port = max(1, min(65535, int((qs.get("port") or ["23"])[0])))
            max_hops = max(1, min(64, int((qs.get("max_hops") or ["20"])[0])))
            timeout_ms = max(100, min(10000, int((qs.get("timeout_ms") or ["1000"])[0])))
            do_rdns = (qs.get("rdns") or ["1"])[0] == "1"
        except ValueError:
            self._send_json({"error": "파라미터 오류"}, status=400)
            return

        self._sse_headers()
        proc: Optional[subprocess.Popen] = None
        try:
            ip, err = resolve_hostname(host)
            if err or not ip:
                self._sse_send({"type": "line", "text": f"[오류] {err}", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            is_v6 = is_ipv6_addr(ip)
            timeout_s = timeout_ms / 1000.0
            mode_label = "ICMP Tracert" if mode == "icmp" else "TCP Tracert"
            ep_label = f"{ip}" if mode == "icmp" else format_endpoint(ip, port)
            self._sse_send({"type": "line", "text": f"=== {mode_label} 시작: {host} -> {ep_label} ({'IPv6' if is_v6 else 'IPv4'}, 최대 {max_hops}홉) ===", "cls": "c-info"})

            raw_done = False
            if mode == "tcp" and not is_v6:
                ok, rtt_ms, msg = tcp_ping_once(ip, port, max(timeout_s, 1.5))
                if ok:
                    self._sse_send({"type": "line", "text": f"[대상 TCP 사전 확인] {ep_label} 열림 (RTT {rtt_ms:.2f}ms)", "cls": "c-ok"})
                else:
                    self._sse_send({"type": "line", "text": f"[대상 TCP 사전 확인] {ep_label} {msg}", "cls": "c-warn"})

                try:
                    for ttl in range(1, max_hops + 1):
                        hip, hop_rtt, reached = try_raw_tcp_tracert_hop(ip, port, ttl, timeout_s)
                        if hip:
                            name = f" ({reverse_dns(hip)})" if do_rdns and reverse_dns(hip) else ""
                            rtt_str = f"{hop_rtt:.2f}ms" if hop_rtt is not None else "-"
                            self._sse_send({"type": "line", "text": f"  {ttl:2d}  {rtt_str:>9s}  {hip}{name}", "cls": "c-ok" if reached else "c-info"})
                            if reached:
                                self._sse_send({"type": "line", "text": f"[완료] 목적지 도달 ({ttl}홉)", "cls": "c-ok"})
                                break
                        else:
                            self._sse_send({"type": "line", "text": f"  {ttl:2d}        *     요청 시간 초과", "cls": "c-warn"})
                    raw_done = True
                except (PermissionError, OSError):
                    raw_done = False

            if not raw_done:
                if mode == "tcp":
                    self._sse_send({"type": "line", "text": "\n[하이브리드 모드] OS tracert 경로 탐색 + 대상 TCP 포트 검증으로 진행합니다.", "cls": "c-info"})
                if IS_WINDOWS:
                    cmd = ["tracert", "-6" if is_v6 else "-4", "-d", "-h", str(max_hops), "-w", str(timeout_ms), ip]
                elif IS_MAC:
                    cmd = (["traceroute6"] if is_v6 else ["traceroute"]) + ["-n", "-m", str(max_hops), "-w", str(max(1, timeout_ms // 1000)), ip]
                else:
                    cmd = ["traceroute", "-6" if is_v6 else "-4", "-n", "-m", str(max_hops), "-w", str(max(1, timeout_ms // 1000)), ip]
                creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if IS_WINDOWS else 0
                try:
                    proc = subprocess.Popen(
                        cmd,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.STDOUT,
                        text=True,
                        encoding="cp949" if IS_WINDOWS else "utf-8",
                        errors="replace",
                        creationflags=creation_flags,
                    )
                    assert proc.stdout is not None
                    for line in proc.stdout:
                        parsed = parse_windows_tracert_line(line)
                        if parsed:
                            if parsed["timeout"]:
                                self._sse_send({"type": "line", "text": f"  {parsed['hop']:2d}        *     요청 시간 초과", "cls": "c-warn"})
                            else:
                                hip = parsed["ip"]
                                rtts = " / ".join(f"{r}ms" for r in parsed["rtts"]) if parsed["rtts"] else "-"
                                rdn = f" ({reverse_dns(hip)})" if do_rdns and reverse_dns(hip) else ""
                                self._sse_send({"type": "line", "text": f"  {parsed['hop']:2d}  {rtts:>20s}  {hip}{rdn}", "cls": "c-ok" if hip == ip else "c-info"})
                        elif line.strip():
                            self._sse_send({"type": "line", "text": f"  {line.strip()}", "cls": "c-info"})
                    proc.wait(timeout=2)
                except FileNotFoundError:
                    self._sse_send({"type": "line", "text": "[오류] 시스템 tracert/traceroute 명령을 찾을 수 없습니다.", "cls": "c-err"})

                if mode == "tcp":
                    ok2, rtt2, msg2 = tcp_ping_once(ip, port, max(timeout_s, 1.5))
                    if ok2:
                        self._sse_send({"type": "line", "text": f"[최종 TCP 포트 확인] {ep_label} 연결 성공 ({rtt2:.2f}ms)", "cls": "c-ok"})
                    else:
                        self._sse_send({"type": "line", "text": f"[최종 TCP 포트 확인] {ep_label} {msg2}", "cls": "c-warn"})

            self._sse_send({"type": "line", "text": f"=== {mode_label} 종료 ({ep_label}) ===\n", "cls": "c-info"})
            self._sse_send({"type": "done"})
        except (BrokenPipeError, ConnectionResetError, OSError):
            if proc and proc.poll() is None:
                proc.terminate()


    def _handle_portscan_stream(self, qs: Dict[str, List[str]]) -> None:
        host_spec = (qs.get("host") or [""])[0].strip()
        port_spec = (qs.get("ports") or [""])[0].strip()
        mode = (qs.get("mode") or ["tcp"])[0].strip().lower()
        if mode not in ("tcp", "icmp"):
            mode = "tcp"
        try:
            timeout = max(0.1, min(5.0, float((qs.get("timeout") or ["0.6"])[0])))
            workers = max(1, min(100, int((qs.get("workers") or ["40"])[0])))
            open_only = (qs.get("open_only") or ["1"])[0] == "1"
        except ValueError:
            self._send_json({"error": "파라미터 오류"}, status=400)
            return

        targets, terr = parse_ip_targets(host_spec, max_hosts=256)
        self._sse_headers()
        try:
            if terr:
                self._sse_send({"type": "line", "text": f"[오류] {terr}", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            if mode == "icmp":
                total = len(targets)
                self._sse_send({"type": "line", "text": f"=== ICMP IP 생존 스캔 시작: {total}개 대상 (타임아웃 {timeout:.1f}s, 스레드 {workers}) ===", "cls": "c-info"})
                self._sse_send({"type": "stats", "done": 0, "total": total, "open": 0, "state": "스캔 중"})
                done_cnt, alive_cnt = 0, 0
                with ThreadPoolExecutor(max_workers=min(workers, total)) as pool:
                    futures = {pool.submit(icmp_ping_once, ip, timeout): ip for ip in targets}
                    for fut in as_completed(futures):
                        ip = futures[fut]
                        ok, rtt_ms, ttl, msg = fut.result()
                        done_cnt += 1
                        if ok:
                            alive_cnt += 1
                            self._sse_send({
                                "type": "open_port",
                                "ip": ip,
                                "port": 0,
                                "service": "ICMP",
                                "detail": f"TTL={ttl}" if ttl is not None else "",
                                "rtt_ms": f"{rtt_ms:.2f}",
                            })
                        elif not open_only:
                            self._sse_send({"type": "line", "text": f"[DOWN] {ip} - {msg}", "cls": "c-warn"})
                        if done_cnt == total or done_cnt % 5 == 0 or ok:
                            self._sse_send({"type": "stats", "done": done_cnt, "total": total, "open": alive_cnt, "state": "스캔 중"})
                self._sse_send({"type": "stats", "done": total, "total": total, "open": alive_cnt, "state": "완료"})
                self._sse_send({"type": "line", "text": f"=== IP 생존 스캔 완료: 총 {total}개 중 응답 {alive_cnt}개 ===\n", "cls": "c-info"})
                self._sse_send({"type": "done"})
                return

            ports, perr = parse_port_spec(port_spec)
            if perr:
                self._sse_send({"type": "line", "text": f"[오류] {perr}", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            resolved_targets: List[str] = []
            for t in targets:
                ip, err = resolve_hostname(t)
                if ip:
                    resolved_targets.append(ip)
                elif not open_only:
                    self._sse_send({"type": "line", "text": f"[DNS 실패] {t}: {err}", "cls": "c-err"})
            if not resolved_targets:
                self._sse_send({"type": "line", "text": "[오류] 유효한 대상 IP가 없습니다.", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            tasks = [(ip, pv) for ip in resolved_targets for pv in ports]
            if len(tasks) > 2048:
                self._sse_send({"type": "line", "text": f"[오류] 총 스캔 조합(IP × 포트 = {len(tasks)})이 최대치 2,048개를 초과했습니다.", "cls": "c-err"})
                self._sse_send({"type": "done"})
                return

            total = len(tasks)
            self._sse_send({"type": "line", "text": f"=== TCP IP/포트 스캔 시작: {len(resolved_targets)}개 IP × {len(ports)}개 포트 = {total}건 ===", "cls": "c-info"})
            self._sse_send({"type": "stats", "done": 0, "total": total, "open": 0, "state": "스캔 중"})

            done_cnt, open_cnt = 0, 0
            with ThreadPoolExecutor(max_workers=min(workers, total)) as pool:
                futures = {pool.submit(tcp_ping_once, ip, pv, timeout): (ip, pv) for ip, pv in tasks}
                for fut in as_completed(futures):
                    ip, pv = futures[fut]
                    ok, rtt_ms, msg = fut.result()
                    done_cnt += 1
                    if ok:
                        open_cnt += 1
                        self._sse_send({
                            "type": "open_port",
                            "ip": ip,
                            "port": pv,
                            "endpoint": format_endpoint(ip, pv),
                            "service": guess_service(pv),
                            "rtt_ms": f"{rtt_ms:.2f}",
                        })
                    elif not open_only:
                        self._sse_send({"type": "line", "text": f"[CLOSED] {format_endpoint(ip, pv)} ({guess_service(pv)}) - {msg}", "cls": "c-warn"})
                    if done_cnt == total or done_cnt % 10 == 0 or ok:
                        self._sse_send({"type": "stats", "done": done_cnt, "total": total, "open": open_cnt, "state": "스캔 중"})

            self._sse_send({"type": "stats", "done": total, "total": total, "open": open_cnt, "state": "완료"})
            self._sse_send({"type": "line", "text": f"=== 스캔 완료: 총 {total}건 중 열린 포트 {open_cnt}개 ===\n", "cls": "c-info"})
            self._sse_send({"type": "done"})
        except (BrokenPipeError, ConnectionResetError, OSError):
            pass


def main() -> None:
    server = ThreadingHTTPServer((HOST_BIND, PORT_BIND), NetTelnetHandler)
    url = f"http://{HOST_BIND}:{PORT_BIND}"
    print("=" * 64)
    print(f"  NetTelnet Web Manager v2 ({platform.system()}) 실행 중: {url}")
    print(f"  데이터 저장 파일: {STORE.path}")
    print(f"  백업 폴더: {STORE.backup_dir}")
    print(f"  시리얼(pyserial): {'사용 가능' if HAS_PYSERIAL else '미설치 (pip install pyserial)'}")
    print("  종료하려면 Ctrl+C 를 누르세요.")
    print("=" * 64)
    if not os.environ.get("NETTELNET_NO_BROWSER"):
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n서버를 종료합니다.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()