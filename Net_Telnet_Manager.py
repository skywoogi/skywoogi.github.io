#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
NetTelnet Manager - Windows 11 호환 네트워크 Telnet & 진단 통합 클라이언트

주요 기능:
  1. 순수 Python 소켓 기반 Telnet 클라이언트 (Python 3.13+ 호환, telnetlib 미사용)
     - IAC 옵션 협상 처리 (SGA, ECHO, TTYPE, NAWS)
     - 멀티 탭 동시 접속, UTF-8 / CP949(EUC-KR) 인코딩 선택
     - ANSI 색상/제어 코드 기본 렌더링, 명령어 히스토리(↑/↓), 세션 로그 저장
  2. 직관적인 지역별 IP 리스트 관리
     - 지역(Region) → 장비(Host) 트리 구조 관리 (추가/수정/삭제/즐겨찾기)
     - 실시간 검색/필터 및 우클릭 컨텍스트 메뉴
     - JSON 자동 저장 및 Windows Excel 호환 CSV(UTF-8-SIG) 가져오기/내보내기
  3. 로컬 네트워크 진단 도구
     - TCP Ping (핸드셰이크 RTT 측정, 최소/평균/최대/손실률, 실시간 로그)
     - TCP Tracert (관리자 권한 시 Raw ICMP + TTL TCP 탐색, 일반 권한 시
       Windows tracert 경로 탐색 + 대상 TCP 포트 RTT 검증 하이브리드 모드)

실행 방법:
  python net_telnet_manager.py
  (외부 패키지 설치 불필요, Python 3.10 이상 표준 라이브러리만 사용)
"""

from __future__ import annotations

import csv
import ctypes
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
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


# ---------------------------------------------------------------------------
# Windows 11 High-DPI 설정
# ---------------------------------------------------------------------------
def enable_windows_dpi_awareness() -> None:
    if platform.system() == "Windows":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


# ---------------------------------------------------------------------------
# 경로 및 데이터 모델
# ---------------------------------------------------------------------------
APP_TITLE = "NetTelnet Manager — Windows 11"
DEFAULT_REGION = "기본 지역"
IS_WINDOWS = platform.system() == "Windows"


def get_data_dir() -> Path:
    base = Path(__file__).resolve().parent
    test_file = base / ".write_test_tmp"
    try:
        test_file.write_text("ok", encoding="utf-8")
        test_file.unlink(missing_ok=True)
        return base
    except OSError:
        fallback = Path(os.environ.get("APPDATA", Path.home())) / "NetTelnetManager"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


DATA_DIR = get_data_dir()
HOSTS_FILE = DATA_DIR / "net_telnet_hosts.json"
LOG_DIR = DATA_DIR / "logs"


@dataclass
class HostEntry:
    id: str
    region: str
    name: str
    host: str
    port: int = 23
    encoding: str = "utf-8"
    line_ending: str = "CRLF"
    tags: str = ""
    memo: str = ""
    favorite: bool = False
    last_connected: str = ""

    def to_dict(self) -> Dict:
        return asdict(self)

    @staticmethod
    def from_dict(data: Dict) -> "HostEntry":
        return HostEntry(
            id=str(data.get("id") or f"h_{int(time.time() * 1000)}"),
            region=str(data.get("region") or DEFAULT_REGION).strip() or DEFAULT_REGION,
            name=str(data.get("name") or data.get("host") or "이름 없음").strip(),
            host=str(data.get("host") or "").strip(),
            port=int(data.get("port") or 23),
            encoding=str(data.get("encoding") or "utf-8"),
            line_ending=str(data.get("line_ending") or "CRLF"),
            tags=str(data.get("tags") or ""),
            memo=str(data.get("memo") or ""),
            favorite=bool(data.get("favorite", False)),
            last_connected=str(data.get("last_connected") or ""),
        )


def default_sample_hosts() -> List[HostEntry]:
    # RFC 5737 문서용 테스트 IP 예시
    return [
        HostEntry(
            id="sample_1",
            region="수도권 / 서울 본사",
            name="[예시] 코어 스위치-01",
            host="192.0.2.10",
            port=23,
            encoding="utf-8",
            line_ending="CRLF",
            tags="Core,L3",
            memo="샘플 데이터입니다. 우클릭 또는 편집 버튼으로 실제 장비 IP를 입력하세요.",
            favorite=True,
        ),
        HostEntry(
            id="sample_2",
            region="수도권 / 남양주 지사",
            name="[예시] 액세스 스위치-01",
            host="198.51.100.20",
            port=23,
            encoding="cp949",
            line_ending="CRLF",
            tags="Access,L2",
            memo="국산/레거시 장비 CP949(EUC-KR) 인코딩 예시입니다.",
        ),
        HostEntry(
            id="sample_3",
            region="영남권 / 부산 센터",
            name="[예시] 방화벽 관리콘솔",
            host="203.0.113.30",
            port=23,
            encoding="utf-8",
            line_ending="CRLF",
            tags="FW,보안",
            memo="로컬 테스트용으로 127.0.0.1 등을 추가해 TCP Ping을 확인할 수 있습니다.",
        ),
    ]


class HostStore:
    def __init__(self, path: Path = HOSTS_FILE):
        self.path = path
        self.hosts: List[HostEntry] = []
        self.load()

    def load(self) -> None:
        if not self.path.exists():
            self.hosts = default_sample_hosts()
            self.save()
            return
        try:
            raw = json.loads(self.path.read_text(encoding="utf-8"))
            if isinstance(raw, list):
                self.hosts = [HostEntry.from_dict(item) for item in raw if isinstance(item, dict)]
            else:
                self.hosts = default_sample_hosts()
        except Exception:
            self.hosts = default_sample_hosts()

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        payload = [h.to_dict() for h in self.hosts]
        self.path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    def add_or_update(self, entry: HostEntry) -> None:
        for i, existing in enumerate(self.hosts):
            if existing.id == entry.id:
                self.hosts[i] = entry
                self.save()
                return
        self.hosts.append(entry)
        self.save()

    def delete(self, host_id: str) -> None:
        self.hosts = [h for h in self.hosts if h.id != host_id]
        self.save()

    def regions(self) -> List[str]:
        return sorted({h.region for h in self.hosts if h.region})

    def export_csv(self, filepath: str) -> int:
        fields = ["region", "name", "host", "port", "encoding", "line_ending", "tags", "memo", "favorite"]
        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=fields)
            writer.writeheader()
            for h in self.hosts:
                row = h.to_dict()
                writer.writerow({k: row.get(k, "") for k in fields})
        return len(self.hosts)

    def import_csv(self, filepath: str) -> int:
        added = 0
        with open(filepath, "r", newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for idx, row in enumerate(reader):
                host_val = str(row.get("host") or "").strip()
                if not host_val:
                    continue
                port_raw = str(row.get("port") or "23").strip()
                try:
                    port_val = int(port_raw)
                except ValueError:
                    port_val = 23
                fav_raw = str(row.get("favorite") or "").strip().lower()
                entry = HostEntry(
                    id=f"csv_{int(time.time() * 1000)}_{idx}",
                    region=str(row.get("region") or DEFAULT_REGION).strip() or DEFAULT_REGION,
                    name=str(row.get("name") or host_val).strip(),
                    host=host_val,
                    port=max(1, min(65535, port_val)),
                    encoding=str(row.get("encoding") or "utf-8").strip().lower(),
                    line_ending=str(row.get("line_ending") or "CRLF").strip().upper(),
                    tags=str(row.get("tags") or "").strip(),
                    memo=str(row.get("memo") or "").strip(),
                    favorite=fav_raw in ("1", "true", "yes", "y", "예"),
                )
                self.hosts.append(entry)
                added += 1
        if added:
            self.save()
        return added


# ---------------------------------------------------------------------------
# 순수 Python Telnet 프로토콜 파서 (IAC 협상)
# ---------------------------------------------------------------------------
IAC = 255
DONT = 254
DO = 253
WONT = 252
WILL = 251
SB = 250
SE = 240

OPT_ECHO = 1
OPT_SGA = 3
OPT_TTYPE = 24
OPT_NAWS = 31


def process_telnet_bytes(
    data: bytes,
    send_raw: Callable[[bytes], None],
    term_type: bytes = b"VT100",
    cols: int = 120,
    rows: int = 36,
) -> bytes:
    """수신 바이트에서 Telnet IAC 명령을 처리하고 출력 가능한 페이로드만 반환."""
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

        if cmd == IAC:  # 이스케이프된 0xFF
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
                    naws = struct.pack("!HH", cols, rows)
                    send_raw(bytes([IAC, SB, OPT_NAWS]) + naws + bytes([IAC, SE]))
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


# ANSI 제어 코드 제거/파싱 정규식
ANSI_CSI_RE = re.compile(r"\x1b\[([0-9;]*)([A-Za-z])")
ANSI_OSC_RE = re.compile(r"\x1b\][^\x07]*\x07")


def strip_non_sgr_ansi(text: str) -> str:
    text = ANSI_OSC_RE.sub("", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return ANSI_CSI_RE.sub(lambda m: m.group(0) if m.group(2) == "m" else "", text)


# ---------------------------------------------------------------------------
# 네트워크 진단 엔진 (TCP Ping / TCP Tracert)
# ---------------------------------------------------------------------------
def tcp_ping_once(host: str, port: int, timeout: float = 2.0) -> Tuple[bool, float, str]:
    """단일 TCP 3-way handshake RTT 측정."""
    start = time.perf_counter()
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.settimeout(timeout)
    try:
        sock.connect((host, port))
        elapsed_ms = (time.perf_counter() - start) * 1000.0
        peer_ip = sock.getpeername()[0]
        return True, elapsed_ms, f"{peer_ip}:{port} 연결 성공"
    except socket.timeout:
        return False, timeout * 1000.0, "시간 초과 (Timeout)"
    except ConnectionRefusedError:
        elapsed_ms = (time.perf_counter() - start) * 1000.0
        return False, elapsed_ms, "포트 닫힘 (Connection Refused)"
    except OSError as exc:
        elapsed_ms = (time.perf_counter() - start) * 1000.0
        return False, elapsed_ms, f"오류: {exc}"
    finally:
        sock.close()


def resolve_hostname(host: str) -> Tuple[Optional[str], Optional[str]]:
    try:
        ip = socket.gethostbyname(host)
        return ip, None
    except socket.gaierror as exc:
        return None, f"DNS 해석 실패: {exc}"


def reverse_dns(ip: str) -> str:
    try:
        name, _, _ = socket.gethostbyaddr(ip)
        return name
    except Exception:
        return ""


def parse_windows_tracert_line(line: str) -> Optional[Dict]:
    """Windows `tracert -d` 출력 줄 파싱."""
    stripped = line.strip()
    m = re.match(r"^(\d+)\s+(.*)$", stripped)
    if not m:
        return None
    hop = int(m.group(1))
    rest = m.group(2)
    ip_match = re.search(r"(\d{1,3}(?:\.\d{1,3}){3})", rest)
    rtt_matches = re.findall(r"(<?\d+)\s*ms", rest)
    if ip_match:
        return {
            "hop": hop,
            "ip": ip_match.group(1),
            "rtts": rtt_matches,
            "timeout": False,
        }
    if "*" in rest:
        return {"hop": hop, "ip": "*", "rtts": [], "timeout": True}
    return None


def try_raw_tcp_traceroute_hop(dest_ip: str, port: int, ttl: int, timeout: float) -> Tuple[Optional[str], Optional[float], bool]:
    """
    관리자 권한 환경에서 Raw ICMP 소켓 + TTL 제한 TCP 시도로 홉을 탐색.
    PermissionError 발생 시 예외를 상위로 올려 하이브리드 모드로 전환.
    반환: (hop_ip, rtt_ms, reached_dest)
    """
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
        hop_ip = None
        try:
            err = tcp_sock.connect_ex((dest_ip, port))
            if err == 0:
                reached = True
                hop_ip = dest_ip
        except Exception:
            pass
        finally:
            tcp_sock.close()

        if reached:
            return hop_ip, (time.perf_counter() - start) * 1000.0, True

        try:
            _, addr = icmp_sock.recvfrom(1024)
            hop_ip = addr[0]
            rtt_ms = (time.perf_counter() - start) * 1000.0
            return hop_ip, rtt_ms, hop_ip == dest_ip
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
# UI 테마 상수
# ---------------------------------------------------------------------------
BG_MAIN = "#F1F5F9"
BG_CARD = "#FFFFFF"
BG_SIDEBAR = "#FFFFFF"
BG_TERM = "#0F172A"
FG_TERM = "#E2E8F0"
FG_TEXT = "#0F172A"
FG_MUTED = "#475569"
ACCENT = "#2563EB"
ACCENT_HOVER = "#1D4ED8"
BORDER = "#CBD5E1"
STATUS_OK = "#10B981"
STATUS_WARN = "#F59E0B"
STATUS_ERR = "#EF4444"

UI_FONT = ("Malgun Gothic", 9) if IS_WINDOWS else ("DejaVu Sans", 9)
UI_FONT_BOLD = ("Malgun Gothic", 9, "bold") if IS_WINDOWS else ("DejaVu Sans", 9, "bold")
TITLE_FONT = ("Malgun Gothic", 11, "bold") if IS_WINDOWS else ("DejaVu Sans", 11, "bold")
MONO_FONT = ("Consolas", 10) if IS_WINDOWS else ("DejaVu Sans Mono", 10)

ANSI_COLORS = {
    "30": "#475569",
    "31": "#F87171",
    "32": "#4ADE80",
    "33": "#FACC15",
    "34": "#60A5FA",
    "35": "#C084FC",
    "36": "#22D3EE",
    "37": "#F8FAFC",
    "90": "#64748B",
    "91": "#FCA5A5",
    "92": "#86EFAC",
    "93": "#FDE047",
    "94": "#93C5FD",
    "95": "#D8B4FE",
    "96": "#67E8F9",
    "97": "#FFFFFF",
}


# ---------------------------------------------------------------------------
# 호스트 추가/편집 대화상자
# ---------------------------------------------------------------------------
class HostDialog(tk.Toplevel):
    def __init__(self, parent: tk.Widget, regions: List[str], entry: Optional[HostEntry] = None):
        super().__init__(parent)
        self.title("장비 편집" if entry else "새 장비 추가")
        self.resizable(False, False)
        self.configure(bg=BG_CARD)
        self.result: Optional[HostEntry] = None
        self.entry_id = entry.id if entry else f"h_{int(time.time() * 1000)}"
        self.last_connected = entry.last_connected if entry else ""

        self.transient(parent)
        self.grab_set()

        frame = tk.Frame(self, bg=BG_CARD, padx=18, pady=16)
        frame.pack(fill="both", expand=True)

        self.var_region = tk.StringVar(value=entry.region if entry else (regions[0] if regions else DEFAULT_REGION))
        self.var_name = tk.StringVar(value=entry.name if entry else "")
        self.var_host = tk.StringVar(value=entry.host if entry else "")
        self.var_port = tk.StringVar(value=str(entry.port if entry else 23))
        self.var_enc = tk.StringVar(value=entry.encoding if entry else "utf-8")
        self.var_eol = tk.StringVar(value=entry.line_ending if entry else "CRLF")
        self.var_tags = tk.StringVar(value=entry.tags if entry else "")
        self.var_fav = tk.BooleanVar(value=entry.favorite if entry else False)

        def add_row(r: int, label: str, widget: tk.Widget) -> None:
            tk.Label(frame, text=label, bg=BG_CARD, fg=FG_TEXT, font=UI_FONT_BOLD, anchor="w").grid(
                row=r, column=0, sticky="w", pady=5, padx=(0, 12)
            )
            widget.grid(row=r, column=1, sticky="ew", pady=5)

        region_cb = ttk.Combobox(frame, textvariable=self.var_region, values=regions, width=32)
        add_row(0, "지역 (그룹) *", region_cb)

        name_ent = ttk.Entry(frame, textvariable=self.var_name, width=34)
        add_row(1, "장비 이름 *", name_ent)

        host_ent = ttk.Entry(frame, textvariable=self.var_host, width=34)
        add_row(2, "IP / 호스트 *", host_ent)

        port_ent = ttk.Entry(frame, textvariable=self.var_port, width=34)
        add_row(3, "포트 (기본 23)", port_ent)

        enc_cb = ttk.Combobox(frame, textvariable=self.var_enc, values=["utf-8", "cp949", "euc-kr", "latin-1"], state="readonly", width=32)
        add_row(4, "문자 인코딩", enc_cb)

        eol_cb = ttk.Combobox(frame, textvariable=self.var_eol, values=["CRLF", "LF", "CR"], state="readonly", width=32)
        add_row(5, "줄바꿈 문자", eol_cb)

        tags_ent = ttk.Entry(frame, textvariable=self.var_tags, width=34)
        add_row(6, "태그 (쉼표 구분)", tags_ent)

        tk.Label(frame, text="메모", bg=BG_CARD, fg=FG_TEXT, font=UI_FONT_BOLD, anchor="nw").grid(
            row=7, column=0, sticky="nw", pady=5, padx=(0, 12)
        )
        self.txt_memo = tk.Text(frame, width=32, height=3, font=UI_FONT, relief="solid", bd=1)
        if entry and entry.memo:
            self.txt_memo.insert("1.0", entry.memo)
        self.txt_memo.grid(row=7, column=1, sticky="ew", pady=5)

        fav_chk = ttk.Checkbutton(frame, text="즐겨찾기 상단 표시", variable=self.var_fav)
        fav_chk.grid(row=8, column=1, sticky="w", pady=4)

        btn_bar = tk.Frame(frame, bg=BG_CARD)
        btn_bar.grid(row=9, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btn_bar, text="취소", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btn_bar, text="저장", command=self._on_save, style="Accent.TButton").pack(side="right")

        frame.columnconfigure(1, weight=1)
        host_ent.focus_set() if not entry else name_ent.focus_set()
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._on_save())
        self.wait_window(self)

    def _on_save(self) -> None:
        region = self.var_region.get().strip() or DEFAULT_REGION
        host = self.var_host.get().strip()
        name = self.var_name.get().strip() or host
        if not host:
            messagebox.showwarning("입력 확인", "IP 또는 호스트 주소를 입력하세요.", parent=self)
            return
        try:
            port = int(self.var_port.get().strip())
            if not (1 <= port <= 65535):
                raise ValueError
        except ValueError:
            messagebox.showwarning("입력 확인", "포트는 1 ~ 65535 사이의 숫자여야 합니다.", parent=self)
            return

        self.result = HostEntry(
            id=self.entry_id,
            region=region,
            name=name,
            host=host,
            port=port,
            encoding=self.var_enc.get().strip() or "utf-8",
            line_ending=self.var_eol.get().strip() or "CRLF",
            tags=self.var_tags.get().strip(),
            memo=self.txt_memo.get("1.0", "end").strip(),
            favorite=bool(self.var_fav.get()),
            last_connected=self.last_connected,
        )
        self.destroy()


# ---------------------------------------------------------------------------
# Telnet 세션 탭
# ---------------------------------------------------------------------------
class TelnetSessionTab(tk.Frame):
    def __init__(self, parent: ttk.Notebook, entry: HostEntry, on_close: Callable[["TelnetSessionTab"], None]):
        super().__init__(parent, bg=BG_MAIN)
        self.entry = entry
        self.on_close = on_close
        self.sock: Optional[socket.socket] = None
        self.connected = False
        self.stop_event = threading.Event()
        self.rx_queue: "queue.Queue[Tuple[str, str]]" = queue.Queue()
        self.history: List[str] = []
        self.hist_idx = -1
        self.log_file = None
        self.connected_at: Optional[float] = None

        self._build_ui()
        self.after(40, self._poll_queue)
        self.connect()

    def _build_ui(self) -> None:
        # 상단 툴바
        top = tk.Frame(self, bg=BG_CARD, padx=10, pady=7, highlightbackground=BORDER, highlightthickness=1)
        top.pack(fill="x", padx=6, pady=(6, 4))

        self.lbl_dot = tk.Label(top, text="●", fg=STATUS_WARN, bg=BG_CARD, font=("Malgun Gothic", 11) if IS_WINDOWS else ("DejaVu Sans", 11))
        self.lbl_dot.pack(side="left", padx=(0, 6))

        self.lbl_status = tk.Label(
            top,
            text=f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결 준비 중...",
            bg=BG_CARD,
            fg=FG_TEXT,
            font=UI_FONT_BOLD,
        )
        self.lbl_status.pack(side="left")

        ttk.Button(top, text="탭 닫기", command=self.close_tab).pack(side="right", padx=(4, 0))
        self.btn_log = ttk.Button(top, text="로그 저장 시작", command=self._toggle_logging)
        self.btn_log.pack(side="right", padx=4)
        ttk.Button(top, text="화면 지우기", command=self._clear_screen).pack(side="right", padx=4)
        self.btn_conn = ttk.Button(top, text="연결 해제", command=self._toggle_connection)
        self.btn_conn.pack(side="right", padx=4)

        # 터미널 출력 영역
        term_frame = tk.Frame(self, bg=BG_TERM)
        term_frame.pack(fill="both", expand=True, padx=6, pady=2)

        self.text = tk.Text(
            term_frame,
            bg=BG_TERM,
            fg=FG_TERM,
            insertbackground="#38BDF8",
            font=MONO_FONT,
            relief="flat",
            wrap="char",
            padx=10,
            pady=8,
            state="disabled",
        )
        vsb = ttk.Scrollbar(term_frame, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)

        for code, color in ANSI_COLORS.items():
            self.text.tag_configure(f"ansi_{code}", foreground=color)
        self.text.tag_configure("ansi_bold", font=(MONO_FONT[0], MONO_FONT[1], "bold"))
        self.text.tag_configure("sys_info", foreground="#38BDF8")
        self.text.tag_configure("sys_err", foreground="#F87171")

        # 하단 입력 바
        bottom = tk.Frame(self, bg=BG_CARD, padx=10, pady=8, highlightbackground=BORDER, highlightthickness=1)
        bottom.pack(fill="x", padx=6, pady=(4, 6))

        tk.Label(bottom, text="명령:", bg=BG_CARD, fg=FG_MUTED, font=UI_FONT_BOLD).pack(side="left", padx=(0, 6))
        self.var_cmd = tk.StringVar()
        self.ent_cmd = ttk.Entry(bottom, textvariable=self.var_cmd, font=MONO_FONT)
        self.ent_cmd.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.ent_cmd.bind("<Return>", lambda e: self._send_command())
        self.ent_cmd.bind("<Up>", self._hist_up)
        self.ent_cmd.bind("<Down>", self._hist_down)

        self.var_eol = tk.StringVar(value=self.entry.line_ending)
        ttk.Combobox(bottom, textvariable=self.var_eol, values=["CRLF", "LF", "CR"], width=5, state="readonly").pack(
            side="left", padx=(0, 4)
        )
        ttk.Button(bottom, text="전송", command=self._send_command, style="Accent.TButton").pack(side="left", padx=(0, 4))
        ttk.Button(bottom, text="Ctrl+C", width=6, command=lambda: self._send_ctrl(b"\x03")).pack(side="left", padx=2)
        ttk.Button(bottom, text="Enter", width=6, command=lambda: self._send_raw_eol()).pack(side="left", padx=2)

    def _eol_bytes(self) -> bytes:
        eol = self.var_eol.get().upper()
        if eol == "LF":
            return b"\n"
        if eol == "CR":
            return b"\r"
        return b"\r\n"

    def connect(self) -> None:
        if self.connected:
            return
        self.stop_event.clear()
        self.lbl_dot.configure(fg=STATUS_WARN)
        self.lbl_status.configure(
            text=f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결 시도 중..."
        )
        self.btn_conn.configure(text="연결 취소")
        t = threading.Thread(target=self._connect_worker, daemon=True)
        t.start()

    def _connect_worker(self) -> None:
        self.rx_queue.put(("sys_info", f"[{datetime.now():%H:%M:%S}] {self.entry.host}:{self.entry.port} 접속 시도 중...\n"))
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        sock.settimeout(8.0)
        try:
            sock.connect((self.entry.host, self.entry.port))
            sock.settimeout(0.5)
            self.sock = sock
            self.connected = True
            self.connected_at = time.time()
            self.rx_queue.put(("status_ok", f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결됨 ({self.entry.encoding.upper()})"))
            self.rx_queue.put(("sys_info", f"[{datetime.now():%H:%M:%S}] 연결되었습니다. 명령을 입력하세요.\n"))

            while not self.stop_event.is_set():
                try:
                    data = sock.recv(4096)
                    if not data:
                        self.rx_queue.put(("sys_info", f"\n[{datetime.now():%H:%M:%S}] 원격 호스트가 연결을 종료했습니다.\n"))
                        break
                    clean = process_telnet_bytes(data, self._send_raw_safe)
                    if clean:
                        text = clean.decode(self.entry.encoding, errors="replace")
                        self.rx_queue.put(("data", text))
                except socket.timeout:
                    continue
                except OSError as exc:
                    if not self.stop_event.is_set():
                        self.rx_queue.put(("sys_err", f"\n[수신 오류] {exc}\n"))
                    break
        except Exception as exc:
            self.rx_queue.put(("sys_err", f"[{datetime.now():%H:%M:%S}] 연결 실패: {exc}\n"))
            self.rx_queue.put(("status_err", f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결 실패"))
        finally:
            self._close_socket()
            if not self.stop_event.is_set():
                self.rx_queue.put(("status_off", f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결 종료됨"))

    def _send_raw_safe(self, data: bytes) -> None:
        if self.sock and self.connected:
            try:
                self.sock.sendall(data)
            except OSError:
                pass

    def _send_raw_eol(self) -> None:
        if not self.connected:
            return
        self._send_raw_safe(self._eol_bytes())
        self.ent_cmd.focus_set()

    def _send_ctrl(self, seq: bytes) -> None:
        if not self.connected:
            return
        self._send_raw_safe(seq)
        self.ent_cmd.focus_set()

    def _send_command(self) -> None:
        cmd = self.var_cmd.get()
        if not self.connected:
            messagebox.showinfo("알림", "현재 연결되어 있지 않습니다. 먼저 다시 연결하세요.", parent=self)
            return
        payload = cmd.encode(self.entry.encoding, errors="replace") + self._eol_bytes()
        try:
            assert self.sock is not None
            self.sock.sendall(payload)
            if cmd and (not self.history or self.history[-1] != cmd):
                self.history.append(cmd)
            self.hist_idx = len(self.history)
            self.var_cmd.set("")
        except OSError as exc:
            self._append_text(f"\n[전송 오류] {exc}\n", "sys_err")

    def _hist_up(self, _event) -> str:
        if self.history and self.hist_idx > 0:
            self.hist_idx -= 1
            self.var_cmd.set(self.history[self.hist_idx])
            self.ent_cmd.icursor("end")
        return "break"

    def _hist_down(self, _event) -> str:
        if self.history:
            if self.hist_idx < len(self.history) - 1:
                self.hist_idx += 1
                self.var_cmd.set(self.history[self.hist_idx])
            else:
                self.hist_idx = len(self.history)
                self.var_cmd.set("")
            self.ent_cmd.icursor("end")
        return "break"

    def _toggle_connection(self) -> None:
        if self.connected:
            self.disconnect()
        else:
            self.connect()

    def disconnect(self) -> None:
        self.stop_event.set()
        self._close_socket()
        self.lbl_dot.configure(fg=STATUS_ERR)
        self.lbl_status.configure(text=f"{self.entry.name} ({self.entry.host}:{self.entry.port})  |  연결 해제됨")
        self.btn_conn.configure(text="다시 연결")

    def _close_socket(self) -> None:
        self.connected = False
        if self.sock:
            try:
                self.sock.close()
            except OSError:
                pass
            self.sock = None

    def _toggle_logging(self) -> None:
        if self.log_file:
            try:
                self.log_file.close()
            except Exception:
                pass
            self.log_file = None
            self.btn_log.configure(text="로그 저장 시작")
            self._append_text("[로그 저장 중지]\n", "sys_info")
            return
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        safe_name = re.sub(r"[^0-9A-Za-z가-힣_-]+", "_", self.entry.name)
        default_name = f"{safe_name}_{datetime.now():%Y%m%d_%H%M%S}.log"
        path = filedialog.asksaveasfilename(
            parent=self,
            title="세션 로그 저장 경로",
            initialdir=str(LOG_DIR),
            initialfile=default_name,
            defaultextension=".log",
            filetypes=[("로그 파일", "*.log"), ("텍스트 파일", "*.txt")],
        )
        if not path:
            return
        try:
            self.log_file = open(path, "a", encoding="utf-8")
            self.btn_log.configure(text="로그 저장 중지")
            self._append_text(f"[로그 저장 시작] {path}\n", "sys_info")
        except OSError as exc:
            messagebox.showerror("오류", f"로그 파일을 열 수 없습니다:\n{exc}", parent=self)

    def _clear_screen(self) -> None:
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")

    def _append_ansi_text(self, raw_text: str) -> None:
        cleaned = strip_non_sgr_ansi(raw_text)
        if self.log_file:
            try:
                self.log_file.write(ANSI_CSI_RE.sub("", cleaned))
                self.log_file.flush()
            except Exception:
                pass

        self.text.configure(state="normal")
        pos = 0
        active_tags: List[str] = []
        for match in ANSI_CSI_RE.finditer(cleaned):
            chunk = cleaned[pos : match.start()]
            if chunk:
                self.text.insert("end", chunk, tuple(active_tags))
            codes = match.group(1).split(";") if match.group(1) else ["0"]
            for c in codes:
                if c in ("0", ""):
                    active_tags.clear()
                elif c == "1":
                    if "ansi_bold" not in active_tags:
                        active_tags.append("ansi_bold")
                elif c in ANSI_COLORS:
                    active_tags = [t for t in active_tags if not t.startswith("ansi_3") and not t.startswith("ansi_9")]
                    active_tags.append(f"ansi_{c}")
            pos = match.end()
        tail = cleaned[pos:]
        if tail:
            self.text.insert("end", tail, tuple(active_tags))
        self.text.see("end")
        self.text.configure(state="disabled")

    def _append_text(self, text: str, tag: str) -> None:
        self.text.configure(state="normal")
        self.text.insert("end", text, (tag,))
        self.text.see("end")
        self.text.configure(state="disabled")

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.rx_queue.get_nowait()
                if kind == "data":
                    self._append_ansi_text(payload)
                elif kind in ("sys_info", "sys_err"):
                    self._append_text(payload, kind)
                elif kind == "status_ok":
                    self.lbl_dot.configure(fg=STATUS_OK)
                    self.lbl_status.configure(text=payload)
                    self.btn_conn.configure(text="연결 해제")
                    self.ent_cmd.focus_set()
                elif kind in ("status_err", "status_off"):
                    self.lbl_dot.configure(fg=STATUS_ERR)
                    self.lbl_status.configure(text=payload)
                    self.btn_conn.configure(text="다시 연결")
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(40, self._poll_queue)

    def close_tab(self) -> None:
        self.disconnect()
        if self.log_file:
            try:
                self.log_file.close()
            except Exception:
                pass
            self.log_file = None
        self.on_close(self)


# ---------------------------------------------------------------------------
# TCP Ping 탭
# ---------------------------------------------------------------------------
class TcpPingTab(tk.Frame):
    def __init__(self, parent: ttk.Notebook):
        super().__init__(parent, bg=BG_MAIN)
        self.stop_event = threading.Event()
        self.running = False
        self.out_q: "queue.Queue[Tuple[str, str]]" = queue.Queue()
        self._build_ui()
        self.after(50, self._poll)

    def _build_ui(self) -> None:
        card = tk.Frame(self, bg=BG_CARD, padx=14, pady=12, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", padx=8, pady=(8, 6))

        tk.Label(card, text="TCP Ping — 대상 포트 핸드셰이크 RTT 측정", bg=BG_CARD, fg=FG_TEXT, font=TITLE_FONT).grid(
            row=0, column=0, columnspan=8, sticky="w", pady=(0, 8)
        )

        self.var_host = tk.StringVar(value="127.0.0.1")
        self.var_port = tk.StringVar(value="23")
        self.var_count = tk.StringVar(value="5")
        self.var_timeout = tk.StringVar(value="2.0")
        self.var_continuous = tk.BooleanVar(value=False)

        tk.Label(card, text="IP/호스트", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=0, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_host, width=22).grid(row=1, column=1, padx=(0, 10))

        tk.Label(card, text="포트", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=2, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_port, width=7).grid(row=1, column=3, padx=(0, 10))

        tk.Label(card, text="횟수", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=4, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_count, width=6).grid(row=1, column=5, padx=(0, 10))

        tk.Label(card, text="타임아웃(초)", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=6, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_timeout, width=6).grid(row=1, column=7, padx=(0, 10))

        ttk.Checkbutton(card, text="무한 반복(-t)", variable=self.var_continuous).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

        btn_box = tk.Frame(card, bg=BG_CARD)
        btn_box.grid(row=2, column=5, columnspan=3, sticky="e", pady=(8, 0))
        self.btn_run = ttk.Button(btn_box, text="TCP Ping 시작", command=self.start, style="Accent.TButton")
        self.btn_run.pack(side="left", padx=(0, 6))
        self.btn_stop = ttk.Button(btn_box, text="중지", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=(0, 6))
        ttk.Button(btn_box, text="지우기", command=self._clear).pack(side="left")

        # 요약 통계
        stats = tk.Frame(self, bg=BG_CARD, padx=14, pady=8, highlightbackground=BORDER, highlightthickness=1)
        stats.pack(fill="x", padx=8, pady=(0, 6))
        self.lbl_summary = tk.Label(
            stats, text="전송: 0  |  성공: 0  |  손실: 0 (0.0%)  |  최소: -  |  평균: -  |  최대: -", bg=BG_CARD, fg=FG_MUTED, font=UI_FONT_BOLD
        )
        self.lbl_summary.pack(anchor="w")

        # 로그 출력
        out_frame = tk.Frame(self, bg=BG_TERM)
        out_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.text = tk.Text(out_frame, bg=BG_TERM, fg=FG_TERM, font=MONO_FONT, relief="flat", padx=10, pady=8, state="disabled")
        vsb = ttk.Scrollbar(out_frame, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)
        self.text.tag_configure("ok", foreground="#4ADE80")
        self.text.tag_configure("fail", foreground="#F87171")
        self.text.tag_configure("info", foreground="#38BDF8")

    def run_for_host(self, host: str, port: int = 23) -> None:
        self.var_host.set(host)
        self.var_port.set(str(port))
        if self.running:
            self.stop()
            self.after(200, self.start)
        else:
            self.start()

    def _clear(self) -> None:
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")
        self.lbl_summary.configure(text="전송: 0  |  성공: 0  |  손실: 0 (0.0%)  |  최소: -  |  평균: -  |  최대: -")

    def start(self) -> None:
        host = self.var_host.get().strip()
        if not host:
            messagebox.showwarning("입력 확인", "IP 또는 호스트를 입력하세요.", parent=self)
            return
        try:
            port = int(self.var_port.get().strip())
            count = int(self.var_count.get().strip())
            timeout = float(self.var_timeout.get().strip())
            if not (1 <= port <= 65535) or count < 1 or timeout <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("입력 확인", "포트(1~65535), 횟수(>=1), 타임아웃(>0) 값을 확인하세요.", parent=self)
            return

        self.stop_event.clear()
        self.running = True
        self.btn_run.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        threading.Thread(
            target=self._worker,
            args=(host, port, count, timeout, self.var_continuous.get()),
            daemon=True,
        ).start()

    def stop(self) -> None:
        self.stop_event.set()

    def _worker(self, host: str, port: int, count: int, timeout: float, continuous: bool) -> None:
        ip, err = resolve_hostname(host)
        if err or not ip:
            self.out_q.put(("fail", f"[오류] {err}\n"))
            self.out_q.put(("done", ""))
            return

        header = f"TCP Ping 시작: {host} [{ip}]:{port} (타임아웃 {timeout:.1f}s)\n"
        self.out_q.put(("info", header))

        sent = 0
        ok_rtts: List[float] = []
        seq = 0
        while not self.stop_event.is_set():
            if not continuous and seq >= count:
                break
            seq += 1
            sent += 1
            ok, rtt_ms, msg = tcp_ping_once(ip, port, timeout)
            ts = datetime.now().strftime("%H:%M:%S")
            if ok:
                ok_rtts.append(rtt_ms)
                self.out_q.put(("ok", f"[{ts}] seq={seq}  {ip}:{port}  연결 성공  time={rtt_ms:.2f}ms\n"))
            else:
                self.out_q.put(("fail", f"[{ts}] seq={seq}  {ip}:{port}  {msg}  time={rtt_ms:.2f}ms\n"))

            loss_cnt = sent - len(ok_rtts)
            loss_pct = (loss_cnt / sent) * 100.0 if sent else 0.0
            if ok_rtts:
                s_text = (
                    f"전송: {sent}  |  성공: {len(ok_rtts)}  |  손실: {loss_cnt} ({loss_pct:.1f}%)  |  "
                    f"최소: {min(ok_rtts):.2f}ms  |  평균: {sum(ok_rtts)/len(ok_rtts):.2f}ms  |  최대: {max(ok_rtts):.2f}ms"
                )
            else:
                s_text = f"전송: {sent}  |  성공: 0  |  손실: {loss_cnt} ({loss_pct:.1f}%)  |  최소: -  |  평균: -  |  최대: -"
            self.out_q.put(("summary", s_text))

            if (continuous or seq < count) and not self.stop_event.is_set():
                time.sleep(0.8)

        self.out_q.put(("info", f"--- TCP Ping 완료 ({host}:{port}) ---\n\n"))
        self.out_q.put(("done", ""))

    def _poll(self) -> None:
        try:
            while True:
                kind, msg = self.out_q.get_nowait()
                if kind == "summary":
                    self.lbl_summary.configure(text=msg)
                elif kind == "done":
                    self.running = False
                    self.btn_run.configure(state="normal")
                    self.btn_stop.configure(state="disabled")
                else:
                    self.text.configure(state="normal")
                    self.text.insert("end", msg, (kind,))
                    self.text.see("end")
                    self.text.configure(state="disabled")
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(50, self._poll)


# ---------------------------------------------------------------------------
# TCP Tracert 탭
# ---------------------------------------------------------------------------
class TcpTracertTab(tk.Frame):
    def __init__(self, parent: ttk.Notebook):
        super().__init__(parent, bg=BG_MAIN)
        self.stop_event = threading.Event()
        self.running = False
        self.proc: Optional[subprocess.Popen] = None
        self.out_q: "queue.Queue[Tuple[str, str]]" = queue.Queue()
        self._build_ui()
        self.after(60, self._poll)

    def _build_ui(self) -> None:
        card = tk.Frame(self, bg=BG_CARD, padx=14, pady=12, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", padx=8, pady=(8, 6))

        tk.Label(card, text="TCP Tracert — 경로 추적 및 대상 TCP 포트 도달성 검증", bg=BG_CARD, fg=FG_TEXT, font=TITLE_FONT).grid(
            row=0, column=0, columnspan=8, sticky="w", pady=(0, 8)
        )

        self.var_host = tk.StringVar(value="127.0.0.1")
        self.var_port = tk.StringVar(value="23")
        self.var_max_hops = tk.StringVar(value="20")
        self.var_timeout_ms = tk.StringVar(value="1000")
        self.var_rdns = tk.BooleanVar(value=True)

        tk.Label(card, text="IP/호스트", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=0, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_host, width=22).grid(row=1, column=1, padx=(0, 10))

        tk.Label(card, text="대상 포트", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=2, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_port, width=7).grid(row=1, column=3, padx=(0, 10))

        tk.Label(card, text="최대 홉", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=4, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_max_hops, width=6).grid(row=1, column=5, padx=(0, 10))

        tk.Label(card, text="타임아웃(ms)", bg=BG_CARD, font=UI_FONT_BOLD).grid(row=1, column=6, sticky="w", padx=(0, 4))
        ttk.Entry(card, textvariable=self.var_timeout_ms, width=7).grid(row=1, column=7, padx=(0, 10))

        ttk.Checkbutton(card, text="역방향 DNS(호스트명) 조회", variable=self.var_rdns).grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))

        btn_box = tk.Frame(card, bg=BG_CARD)
        btn_box.grid(row=2, column=5, columnspan=3, sticky="e", pady=(8, 0))
        self.btn_run = ttk.Button(btn_box, text="TCP Tracert 시작", command=self.start, style="Accent.TButton")
        self.btn_run.pack(side="left", padx=(0, 6))
        self.btn_stop = ttk.Button(btn_box, text="중지", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=(0, 6))
        ttk.Button(btn_box, text="지우기", command=self._clear).pack(side="left")

        info = tk.Label(
            card,
            text="※ 관리자 권한 실행 시 Raw ICMP + TTL TCP 탐색을 시도하며, 일반 권한에서는 경로(tracert) + 대상 TCP 포트 RTT 검증을 자동 수행합니다.",
            bg=BG_CARD,
            fg=FG_MUTED,
            font=UI_FONT,
        )
        info.grid(row=3, column=0, columnspan=8, sticky="w", pady=(6, 0))

        out_frame = tk.Frame(self, bg=BG_TERM)
        out_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.text = tk.Text(out_frame, bg=BG_TERM, fg=FG_TERM, font=MONO_FONT, relief="flat", padx=10, pady=8, state="disabled")
        vsb = ttk.Scrollbar(out_frame, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.text.pack(side="left", fill="both", expand=True)
        self.text.tag_configure("ok", foreground="#4ADE80")
        self.text.tag_configure("warn", foreground="#FACC15")
        self.text.tag_configure("fail", foreground="#F87171")
        self.text.tag_configure("info", foreground="#38BDF8")

    def run_for_host(self, host: str, port: int = 23) -> None:
        self.var_host.set(host)
        self.var_port.set(str(port))
        if self.running:
            self.stop()
            self.after(200, self.start)
        else:
            self.start()

    def _clear(self) -> None:
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")

    def start(self) -> None:
        host = self.var_host.get().strip()
        if not host:
            messagebox.showwarning("입력 확인", "IP 또는 호스트를 입력하세요.", parent=self)
            return
        try:
            port = int(self.var_port.get().strip())
            max_hops = int(self.var_max_hops.get().strip())
            timeout_ms = int(self.var_timeout_ms.get().strip())
            if not (1 <= port <= 65535) or not (1 <= max_hops <= 64) or timeout_ms < 100:
                raise ValueError
        except ValueError:
            messagebox.showwarning("입력 확인", "포트(1~65535), 최대 홉(1~64), 타임아웃(>=100ms) 값을 확인하세요.", parent=self)
            return

        self.stop_event.clear()
        self.running = True
        self.btn_run.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        threading.Thread(
            target=self._worker,
            args=(host, port, max_hops, timeout_ms, self.var_rdns.get()),
            daemon=True,
        ).start()

    def stop(self) -> None:
        self.stop_event.set()
        if self.proc and self.proc.poll() is None:
            try:
                self.proc.terminate()
            except Exception:
                pass

    def _worker(self, host: str, port: int, max_hops: int, timeout_ms: int, do_rdns: bool) -> None:
        ip, err = resolve_hostname(host)
        if err or not ip:
            self.out_q.put(("fail", f"[오류] {err}\n"))
            self.out_q.put(("done", ""))
            return

        timeout_s = timeout_ms / 1000.0
        self.out_q.put(("info", f"=== TCP Tracert 시작: {host} [{ip}]:{port} (최대 {max_hops}홉) ===\n"))

        # 1단계: 대상 TCP 포트 도달성 사전 측정
        ok, rtt_ms, msg = tcp_ping_once(ip, port, max(timeout_s, 1.5))
        if ok:
            self.out_q.put(("ok", f"[대상 TCP 사전 확인] {ip}:{port} 열림 (RTT {rtt_ms:.2f}ms)\n"))
        else:
            self.out_q.put(("warn", f"[대상 TCP 사전 확인] {ip}:{port} {msg} (경로 추적은 계속 진행)\n"))

        # 2단계: 관리자 권한 Raw TCP TTL 탐색 시도
        raw_supported = True
        try:
            for ttl in range(1, max_hops + 1):
                if self.stop_event.is_set():
                    break
                hop_ip, hop_rtt, reached = try_raw_tcp_traceroute_hop(ip, port, ttl, timeout_s)
                if hop_ip:
                    name_str = f" ({reverse_dns(hop_ip)})" if do_rdns else ""
                    rtt_str = f"{hop_rtt:.2f}ms" if hop_rtt is not None else "-"
                    tag = "ok" if reached else "info"
                    self.out_q.put((tag, f"  {ttl:2d}  {rtt_str:>9s}  {hop_ip}{name_str}\n"))
                    if reached:
                        self.out_q.put(("ok", f"[완료] 목적지 {ip}:{port} 도달 ({ttl}홉)\n"))
                        break
                else:
                    self.out_q.put(("warn", f"  {ttl:2d}        *     요청 시간 초과\n"))
        except (PermissionError, OSError):
            raw_supported = False

        if not raw_supported and not self.stop_event.is_set():
            self.out_q.put(("info", "\n[하이브리드 모드] 일반 사용자 권한 감지 → Windows tracert 경로 탐색으로 전환합니다.\n"))
            self._run_system_tracert_hybrid(ip, port, max_hops, timeout_ms, do_rdns)

        self.out_q.put(("info", f"=== TCP Tracert 종료 ({host}:{port}) ===\n\n"))
        self.out_q.put(("done", ""))

    def _run_system_tracert_hybrid(self, ip: str, port: int, max_hops: int, timeout_ms: int, do_rdns: bool) -> None:
        cmd = ["tracert", "-d", "-h", str(max_hops), "-w", str(timeout_ms), ip] if IS_WINDOWS else [
            "traceroute", "-n", "-m", str(max_hops), "-w", str(max(1, timeout_ms // 1000)), ip
        ]
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if IS_WINDOWS else 0
        try:
            self.proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="cp949" if IS_WINDOWS else "utf-8",
                errors="replace",
                creationflags=creation_flags,
            )
            assert self.proc.stdout is not None
            for line in self.proc.stdout:
                if self.stop_event.is_set():
                    break
                parsed = parse_windows_tracert_line(line)
                if parsed:
                    hop = parsed["hop"]
                    if parsed["timeout"]:
                        self.out_q.put(("warn", f"  {hop:2d}        *     요청 시간 초과\n"))
                    else:
                        hip = parsed["ip"]
                        rtts = " / ".join(f"{r}ms" for r in parsed["rtts"]) if parsed["rtts"] else "-"
                        host_label = ""
                        if do_rdns:
                            rd = reverse_dns(hip)
                            if rd:
                                host_label = f" ({rd})"
                        tag = "ok" if hip == ip else "info"
                        self.out_q.put((tag, f"  {hop:2d}  {rtts:>20s}  {hip}{host_label}\n"))
                elif line.strip():
                    self.out_q.put(("info", f"  {line.strip()}\n"))
            self.proc.wait(timeout=2)
        except FileNotFoundError:
            self.out_q.put(("fail", "[오류] 시스템 tracert/traceroute 명령을 찾을 수 없습니다.\n"))
        except Exception as exc:
            self.out_q.put(("fail", f"[오류] 경로 추적 실패: {exc}\n"))
        finally:
            self.proc = None

        if not self.stop_event.is_set():
            ok, rtt_ms, msg = tcp_ping_once(ip, port, max(timeout_ms / 1000.0, 1.5))
            if ok:
                self.out_q.put(("ok", f"[최종 TCP 포트 확인] {ip}:{port} 연결 성공 ({rtt_ms:.2f}ms)\n"))
            else:
                self.out_q.put(("warn", f"[최종 TCP 포트 확인] {ip}:{port} {msg}\n"))

    def _poll(self) -> None:
        try:
            while True:
                kind, msg = self.out_q.get_nowait()
                if kind == "done":
                    self.running = False
                    self.btn_run.configure(state="normal")
                    self.btn_stop.configure(state="disabled")
                else:
                    self.text.configure(state="normal")
                    self.text.insert("end", msg, (kind,))
                    self.text.see("end")
                    self.text.configure(state="disabled")
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(60, self._poll)


# ---------------------------------------------------------------------------
# 메인 애플리케이션
# ---------------------------------------------------------------------------
class NetTelnetApp(tk.Tk):
    def __init__(self):
        enable_windows_dpi_awareness()
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1220x740")
        self.minsize(960, 600)
        self.configure(bg=BG_MAIN)

        self.store = HostStore()
        self.host_map: Dict[str, HostEntry] = {}

        self._setup_styles()
        self._build_layout()
        self._refresh_tree()
        self._bind_shortcuts()

    def _setup_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(".", font=UI_FONT, background=BG_MAIN, foreground=FG_TEXT)
        style.configure("TFrame", background=BG_MAIN)
        style.configure("TLabel", background=BG_MAIN, foreground=FG_TEXT)
        style.configure("TButton", padding=(8, 4))
        style.configure("Accent.TButton", background=ACCENT, foreground="#FFFFFF", padding=(10, 4), font=UI_FONT_BOLD)
        style.map("Accent.TButton", background=[("active", ACCENT_HOVER), ("disabled", "#94A3B8")])
        style.configure("Treeview", rowheight=26, background=BG_CARD, fieldbackground=BG_CARD, foreground=FG_TEXT)
        style.configure("Treeview.Heading", font=UI_FONT_BOLD, background="#E2E8F0", foreground=FG_TEXT)
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", "#1E3A8A")])
        style.configure("TNotebook", background=BG_MAIN, tabmargins=[4, 4, 2, 0])
        style.configure("TNotebook.Tab", padding=(12, 6), font=UI_FONT_BOLD)

    def _build_layout(self) -> None:
        # 상단 헤더 바
        header = tk.Frame(self, bg="#0F172A", height=46, padx=14)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="NetTelnet Manager", bg="#0F172A", fg="#FFFFFF", font=TITLE_FONT).pack(side="left")
        tk.Label(
            header,
            text="  |  Windows 11 호환 · 지역별 IP 관리 · Telnet · TCP Ping · TCP Tracert",
            bg="#0F172A",
            fg="#94A3B8",
            font=UI_FONT,
        ).pack(side="left")

        tk.Label(header, text=f"저장 위치: {self.store.path.name}", bg="#0F172A", fg="#64748B", font=UI_FONT).pack(side="right")

        # 메인 분할 영역 (좌측: 지역별 IP 리스트 / 우측: 탭 워크스페이스)
        paned = ttk.PanedWindow(self, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=8, pady=8)

        # --- 좌측 사이드바 ---
        sidebar = tk.Frame(paned, bg=BG_SIDEBAR, highlightbackground=BORDER, highlightthickness=1, width=320)
        paned.add(sidebar, weight=1)

        s_top = tk.Frame(sidebar, bg=BG_SIDEBAR, padx=10, pady=8)
        s_top.pack(fill="x")

        tk.Label(s_top, text="지역별 접속 IP 목록", bg=BG_SIDEBAR, fg=FG_TEXT, font=TITLE_FONT).pack(anchor="w")

        search_row = tk.Frame(s_top, bg=BG_SIDEBAR)
        search_row.pack(fill="x", pady=(6, 0))
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *_: self._refresh_tree())
        self.ent_search = ttk.Entry(search_row, textvariable=self.var_search)
        self.ent_search.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.var_fav_only = tk.BooleanVar(value=False)
        ttk.Checkbutton(search_row, text="★만", variable=self.var_fav_only, command=self._refresh_tree).pack(side="right")

        btn_row = tk.Frame(s_top, bg=BG_SIDEBAR)
        btn_row.pack(fill="x", pady=(6, 0))
        ttk.Button(btn_row, text="+ 추가", command=self._add_host, style="Accent.TButton").pack(side="left", padx=(0, 3))
        ttk.Button(btn_row, text="편집", command=self._edit_selected).pack(side="left", padx=3)
        ttk.Button(btn_row, text="삭제", command=self._delete_selected).pack(side="left", padx=3)

        # 트리뷰
        tree_wrap = tk.Frame(sidebar, bg=BG_SIDEBAR)
        tree_wrap.pack(fill="both", expand=True, padx=6, pady=(2, 4))

        self.tree = ttk.Treeview(tree_wrap, columns=("endpoint",), show="tree headings", selectmode="browse")
        self.tree.heading("#0", text="지역 / 장비명", anchor="w")
        self.tree.heading("endpoint", text="IP:포트", anchor="w")
        self.tree.column("#0", width=185, minwidth=130)
        self.tree.column("endpoint", width=120, minwidth=95)

        t_vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=t_vsb.set)
        t_vsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)

        self.tree.bind("<Double-1>", lambda e: self._connect_selected())
        self.tree.bind("<Button-3>", self._show_context_menu)

        # 하단 액션 및 CSV 버튼
        s_bot = tk.Frame(sidebar, bg=BG_SIDEBAR, padx=8, pady=8)
        s_bot.pack(fill="x")

        quick = tk.Frame(s_bot, bg=BG_SIDEBAR)
        quick.pack(fill="x", pady=(0, 6))
        ttk.Button(quick, text="Telnet 접속", command=self._connect_selected, style="Accent.TButton").pack(side="left", fill="x", expand=True, padx=(0, 2))
        ttk.Button(quick, text="TCP Ping", command=self._ping_selected).pack(side="left", fill="x", expand=True, padx=2)
        ttk.Button(quick, text="TCP Tracert", command=self._tracert_selected).pack(side="left", fill="x", expand=True, padx=(2, 0))

        csv_row = tk.Frame(s_bot, bg=BG_SIDEBAR)
        csv_row.pack(fill="x")
        ttk.Button(csv_row, text="CSV 가져오기", command=self._import_csv).pack(side="left", fill="x", expand=True, padx=(0, 2))
        ttk.Button(csv_row, text="CSV 내보내기", command=self._export_csv).pack(side="left", fill="x", expand=True, padx=(2, 0))

        # --- 우측 워크스페이스 탭 ---
        right = tk.Frame(paned, bg=BG_MAIN)
        paned.add(right, weight=4)

        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill="both", expand=True)

        self.ping_tab = TcpPingTab(self.notebook)
        self.tracert_tab = TcpTracertTab(self.notebook)
        self.notebook.add(self.ping_tab, text="  TCP Ping  ")
        self.notebook.add(self.tracert_tab, text="  TCP Tracert  ")

        # 컨텍스트 메뉴
        self.ctx_menu = tk.Menu(self, tearoff=0)
        self.ctx_menu.add_command(label="Telnet 접속", command=self._connect_selected)
        self.ctx_menu.add_command(label="TCP Ping 실행", command=self._ping_selected)
        self.ctx_menu.add_command(label="TCP Tracert 실행", command=self._tracert_selected)
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(label="IP 주소 복사", command=self._copy_selected_ip)
        self.ctx_menu.add_command(label="즐겨찾기 토글", command=self._toggle_fav_selected)
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(label="장비 편집", command=self._edit_selected)
        self.ctx_menu.add_command(label="장비 삭제", command=self._delete_selected)

    def _bind_shortcuts(self) -> None:
        self.bind("<Control-f>", lambda e: self.ent_search.focus_set())
        self.bind("<Control-n>", lambda e: self._add_host())

    def _refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.host_map.clear()

        query = self.var_search.get().strip().lower()
        fav_only = self.var_fav_only.get()

        grouped: Dict[str, List[HostEntry]] = {}
        for h in self.store.hosts:
            if fav_only and not h.favorite:
                continue
            haystack = f"{h.region} {h.name} {h.host} {h.port} {h.tags} {h.memo}".lower()
            if query and query not in haystack:
                continue
            grouped.setdefault(h.region, []).append(h)

        for region in sorted(grouped.keys()):
            hosts = sorted(grouped[region], key=lambda x: (not x.favorite, x.name.lower()))
            reg_id = self.tree.insert("", "end", text=f"📁 {region} ({len(hosts)})", values=("",), open=True)
            for h in hosts:
                star = "★ " if h.favorite else ""
                item_id = self.tree.insert(
                    reg_id,
                    "end",
                    text=f"{star}{h.name}",
                    values=(f"{h.host}:{h.port}",),
                )
                self.host_map[item_id] = h

    def _get_selected_host(self) -> Optional[HostEntry]:
        sel = self.tree.selection()
        if not sel:
            return None
        return self.host_map.get(sel[0])

    def _show_context_menu(self, event) -> None:
        row_id = self.tree.identify_row(event.y)
        if row_id and row_id in self.host_map:
            self.tree.selection_set(row_id)
            self.ctx_menu.tk_popup(event.x_root, event.y_root)

    def _add_host(self) -> None:
        dlg = HostDialog(self, self.store.regions())
        if dlg.result:
            self.store.add_or_update(dlg.result)
            self._refresh_tree()

    def _edit_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            messagebox.showinfo("알림", "편집할 장비를 목록에서 선택하세요.", parent=self)
            return
        dlg = HostDialog(self, self.store.regions(), h)
        if dlg.result:
            self.store.add_or_update(dlg.result)
            self._refresh_tree()

    def _delete_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            return
        if messagebox.askyesno("삭제 확인", f"'{h.name}' ({h.host}:{h.port}) 항목을 삭제할까요?", parent=self):
            self.store.delete(h.id)
            self._refresh_tree()

    def _toggle_fav_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            return
        h.favorite = not h.favorite
        self.store.add_or_update(h)
        self._refresh_tree()

    def _copy_selected_ip(self) -> None:
        h = self._get_selected_host()
        if not h:
            return
        self.clipboard_clear()
        self.clipboard_append(h.host)

    def _connect_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            messagebox.showinfo("알림", "접속할 장비를 선택하세요.", parent=self)
            return
        h.last_connected = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.store.add_or_update(h)
        tab = TelnetSessionTab(self.notebook, h, self._close_session_tab)
        short = h.name[:16]
        self.notebook.add(tab, text=f"  {short}  ")
        self.notebook.select(tab)

    def _close_session_tab(self, tab: TelnetSessionTab) -> None:
        self.notebook.forget(tab)
        tab.destroy()

    def _ping_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            self.notebook.select(self.ping_tab)
            return
        self.notebook.select(self.ping_tab)
        self.ping_tab.run_for_host(h.host, h.port)

    def _tracert_selected(self) -> None:
        h = self._get_selected_host()
        if not h:
            self.notebook.select(self.tracert_tab)
            return
        self.notebook.select(self.tracert_tab)
        self.tracert_tab.run_for_host(h.host, h.port)

    def _export_csv(self) -> None:
        path = filedialog.asksaveasfilename(
            parent=self,
            title="IP 리스트 CSV 내보내기",
            initialfile="net_telnet_hosts.csv",
            defaultextension=".csv",
            filetypes=[("CSV 파일", "*.csv")],
        )
        if not path:
            return
        try:
            cnt = self.store.export_csv(path)
            messagebox.showinfo("완료", f"{cnt}개 장비를 CSV로 내보냈습니다.\n{path}", parent=self)
        except OSError as exc:
            messagebox.showerror("오류", f"내보내기 실패:\n{exc}", parent=self)

    def _import_csv(self) -> None:
        path = filedialog.askopenfilename(
            parent=self,
            title="IP 리스트 CSV 가져오기",
            filetypes=[("CSV 파일", "*.csv"), ("모든 파일", "*.*")],
        )
        if not path:
            return
        try:
            cnt = self.store.import_csv(path)
            self._refresh_tree()
            messagebox.showinfo("완료", f"{cnt}개 장비를 가져왔습니다.", parent=self)
        except Exception as exc:
            messagebox.showerror("오류", f"가져오기 실패:\n{exc}", parent=self)


def main() -> None:
    app = NetTelnetApp()
    app.mainloop()


if __name__ == "__main__":
    main()