"""
📡 Supervision PING Réseau (Multi-IP) — PRO + Dashboard Live + Pause
===================================================================
✅ OK / TIMEOUT / ERROR
✅ Couleurs UI + Couleurs Excel
✅ Dashboard Live (OK/TIMEOUT/ERROR)
✅ Pause (sans arrêter les threads): ping + DB continuent, UI se fige
✅ SQLite auto-créée (IP + Logs + Settings logo)
✅ Optimisations perf: WAL + batch inserts + UI thread-safe
✅ IP DB: Add/Edit/Delete/Search + enabled + Logo configurable

Dépendances:
pip install tkcalendar openpyxl pillow
"""

import os
import re
import platform
import subprocess
import threading
import time
import queue
import sqlite3
from datetime import datetime, date

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from PIL import Image, ImageTk

try:
    from tkcalendar import DateEntry
    TKCALENDAR_OK = True
except Exception:
    TKCALENDAR_OK = False

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# =============================================================================
# Utils
# =============================================================================

def now_ts_local() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def split_ts(ts: str):
    if " " in ts:
        d, t = ts.split(" ", 1)
        return d, t
    return ts, ""

def validate_ip_or_host(s: str) -> bool:
    s = (s or "").strip()
    if not s:
        return False

    # IPv4
    ipv4 = re.fullmatch(r"(\d{1,3}\.){3}\d{1,3}", s)
    if ipv4:
        parts = s.split(".")
        return all(0 <= int(p) <= 255 for p in parts)

    # IPv6 (simple)
    if ":" in s and re.fullmatch(r"[0-9a-fA-F:]+", s):
        return True

    # Hostname (simple)
    if re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9\-\.]{0,253}[a-zA-Z0-9]?", s):
        return True

    return False


# =============================================================================
# Database
# =============================================================================

class PingDB:
    def __init__(self, db_path: str):
        self.db_path = db_path
        self._init_db()

    def _connect(self):
        conn = sqlite3.connect(self.db_path, check_same_thread=False)
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        conn.execute("PRAGMA temp_store=MEMORY;")
        conn.execute("PRAGMA foreign_keys=ON;")
        return conn

    def _init_db(self):
        conn = self._connect()
        cur = conn.cursor()

        cur.execute("""
        CREATE TABLE IF NOT EXISTS ip_addresses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ip TEXT NOT NULL UNIQUE,
            label TEXT DEFAULT '',
            grp TEXT DEFAULT '',
            enabled INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS ping_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ip_id INTEGER NOT NULL,
            ts TEXT NOT NULL,
            status TEXT NOT NULL,     -- OK / TIMEOUT / ERROR
            rtt_ms REAL,
            raw TEXT,
            FOREIGN KEY(ip_id) REFERENCES ip_addresses(id) ON DELETE CASCADE
        );
        """)

        cur.execute("CREATE INDEX IF NOT EXISTS idx_logs_ts ON ping_logs(ts);")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_logs_ip_ts ON ping_logs(ip_id, ts);")

        conn.commit()
        conn.close()

    # ---------------- IP CRUD ----------------

    def list_ips(self, only_enabled=False, search_text: str = ""):
        conn = self._connect()
        cur = conn.cursor()

        where = []
        params = []

        if only_enabled:
            where.append("enabled=1")

        if search_text.strip():
            st = f"{search_text.strip()}%"
            where.append("(ip LIKE ? OR label LIKE ? OR grp LIKE ?)")
            params.extend([st, st, st])

        where_sql = ("WHERE " + " AND ".join(where)) if where else ""
        cur.execute(
            f"SELECT id, ip, label, grp, enabled, created_at FROM ip_addresses {where_sql} ORDER BY ip",
            params
        )
        rows = cur.fetchall()
        conn.close()
        return rows

    def add_ip(self, ip: str, label: str = "", grp: str = "", enabled: bool = True):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO ip_addresses(ip,label,grp,enabled,created_at) VALUES(?,?,?,?,?)",
            (ip.strip(), label.strip(), grp.strip(), 1 if enabled else 0, now_ts_local())
        )
        conn.commit()
        conn.close()

    def update_ip(self, ip_id: int, ip: str, label: str, grp: str, enabled: bool):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute(
            "UPDATE ip_addresses SET ip=?, label=?, grp=?, enabled=? WHERE id=?",
            (ip.strip(), label.strip(), grp.strip(), 1 if enabled else 0, int(ip_id))
        )
        conn.commit()
        conn.close()

    def delete_ip(self, ip_id: int):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute("DELETE FROM ip_addresses WHERE id=?", (int(ip_id),))
        conn.commit()
        conn.close()

    # ---------------- Logs ----------------

    def insert_logs_batch(self, rows):
        if not rows:
            return
        conn = self._connect()
        cur = conn.cursor()
        cur.executemany(
            "INSERT INTO ping_logs(ip_id, ts, status, rtt_ms, raw) VALUES(?,?,?,?,?)",
            rows
        )
        conn.commit()
        conn.close()

    def query_logs(self, date_from: str, date_to: str, ip_ids=None, limit=None):
        conn = self._connect()
        cur = conn.cursor()

        start_ts = f"{date_from} 00:00:00"
        end_ts = f"{date_to} 23:59:59"

        params = [start_ts, end_ts]
        ip_filter = ""
        if ip_ids:
            placeholders = ",".join(["?"] * len(ip_ids))
            ip_filter = f" AND p.ip_id IN ({placeholders})"
            params.extend(ip_ids)

        lim = ""
        if limit is not None:
            lim = f" LIMIT {int(limit)}"

        cur.execute(
            f"""
            SELECT p.ts, i.ip, i.label, i.grp, p.status, p.rtt_ms, p.raw
            FROM ping_logs p
            JOIN ip_addresses i ON i.id = p.ip_id
            WHERE p.ts BETWEEN ? AND ? {ip_filter}
            ORDER BY p.ts DESC
            {lim}
            """,
            params
        )
        rows = cur.fetchall()
        conn.close()
        return rows

    def summary_stats(self, date_from: str, date_to: str, ip_ids=None):
        conn = self._connect()
        cur = conn.cursor()

        start_ts = f"{date_from} 00:00:00"
        end_ts = f"{date_to} 23:59:59"

        params = [start_ts, end_ts]
        ip_filter = ""
        if ip_ids:
            placeholders = ",".join(["?"] * len(ip_ids))
            ip_filter = f" AND i.id IN ({placeholders})"
            params.extend(ip_ids)

        cur.execute(
            f"""
            SELECT
                i.id,
                i.ip,
                i.label,
                i.grp,
                COUNT(p.id) AS total,
                SUM(CASE WHEN p.status='OK' THEN 1 ELSE 0 END) AS ok_cnt,
                SUM(CASE WHEN p.status='TIMEOUT' THEN 1 ELSE 0 END) AS timeout_cnt,
                SUM(CASE WHEN p.status='ERROR' THEN 1 ELSE 0 END) AS error_cnt,
                AVG(CASE WHEN p.status='OK' THEN p.rtt_ms END) AS avg_ok_rtt,
                MIN(CASE WHEN p.status='OK' THEN p.rtt_ms END) AS min_ok_rtt,
                MAX(CASE WHEN p.status='OK' THEN p.rtt_ms END) AS max_ok_rtt
            FROM ip_addresses i
            LEFT JOIN ping_logs p
                ON p.ip_id = i.id
               AND p.ts BETWEEN ? AND ?
            WHERE 1=1 {ip_filter}
            GROUP BY i.id, i.ip, i.label, i.grp
            ORDER BY i.ip
            """,
            params
        )
        agg_rows = cur.fetchall()

        params2 = [start_ts, end_ts]
        ip_filter2 = ""
        if ip_ids:
            placeholders = ",".join(["?"] * len(ip_ids))
            ip_filter2 = f" AND p.ip_id IN ({placeholders})"
            params2.extend(ip_ids)

        cur.execute(
            f"""
            SELECT p.ip_id, p.ts, p.status, p.rtt_ms
            FROM ping_logs p
            WHERE p.ts BETWEEN ? AND ? {ip_filter2}
            ORDER BY p.ts DESC
            """,
            params2
        )
        last_map = {}
        for ip_id, ts, status, rtt in cur.fetchall():
            if ip_id not in last_map:
                last_map[ip_id] = (ts, status, rtt)

        conn.close()

        out = []
        for ip_id, ip, label, grp, total, ok_cnt, timeout_cnt, error_cnt, avg_ok, min_ok, max_ok in agg_rows:
            total = total or 0
            ok_cnt = ok_cnt or 0
            timeout_cnt = timeout_cnt or 0
            error_cnt = error_cnt or 0
            uptime = (ok_cnt / total * 100.0) if total > 0 else 0.0
            last_ts, last_status, last_rtt = last_map.get(ip_id, ("", "", None))
            out.append({
                "IP": ip,
                "Label": label or "",
                "Groupe": grp or "",
                "Total": int(total),
                "OK": int(ok_cnt),
                "Timeout": int(timeout_cnt),
                "Error": int(error_cnt),
                "Uptime %": round(uptime, 2),
                "Avg RTT (ms)": round(avg_ok, 2) if avg_ok is not None else None,
                "Min RTT (ms)": round(min_ok, 2) if min_ok is not None else None,
                "Max RTT (ms)": round(max_ok, 2) if max_ok is not None else None,
                "Dernier TS": last_ts,
                "Dernier Statut": last_status,
                "Dernier RTT (ms)": round(last_rtt, 2) if isinstance(last_rtt, (int, float)) else None,
            })

        return out

    # ---------------- Settings (logo) ----------------

    def set_setting(self, key: str, value: str):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO app_settings(k,v) VALUES(?,?) "
            "ON CONFLICT(k) DO UPDATE SET v=excluded.v",
            (key, value)
        )
        conn.commit()
        conn.close()

    def get_setting(self, key: str, default: str = "") -> str:
        conn = self._connect()
        cur = conn.cursor()
        cur.execute("SELECT v FROM app_settings WHERE k=?", (key,))
        row = cur.fetchone()
        conn.close()
        return row[0] if row and row[0] is not None else default


# =============================================================================
# Ping Engine
# =============================================================================

class PingEngine:
    def __init__(self, result_queue: queue.Queue):
        self.q = result_queue
        self.running = False
        self._thread = None
        self._lock = threading.Lock()

        self.interval_sec = 1.0
        self.timeout_ms = 1500
        self.max_workers = 50

        self._targets = []
        self._next_due = {}
        self._os = platform.system().lower()

    def update_targets(self, targets):
        with self._lock:
            self._targets = list(targets)
            now = time.time()
            self._next_due = {t["ip_id"]: now for t in self._targets}

    def start(self):
        if self.running:
            return
        self.running = True
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def stop(self):
        self.running = False

    def _ping_once(self, ip: str):
        try:
            if "windows" in self._os:
                cmd = ["ping", "-n", "1", "-w", str(int(self.timeout_ms)), ip]
                sp_timeout = max(2, int(self.timeout_ms / 1000) + 2)
            else:
                timeout_sec = max(1, int(self.timeout_ms / 1000))
                cmd = ["ping", "-c", "1", "-W", str(timeout_sec), ip]
                sp_timeout = max(2, timeout_sec + 2)

            # p = subprocess.run(cmd, capture_output=True, text=True, timeout=sp_timeout)
            creationflags = 0
            if "windows" in self._os:
                creationflags = subprocess.CREATE_NO_WINDOW

            p = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=sp_timeout,
                creationflags=creationflags
            )

            out = ((p.stdout or "") + "\n" + (p.stderr or "")).strip()
            out_low = out.lower()

            if p.returncode == 0:
                rtt = None
                m = re.search(r"(time|temps)\s*[=<]\s*([\d\.]+)\s*ms", out_low)
                if not m:
                    m = re.search(r"(time|temps)\s*[=<]\s*([\d\.]+)ms", out_low)
                if m:
                    try:
                        rtt = float(m.group(2))
                    except:
                        rtt = None
                return "OK", rtt, "reply"

            # ✅ TIMEOUT keywords
            timeout_keywords = [
                "request timed out", "timed out", "timeout",
                "délai d’attente", "delai d'attente", "délai", "delai",
                "100% packet loss"
            ]
            if any(k in out_low for k in timeout_keywords):
                return "TIMEOUT", None, "no reply (timeout)"

            # ✅ ERROR keywords (DNS / invalid / unreachable / general failure)
            error_keywords = [
                "could not find host", "introuvable",
                "destination host unreachable", "hôte de destination injoignable",
                "general failure", "échec général",
                "network is unreachable",
                "transmit failed",
                "invalid", "bad address"
            ]
            if any(k in out_low for k in error_keywords):
                return "ERROR", None, out.replace("\r", " ").replace("\n", " ")[:180] or "error"

            short = out.replace("\r", " ").replace("\n", " ")
            return "ERROR", None, (short[:180] if short else "ping failed")

        except subprocess.TimeoutExpired:
            return "TIMEOUT", None, "subprocess timeout"
        except Exception as e:
            return "ERROR", None, f"exception: {str(e)[:180]}"

    def _loop(self):
        from concurrent.futures import ThreadPoolExecutor, as_completed

        while self.running:
            with self._lock:
                targets = list(self._targets)
                next_due = dict(self._next_due)

            if not targets:
                time.sleep(0.2)
                continue

            now = time.time()
            due = [t for t in targets if next_due.get(t["ip_id"], now) <= now]

            if not due:
                nearest = min(next_due.values()) if next_due else (now + 0.2)
                time.sleep(max(0.05, min(0.2, nearest - now)))
                continue

            with self._lock:
                base = time.time()
                for t in due:
                    self._next_due[t["ip_id"]] = base + float(self.interval_sec)

            workers = max(1, min(int(self.max_workers), len(due)))
            with ThreadPoolExecutor(max_workers=workers) as ex:
                fut_map = {ex.submit(self._ping_once, t["ip"]): t for t in due}
                for fut in as_completed(fut_map):
                    t = fut_map[fut]
                    ts = now_ts_local()
                    try:
                        status, rtt, raw = fut.result()
                    except Exception as e:
                        status, rtt, raw = "ERROR", None, f"exception: {str(e)[:180]}"

                    self.q.put({
                        "ip_id": t["ip_id"],
                        "ip": t["ip"],
                        "label": t.get("label", ""),
                        "grp": t.get("grp", ""),
                        "ts": ts,
                        "status": status,
                        "rtt_ms": rtt,
                        "raw": raw
                    })


# =============================================================================
# UI
# =============================================================================

class PingSupervisorProUI:
    def __init__(self, root):
        self.root = root
        self.root.title("📡 Supervision PING Réseau — PRO")
        self.root.geometry("1450x880")
        self.root.configure(bg="#f8f9fa")

        self.db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ping_monitor_pro.db")
        self.db = PingDB(self.db_path)

        # Logo (local file, no DB)
        self.logo_imgtk = None
        self.logo_filename = "./logo.jpeg"  # change ici si besoin

        self.q = queue.Queue()
        self.engine = PingEngine(self.q)

        # batch insert buffer
        self.db_buffer = []
        self.buffer_flush_size = 200
        self.buffer_flush_interval_ms = 800
        self._last_flush = time.time()

        self.ip_cache = []
        self.running = False

        # PAUSE = UI figée
        self.paused = False

        # export
        self.current_raw_rows = []
        self.current_summary_rows = []

        self.ip_search_var = tk.StringVar()
        self.ip_search_var.trace("w", lambda *_: self.refresh_ip_list())
        self.only_enabled_var = tk.BooleanVar(value=True)

        self.interval_var = tk.DoubleVar(value=1.0)
        self.timeout_var = tk.IntVar(value=1500)
        self.max_workers_var = tk.IntVar(value=50)

        # dashboard counters
        self.dash_ok = 0
        self.dash_timeout = 0
        self.dash_error = 0
        self.dash_last_ts = ""
        self.dash_total = 0

        self.ok_var = tk.StringVar(value="0")
        self.timeout_var_s = tk.StringVar(value="0")
        self.error_var = tk.StringVar(value="0")
        self.last_var = tk.StringVar(value="—")
        self.total_var = tk.StringVar(value="0")

        if TKCALENDAR_OK:
            self.date_from = None
            self.date_to = None
        else:
            self.date_from_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
            self.date_to_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))

        self.STATUS_COLORS = {
            "OK":      {"bg": "#D4EDDA", "fg": "#155724"},
            "TIMEOUT": {"bg": "#FFF3CD", "fg": "#856404"},
            "ERROR":   {"bg": "#F8D7DA", "fg": "#721C24"},
        }

        self._configure_styles()
        self._build_ui()
        self._configure_treeview_tags()
        self.refresh_ip_list()

        self.root.after(150, self._drain_queue_to_ui)
        self.root.after(self.buffer_flush_interval_ms, self._flush_db_buffer_timer)

    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("Professional.Treeview", rowheight=28)

        style.configure("Primary.TButton", background="#3498db", foreground="white", font=("Segoe UI", 9, "bold"))
        style.map("Primary.TButton", background=[("active", "#2980b9")])

        style.configure("Success.TButton", background="#27ae60", foreground="white", font=("Segoe UI", 9, "bold"))
        style.map("Success.TButton", background=[("active", "#229954")])

        style.configure("Danger.TButton", background="#e74c3c", foreground="white", font=("Segoe UI", 9, "bold"))
        style.map("Danger.TButton", background=[("active", "#c0392b")])

        style.configure("Secondary.TButton", background="#ecf0f1", foreground="#34495e", font=("Segoe UI", 8))

    # --- Cards helper ---
    def make_card(self, parent, title, width=None):
        shadow = tk.Frame(parent, bg="#dfe6e9")
        # shadow.pack(fill="x", pady=8, anchor="n")
        shadow.pack(fill="both", expand=True, pady=8)
        card = tk.Frame(shadow, bg="white", bd=0)
        card.pack(fill="x", padx=3, pady=3)

        head = tk.Frame(card, bg="white")
        head.pack(fill="x", padx=12, pady=(10, 6))
        tk.Label(head, text=title, bg="white", fg="#2c3e50",
                 font=("Segoe UI", 11, "bold")).pack(anchor="w")

        body = tk.Frame(card, bg="white")
        body.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        if width:
            shadow.configure(width=width)
            shadow.pack_propagate(False)

        return shadow, card, body

    def _build_ui(self):
        main = tk.Frame(self.root, bg="#f8f9fa")
        main.pack(fill="both", expand=True, padx=18, pady=18)

        # =========================
        # HEADER (title + logo)
        # =========================
        header = tk.Frame(main, bg="#f8f9fa")
        header.pack(fill="x", pady=(0, 10))

        left_head = tk.Frame(header, bg="#f8f9fa")
        left_head.pack(side="left", fill="x", expand=True)

        tk.Label(
            left_head,
            text="Supervision PING Réseau — Multi-IP (PRO)",
            font=("Segoe UI", 20, "bold"),
            fg="#2c3e50",
            bg="#f8f9fa"
        ).pack(anchor="w")

        tk.Label(
            left_head,
            text="Dashboard live • Pause sans stopper les threads • Couleurs UI + Excel",
            font=("Segoe UI", 11),
            fg="#7f8c8d",
            bg="#f8f9fa"
        ).pack(anchor="w", pady=(4, 0))

        # Right side: logo box
        logo_box = tk.Frame(header, bg="#f8f9fa")
        logo_box.pack(side="right", padx=(12, 0))

        # ✅ Pas de cadre bleu, juste l'image sur fond header
        self.logo_label = tk.Label(logo_box, bg="#f8f9fa")
        self.logo_label.pack(padx=6, pady=2)

        #
        btn_logo_row = tk.Frame(logo_box, bg="#f8f9fa")
        btn_logo_row.pack(fill="x", pady=(6, 0))
        # ttk.Button(btn_logo_row, text="🖼 Logo", style="Secondary.TButton", command=self.choose_logo).pack(side="right")

        # Load logo if defined
        self._load_logo_to_header()

        tk.Frame(main, height=2, bg="#3498db").pack(fill="x", pady=(6, 12))

        # =========================
        # DASHBOARD
        # =========================
        dash = tk.Frame(main, bg="#f8f9fa")
        dash.pack(fill="x", pady=(0, 12))

        def card(parent, title, value_var, top_bg, value_fg):
            c = tk.Frame(parent, bg="white", bd=1, relief="solid")
            c.pack(side="left", padx=(0, 12), fill="x", expand=True)

            top = tk.Frame(c, bg=top_bg, height=6)
            top.pack(fill="x")

            body = tk.Frame(c, bg="white")
            body.pack(fill="both", expand=True, padx=12, pady=10)

            tk.Label(body, text=title, bg="white", fg="#2c3e50",
                     font=("Segoe UI", 10, "bold")).pack(anchor="w")
            tk.Label(body, textvariable=value_var, bg="white", fg=value_fg,
                     font=("Segoe UI", 22, "bold")).pack(anchor="w")
            return c

        card(dash, "✅ OK", self.ok_var, self.STATUS_COLORS["OK"]["bg"], self.STATUS_COLORS["OK"]["fg"])
        card(dash, "⏱ TIMEOUT", self.timeout_var_s, self.STATUS_COLORS["TIMEOUT"]["bg"],
             self.STATUS_COLORS["TIMEOUT"]["fg"])
        card(dash, "❌ ERROR", self.error_var, self.STATUS_COLORS["ERROR"]["bg"], self.STATUS_COLORS["ERROR"]["fg"])

        info = tk.Frame(main, bg="#f8f9fa")
        info.pack(fill="x", pady=(0, 12))

        tk.Label(info, text="Total session:", bg="#f8f9fa", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        tk.Label(info, textvariable=self.total_var, bg="#f8f9fa", fg="#2c3e50",
                 font=("Segoe UI", 9)).pack(side="left", padx=(6, 18))

        tk.Label(info, text="Dernière réponse:", bg="#f8f9fa", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        tk.Label(info, textvariable=self.last_var, bg="#f8f9fa", fg="#2c3e50",
                 font=("Segoe UI", 9)).pack(side="left", padx=(6, 0))

        # =========================
        # CONTENT (LEFT scrollable + RIGHT results)
        # =========================
        content = tk.Frame(main, bg="#f8f9fa")
        content.pack(fill="both", expand=True)

        # ---------- LEFT column (scrollable) ----------
        left = tk.Frame(content, bg="#f8f9fa", width=460)
        left.pack(side="left", fill="y", padx=(0, 16))
        left.pack_propagate(False)

        left_canvas = tk.Canvas(left, bg="#f8f9fa", highlightthickness=0)
        left_canvas.pack(side="left", fill="both", expand=True)

        left_scroll = ttk.Scrollbar(left, orient="vertical", command=left_canvas.yview)
        left_scroll.pack(side="right", fill="y")

        left_canvas.configure(yscrollcommand=left_scroll.set)

        left_panel = tk.Frame(left_canvas, bg="#f8f9fa")
        left_window = left_canvas.create_window((0, 0), window=left_panel, anchor="nw")

        def _left_on_configure(_event):
            left_canvas.configure(scrollregion=left_canvas.bbox("all"))

        left_panel.bind("<Configure>", _left_on_configure)

        def _left_on_canvas_configure(event):
            left_canvas.itemconfig(left_window, width=event.width)

        left_canvas.bind("<Configure>", _left_on_canvas_configure)

        # Mouse wheel binds only when cursor is over left panel
        def _on_mousewheel(event):
            # Windows / mac (delta)
            if hasattr(event, "delta") and event.delta:
                left_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            else:
                # Linux (Button-4/5)
                if getattr(event, "num", None) == 4:
                    left_canvas.yview_scroll(-1, "units")
                elif getattr(event, "num", None) == 5:
                    left_canvas.yview_scroll(1, "units")

        def _bind_wheel(_):
            left_canvas.bind_all("<MouseWheel>", _on_mousewheel)
            left_canvas.bind_all("<Button-4>", _on_mousewheel)
            left_canvas.bind_all("<Button-5>", _on_mousewheel)

        def _unbind_wheel(_):
            left_canvas.unbind_all("<MouseWheel>")
            left_canvas.unbind_all("<Button-4>")
            left_canvas.unbind_all("<Button-5>")

        left_panel.bind("<Enter>", _bind_wheel)
        left_panel.bind("<Leave>", _unbind_wheel)

        # Put cards inside left_panel
        _, _, ip_body = self.make_card(left_panel, "📋 IP Database")
        _, _, mon_body = self.make_card(left_panel, "⚙️ Monitoring")

        # ---------- RIGHT column ----------
        right = tk.Frame(content, bg="#f8f9fa")
        right.pack(side="right", fill="both", expand=True)

        # =========================
        # IP DATABASE (inside ip_body)
        # =========================
        ip_frame = tk.LabelFrame(
            ip_body, text=" 📋 IP Database ",
            font=("Segoe UI", 11, "bold"),
            fg="#2c3e50", bg="white",
            bd=1, relief="solid", padx=12, pady=12
        )
        ip_frame.pack(fill="x", pady=(0, 0))

        tk.Label(
            ip_frame, text="🔍 Rechercher (IP / label / groupe)",
            font=("Segoe UI", 9, "bold"),
            fg="#34495e", bg="white"
        ).pack(anchor="w")

        tk.Entry(
            ip_frame, textvariable=self.ip_search_var,
            font=("Segoe UI", 9),
            bg="white", fg="#2c3e50",
            bd=1, relief="solid"
        ).pack(fill="x", pady=(5, 8))

        tk.Checkbutton(
            ip_frame, text="Afficher seulement les IP activées",
            variable=self.only_enabled_var,
            bg="white", fg="#2c3e50",
            command=self.refresh_ip_list
        ).pack(anchor="w", pady=(0, 8))

        lb_container = tk.Frame(ip_frame, bg="white", bd=1, relief="solid")
        lb_container.pack(fill="x")

        self.ip_listbox = tk.Listbox(
            lb_container,
            selectmode="extended",
            height=12,
            exportselection=False,
            font=("Segoe UI", 9),
            bg="white", fg="#2c3e50",
            selectbackground="#3498db",
            selectforeground="white",
            bd=0, highlightthickness=0
        )
        self.ip_listbox.pack(fill="both", padx=5, pady=5)

        btn_row = tk.Frame(ip_frame, bg="white")
        btn_row.pack(fill="x", pady=(10, 0))

        ttk.Button(btn_row, text="➕ Ajouter", style="Success.TButton",
                   command=self._add_ip_dialog, width=12).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="✏️ Modifier", style="Primary.TButton",
                   command=self._edit_ip_dialog, width=12).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="🗑 Supprimer", style="Danger.TButton",
                   command=self._delete_selected_ips, width=12).pack(side="left")


        btn_row2 = tk.Frame(ip_frame, bg="white")
        btn_row2.pack(fill="x", pady=(8, 0))
        ttk.Button(btn_row2, text="✅ Tout", style="Secondary.TButton",
                   command=lambda: self.ip_listbox.select_set(0, tk.END)).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row2, text="🚫 Rien", style="Secondary.TButton",
                   command=lambda: self.ip_listbox.select_clear(0, tk.END)).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row2, text="🔄 Rafraîchir", style="Secondary.TButton",
                   command=self.refresh_ip_list).pack(side="left")

        # =========================
        # MONITORING (inside mon_body)
        # =========================
        ctrl = tk.LabelFrame(
            mon_body, text=" ⚙️ Monitoring ",
            font=("Segoe UI", 11, "bold"),
            fg="#2c3e50", bg="white",
            bd=1, relief="solid", padx=12, pady=12
        )
        ctrl.pack(fill="x", pady=(0, 0))

        grid = tk.Frame(ctrl, bg="white")
        grid.pack(fill="x")

        tk.Label(grid, text="⏱ Intervalle (sec)", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
        tk.Entry(grid, textvariable=self.interval_var, width=10, bd=1, relief="solid").grid(row=0, column=1, padx=10)

        tk.Label(grid, text="⌛ Timeout (ms)", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=(8, 0))
        tk.Entry(grid, textvariable=self.timeout_var, width=10, bd=1, relief="solid").grid(row=1, column=1, padx=10,
                                                                                           pady=(8, 0))

        tk.Label(grid, text="🧵 Workers", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", pady=(8, 0))
        tk.Entry(grid, textvariable=self.max_workers_var, width=10, bd=1, relief="solid").grid(row=2, column=1, padx=10,
                                                                                               pady=(8, 0))

        btns = tk.Frame(ctrl, bg="white")
        btns.pack(fill="x", pady=(10, 0))

        self.start_btn = ttk.Button(btns, text="▶ Start", style="Primary.TButton",
                                    command=self.start_monitoring, width=14)
        self.start_btn.pack(side="left", padx=(0, 8))

        self.stop_btn = ttk.Button(btns, text="⏹ Stop", style="Danger.TButton",
                                   command=self.stop_monitoring, width=14, state="disabled")
        self.stop_btn.pack(side="left", padx=(0, 8))

        self.pause_btn = ttk.Button(btns, text="⏸ Pause", style="Secondary.TButton",
                                    command=self.toggle_pause, width=14, state="disabled")
        self.pause_btn.pack(side="left")

        self.status_label = tk.Label(
            ctrl, text="🔄 Sélectionnez des IP puis Start",
            font=("Segoe UI", 9),
            fg="#7f8c8d", bg="white"
        )
        self.status_label.pack(anchor="w", pady=(10, 0))

        # =========================
        # RESULTS (right)
        # =========================
        tabs_frame = tk.LabelFrame(
            right, text=" 📊 Résultats ",
            font=("Segoe UI", 11, "bold"),
            fg="#2c3e50", bg="white",
            bd=1, relief="solid", padx=12, pady=12
        )
        tabs_frame.pack(fill="both", expand=True)

        tools = tk.Frame(tabs_frame, bg="white")
        tools.pack(fill="x", pady=(0, 10))

        tk.Label(tools, text="📅 Période:", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 9, "bold")).pack(side="left")

        if TKCALENDAR_OK:
            self.date_from = DateEntry(
                tools, width=12, background="#3498db", foreground="white",
                borderwidth=0, date_pattern="yyyy-mm-dd", font=("Segoe UI", 9)
            )
            self.date_from.set_date(date.today())
            self.date_from.pack(side="left", padx=(8, 10))

            tk.Label(tools, text="→", bg="white", fg="#2c3e50",
                     font=("Segoe UI", 9, "bold")).pack(side="left")

            self.date_to = DateEntry(
                tools, width=12, background="#3498db", foreground="white",
                borderwidth=0, date_pattern="yyyy-mm-dd", font=("Segoe UI", 9)
            )
            self.date_to.set_date(date.today())
            self.date_to.pack(side="left", padx=(8, 10))
        else:
            tk.Entry(tools, width=12, textvariable=self.date_from_var, bd=1, relief="solid").pack(side="left",
                                                                                                  padx=(8, 10))
            tk.Label(tools, text="→", bg="white", fg="#2c3e50",
                     font=("Segoe UI", 9, "bold")).pack(side="left")
            tk.Entry(tools, width=12, textvariable=self.date_to_var, bd=1, relief="solid").pack(side="left",
                                                                                                padx=(8, 10))

        ttk.Button(tools, text="🔍 Charger", style="Secondary.TButton",
                   command=self.load_period).pack(side="left", padx=(10, 8))
        ttk.Button(tools, text="🧹 Vider", style="Secondary.TButton",
                   command=self.clear_views).pack(side="left")

        self.export_btn = ttk.Button(tools, text="📊 Export Excel", style="Success.TButton",
                                     command=self.export_excel, state="disabled")
        self.export_btn.pack(side="right")

        self.nb = ttk.Notebook(tabs_frame)
        self.nb.pack(fill="both", expand=True)

        # Summary tab
        summary_tab = tk.Frame(self.nb, bg="white")
        self.nb.add(summary_tab, text="Résumé (par IP)")

        self.summary_tree = ttk.Treeview(summary_tab, style="Professional.Treeview", show="headings")
        s_cols = (
            "IP", "Label", "Groupe",
            "Total", "OK", "Timeout", "Error", "Uptime %",
            "Avg RTT (ms)", "Min RTT (ms)", "Max RTT (ms)",
            "Dernier TS", "Dernier Statut", "Dernier RTT (ms)"
        )
        self.summary_tree["columns"] = s_cols

        for c in s_cols:
            w = 120
            if c in ("Label", "Groupe"):
                w = 180
            if c == "Dernier TS":
                w = 160
            self.summary_tree.heading(c, text=c)
            self.summary_tree.column(c, width=w, anchor="center")

        self.summary_tree.column("Label", anchor="w")
        self.summary_tree.column("Groupe", anchor="w")
        self.summary_tree.pack(fill="both", expand=True)

        # Raw tab
        hist_tab = tk.Frame(self.nb, bg="white")
        self.nb.add(hist_tab, text="Historique (Raw)")

        self.raw_tree = ttk.Treeview(hist_tab, style="Professional.Treeview", show="headings")
        r_cols = ("Date", "Heure", "IP", "Label", "Groupe", "Statut", "RTT (ms)", "Détails")
        self.raw_tree["columns"] = r_cols

        for c in r_cols:
            w = 140
            if c in ("Label", "Groupe"):
                w = 200
            if c == "Détails":
                w = 340
            self.raw_tree.heading(c, text=c)
            self.raw_tree.column(c, width=w, anchor="center")

        self.raw_tree.column("Label", anchor="w")
        self.raw_tree.column("Groupe", anchor="w")
        self.raw_tree.column("Détails", anchor="w")
        self.raw_tree.pack(fill="both", expand=True)

    def _configure_treeview_tags(self):
        for status, c in self.STATUS_COLORS.items():
            self.raw_tree.tag_configure(status, background=c["bg"], foreground=c["fg"])
            self.summary_tree.tag_configure(status, background=c["bg"], foreground=c["fg"])

    # =============================================================================
    # Pause / Dashboard
    # =============================================================================

    def toggle_pause(self):
        if not self.running:
            return
        self.paused = not self.paused
        if self.paused:
            self.pause_btn.config(text="▶ Resume")
            self.status_label.config(text="⏸ PAUSE (DB continue, UI figée)", fg="#f39c12")
        else:
            self.pause_btn.config(text="⏸ Pause")
            self.status_label.config(text="🟢 Monitoring ON (UI en direct)", fg="#27ae60")

    def _update_dashboard(self, status: str, ts: str):
        self.dash_total += 1
        if status == "OK":
            self.dash_ok += 1
        elif status == "TIMEOUT":
            self.dash_timeout += 1
        elif status == "ERROR":
            self.dash_error += 1

        self.dash_last_ts = ts

        self.ok_var.set(str(self.dash_ok))
        self.timeout_var_s.set(str(self.dash_timeout))
        self.error_var.set(str(self.dash_error))
        self.total_var.set(str(self.dash_total))
        self.last_var.set(self.dash_last_ts)

    # =============================================================================
    # IP List
    # =============================================================================

    def refresh_ip_list(self):
        rows = self.db.list_ips(
            only_enabled=self.only_enabled_var.get(),
            search_text=self.ip_search_var.get()
        )
        self.ip_cache = rows
        self.ip_listbox.delete(0, tk.END)
        for (ip_id, ip, label, grp, enabled, created_at) in rows:
            icon = "🟢" if enabled else "⚪"
            extra = []
            if grp:
                extra.append(f"[{grp}]")
            if label:
                extra.append(f"({label})")
            extra_str = " ".join(extra)
            self.ip_listbox.insert(tk.END, f"{icon} {ip} {extra_str}  id:{ip_id}")

    def _get_selected_ip_rows(self):
        idxs = self.ip_listbox.curselection()
        selected = []
        for i in idxs:
            if 0 <= i < len(self.ip_cache):
                selected.append(self.ip_cache[i])
        return selected

    def _add_ip_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("Ajouter une IP")
        win.geometry("390x285")
        win.configure(bg="white")
        win.transient(self.root)
        win.grab_set()

        ip_var = tk.StringVar()
        label_var = tk.StringVar()
        grp_var = tk.StringVar()
        enabled_var = tk.BooleanVar(value=True)

        tk.Label(win, text="IP / Hostname", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(15, 5))
        ip_entry = tk.Entry(win, textvariable=ip_var, bd=1, relief="solid")
        ip_entry.pack(fill="x", padx=15)
        ip_entry.focus_set()

        tk.Label(win, text="Label (optionnel)", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(12, 5))
        tk.Entry(win, textvariable=label_var, bd=1, relief="solid").pack(fill="x", padx=15)

        tk.Label(win, text="Groupe (optionnel)", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(12, 5))
        tk.Entry(win, textvariable=grp_var, bd=1, relief="solid").pack(fill="x", padx=15)

        tk.Checkbutton(win, text="Activée", variable=enabled_var, bg="white", fg="#2c3e50").pack(anchor="w", padx=15, pady=(10, 0))

        def save():
            ip = ip_var.get().strip()
            if not validate_ip_or_host(ip):
                messagebox.showerror("❌", "IP / hostname invalide.")
                return
            try:
                self.db.add_ip(ip, label_var.get(), grp_var.get(), enabled_var.get())
                self.refresh_ip_list()
                win.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("❌", "Cette IP existe déjà dans la base.")
            except Exception as e:
                messagebox.showerror("❌", f"Erreur:\n{e}")

        btns = tk.Frame(win, bg="white")
        btns.pack(fill="x", padx=15, pady=15)
        ttk.Button(btns, text="✅ Enregistrer", style="Success.TButton", command=save).pack(side="left")
        ttk.Button(btns, text="Annuler", style="Secondary.TButton", command=win.destroy).pack(side="right")

    def _edit_ip_dialog(self):
        sel = self._get_selected_ip_rows()
        if len(sel) != 1:
            messagebox.showwarning("⚠️", "Sélectionnez exactement 1 IP à modifier.")
            return

        ip_id, ip, label, grp, enabled, created_at = sel[0]

        win = tk.Toplevel(self.root)
        win.title("Modifier une IP")
        win.geometry("390x305")
        win.configure(bg="white")
        win.transient(self.root)
        win.grab_set()

        ip_var = tk.StringVar(value=ip)
        label_var = tk.StringVar(value=label or "")
        grp_var = tk.StringVar(value=grp or "")
        enabled_var = tk.BooleanVar(value=bool(enabled))

        tk.Label(win, text="IP / Hostname", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(15, 5))
        tk.Entry(win, textvariable=ip_var, bd=1, relief="solid").pack(fill="x", padx=15)

        tk.Label(win, text="Label", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(12, 5))
        tk.Entry(win, textvariable=label_var, bd=1, relief="solid").pack(fill="x", padx=15)

        tk.Label(win, text="Groupe", bg="white", fg="#2c3e50",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(12, 5))
        tk.Entry(win, textvariable=grp_var, bd=1, relief="solid").pack(fill="x", padx=15)

        tk.Checkbutton(win, text="Activée", variable=enabled_var, bg="white", fg="#2c3e50").pack(anchor="w", padx=15, pady=(10, 0))

        def save():
            new_ip = ip_var.get().strip()
            if not validate_ip_or_host(new_ip):
                messagebox.showerror("❌", "IP / hostname invalide.")
                return
            try:
                self.db.update_ip(ip_id, new_ip, label_var.get(), grp_var.get(), enabled_var.get())
                self.refresh_ip_list()
                win.destroy()
            except sqlite3.IntegrityError:
                messagebox.showerror("❌", "Cette IP existe déjà dans la base.")
            except Exception as e:
                messagebox.showerror("❌", f"Erreur:\n{e}")

        btns = tk.Frame(win, bg="white")
        btns.pack(fill="x", padx=15, pady=15)
        ttk.Button(btns, text="✅ Enregistrer", style="Success.TButton", command=save).pack(side="left")
        ttk.Button(btns, text="Annuler", style="Secondary.TButton", command=win.destroy).pack(side="right")

    def _delete_selected_ips(self):
        sel = self._get_selected_ip_rows()
        if not sel:
            messagebox.showwarning("⚠️", "Sélectionnez au moins 1 IP à supprimer.")
            return
        if not messagebox.askyesno("Confirmation", f"Supprimer {len(sel)} IP(s) et leur historique ?"):
            return
        try:
            for ip_id, *_ in sel:
                self.db.delete_ip(ip_id)
            self.refresh_ip_list()
        except Exception as e:
            messagebox.showerror("❌", f"Erreur:\n{e}")

    # =============================================================================
    # Monitoring
    # =============================================================================

    def start_monitoring(self):
        try:
            interval = float(self.interval_var.get())
            if interval < 0.2:
                interval = 0.2
            timeout_ms = int(self.timeout_var.get())
            workers = int(self.max_workers_var.get())
            if timeout_ms < 200:
                timeout_ms = 200
            if workers < 1:
                workers = 1
        except Exception:
            messagebox.showerror("❌", "Paramètres invalides (interval/timeout/workers).")
            return

        sel = self._get_selected_ip_rows()
        if not sel:
            messagebox.showwarning("⚠️", "Sélectionnez au moins 1 IP.")
            return

        targets = []
        for ip_id, ip, label, grp, enabled, created_at in sel:
            targets.append({"ip_id": ip_id, "ip": ip, "label": label or "", "grp": grp or ""})

        self.engine.interval_sec = interval
        self.engine.timeout_ms = timeout_ms
        self.engine.max_workers = workers
        self.engine.update_targets(targets)
        self.engine.start()

        self.running = True
        self.paused = False
        self.pause_btn.config(text="⏸ Pause", state="normal")

        self.start_btn.config(state="disabled")
        self.stop_btn.config(state="normal")

        self.status_label.config(
            text=f"🟢 Monitoring ON • {len(targets)} IP • interval={interval}s • timeout={timeout_ms}ms • workers={workers}",
            fg="#27ae60"
        )

    def stop_monitoring(self):
        self.engine.stop()
        self.running = False
        self.paused = False

        self.start_btn.config(state="normal")
        self.stop_btn.config(state="disabled")
        self.pause_btn.config(state="disabled", text="⏸ Pause")

        self.status_label.config(text="⏹ Monitoring OFF", fg="#e67e22")

    # =============================================================================
    # Queue drain + UI update
    # =============================================================================

    def _drain_queue_to_ui(self):
        drained = 0
        max_per_tick = 250

        while drained < max_per_tick:
            try:
                item = self.q.get_nowait()
            except queue.Empty:
                break
            drained += 1

            # buffer DB always
            self.db_buffer.append((item["ip_id"], item["ts"], item["status"], item["rtt_ms"], item.get("raw")))

            # dashboard always
            self._update_dashboard(item["status"], item["ts"])

            # pause => freeze UI tables
            if self.paused:
                continue

            d, t = split_ts(item["ts"])
            rtt = item["rtt_ms"]
            rtt_str = f"{rtt:.1f}" if isinstance(rtt, (int, float)) else "—"
            details = item.get("raw", "") or ""

            row = (d, t, item["ip"], item.get("label", ""), item.get("grp", ""),
                   item["status"], rtt_str, details)

            tag = item["status"] if item["status"] in self.STATUS_COLORS else ""
            iid = self.raw_tree.insert("", "end", values=row, tags=(tag,))
            self.raw_tree.move(iid, "", 0)

        if self.raw_tree.get_children() or self.summary_tree.get_children():
            self.export_btn.config(state="normal")

        self.root.after(150, self._drain_queue_to_ui)

    def _flush_db_buffer_timer(self):
        try:
            if self.db_buffer:
                if len(self.db_buffer) >= self.buffer_flush_size or (time.time() - self._last_flush) >= (self.buffer_flush_interval_ms / 1000.0):
                    batch = self.db_buffer[:]
                    self.db_buffer.clear()
                    self._last_flush = time.time()
                    self.db.insert_logs_batch(batch)
        except Exception:
            pass
        finally:
            self.root.after(self.buffer_flush_interval_ms, self._flush_db_buffer_timer)

    # =============================================================================
    # Period load + export
    # =============================================================================

    def _get_date_range(self):
        if TKCALENDAR_OK:
            d1 = self.date_from.get_date().strftime("%Y-%m-%d")
            d2 = self.date_to.get_date().strftime("%Y-%m-%d")
        else:
            d1 = self.date_from_var.get().strip()
            d2 = self.date_to_var.get().strip()
        return d1, d2

    def clear_views(self):
        for it in self.summary_tree.get_children():
            self.summary_tree.delete(it)
        for it in self.raw_tree.get_children():
            self.raw_tree.delete(it)
        self.current_raw_rows = []
        self.current_summary_rows = []
        self.export_btn.config(state="disabled")

    def load_period(self):
        # flush buffer
        try:
            if self.db_buffer:
                batch = self.db_buffer[:]
                self.db_buffer.clear()
                self.db.insert_logs_batch(batch)
        except Exception:
            pass

        d1, d2 = self._get_date_range()
        sel = self._get_selected_ip_rows()
        ip_ids = [x[0] for x in sel] if sel else None

        try:
            summary = self.db.summary_stats(d1, d2, ip_ids=ip_ids)
            raw = self.db.query_logs(d1, d2, ip_ids=ip_ids, limit=None)
        except Exception as e:
            messagebox.showerror("❌", f"Erreur chargement:\n{e}")
            return

        self.clear_views()

        self.current_summary_rows = summary[:]
        for row in summary:
            vals = (
                row["IP"], row["Label"], row["Groupe"],
                row["Total"], row["OK"], row["Timeout"], row["Error"],
                row["Uptime %"],
                row["Dernier TS"] or "—",
                row["Dernier Statut"] or "—",
            )
            tag = (row.get("Dernier Statut") or "")
            tag = tag if tag in self.STATUS_COLORS else ""
            self.summary_tree.insert("", "end", values=vals, tags=(tag,))

        self.current_raw_rows = []
        for ts, ip, label, grp, status, rtt, raw_msg in raw:
            d, t = split_ts(ts)
            rtt_str = f"{float(rtt):.1f}" if rtt is not None else "—"
            details = raw_msg or ""
            self.current_raw_rows.append({
                "Date": d, "Heure": t, "IP": ip, "Label": label or "", "Groupe": grp or "",
                "Statut": status, "RTT (ms)": rtt_str, "Détails": details
            })
            tag = status if status in self.STATUS_COLORS else ""
            self.raw_tree.insert("", "end", values=(d, t, ip, label or "", grp or "", status, rtt_str, details), tags=(tag,))

        if summary or raw:
            self.export_btn.config(state="normal")
            self.status_label.config(text=f"✅ Chargé: Summary={len(summary)} IP • Raw={len(raw)} lignes", fg="#27ae60")
        else:
            self.status_label.config(text="📭 Aucun résultat pour la période", fg="#e74c3c")

    def export_excel(self):
        # export from loaded data (preferred)
        summary_rows = self.current_summary_rows
        raw_rows = self.current_raw_rows

        if not summary_rows and not raw_rows:
            messagebox.showwarning("⚠️", "Aucune donnée à exporter.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Fichiers Excel", "*.xlsx"), ("Tous les fichiers", "*.*")],
            initialfile=f"export_ping_pro_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            title="Enregistrer le fichier Excel"
        )
        if not file_path:
            return

        fill_ok = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        fill_to = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
        fill_er = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")

        def fill_for_status(status: str):
            if status == "OK":
                return fill_ok
            if status == "TIMEOUT":
                return fill_to
            if status == "ERROR":
                return fill_er
            return None

        try:
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "Summary"
            summary_cols = ["IP", "Label", "Groupe", "Total", "OK", "Timeout", "Error", "Uptime %", "Dernier TS", "Dernier Statut"]
            ws1.append(summary_cols)

            for r in summary_rows:
                ws1.append([
                    r.get("IP", ""),
                    r.get("Label", ""),
                    r.get("Groupe", ""),
                    r.get("Total", 0),
                    r.get("OK", 0),
                    r.get("Timeout", 0),
                    r.get("Error", 0),
                    r.get("Uptime %", 0.0),
                    r.get("Dernier TS", "") or "—",
                    r.get("Dernier Statut", "") or "—",
                ])
                f = fill_for_status(r.get("Dernier Statut", ""))
                if f:
                    for cell in ws1[ws1.max_row]:
                        cell.fill = f

            ws2 = wb.create_sheet("Raw Logs")
            raw_cols = ["Date", "Heure", "IP", "Label", "Groupe", "Statut", "RTT (ms)", "Détails"]
            ws2.append(raw_cols)

            for r in raw_rows:
                ws2.append([
                    r.get("Date", ""),
                    r.get("Heure", ""),
                    r.get("IP", ""),
                    r.get("Label", ""),
                    r.get("Groupe", ""),
                    r.get("Statut", ""),
                    r.get("RTT (ms)", ""),
                    r.get("Détails", ""),
                ])
                f = fill_for_status(r.get("Statut", ""))
                if f:
                    for cell in ws2[ws2.max_row]:
                        cell.fill = f

            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
            header_alignment = Alignment(horizontal="center", vertical="center")

            for ws in (ws1, ws2):
                for cell in ws[1]:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = header_alignment

                for col in ws.columns:
                    max_len = 0
                    letter = col[0].column_letter
                    for cell in col:
                        try:
                            max_len = max(max_len, len(str(cell.value)))
                        except:
                            pass
                    ws.column_dimensions[letter].width = min(max_len + 2, 70)

            wb.save(file_path)
            messagebox.showinfo("✅ Succès", f"Export OK (avec couleurs):\n{file_path}")

        except Exception as e:
            messagebox.showerror("❌", f"Erreur export:\n{e}")

    # =============================================================================
    # Logo
    # =============================================================================

    def _app_dir(self) -> str:
        """
        Retourne le dossier de l'application :
        - en mode script : dossier du .py
        - en mode exe (PyInstaller) : dossier du .exe
        """
        try:
            import sys
            if getattr(sys, "frozen", False):
                return os.path.dirname(sys.executable)
        except Exception:
            pass
        return os.path.dirname(os.path.abspath(__file__))

    def _load_logo_to_header(self):
        """
        Charge un logo local (sans DB).
        Le fichier doit être à côté du script/exe: logo1.jpeg (ou ton nom).
        """
        try:
            logo_path = os.path.join(self._app_dir(), self.logo_filename)

            if not os.path.exists(logo_path):
                # Placeholder si logo absent
                self.logo_label.config(
                    image="",
                    text="LOGO",
                    fg="white",
                    font=("Segoe UI", 14, "bold")
                )
                self.logo_imgtk = None
                return

            img = Image.open(logo_path)
            # si PNG transparent: garder l'alpha et l'afficher proprement
            try:
                if img.mode not in ("RGBA", "LA"):
                    img = img.convert("RGBA")
            except Exception:
                pass

            target_w, target_h = 150, 90
            img = img.resize((target_w, target_h), Image.Resampling.LANCZOS)

            self.logo_imgtk = ImageTk.PhotoImage(img)
            self.logo_label.config(image=self.logo_imgtk, text="")

        except Exception:
            self.logo_label.config(
                image="",
                text="LOGO",
                fg="white",
                font=("Segoe UI", 14, "bold")
            )
            self.logo_imgtk = None


# =============================================================================
# Main
# =============================================================================

def main():
    root = tk.Tk()
    try:
        root.iconbitmap(default="icon.ico")
    except:
        pass

    app = PingSupervisorProUI(root)

    root.update_idletasks()
    w = root.winfo_width()
    h = root.winfo_height()
    x = (root.winfo_screenwidth() // 2) - (w // 2)
    y = (root.winfo_screenheight() // 2) - (h // 2)
    root.geometry(f"+{x}+{y}")
    root.minsize(1100, 650)

    root.mainloop()

if __name__ == "__main__":
    main()
