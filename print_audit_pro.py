import csv
import json
import logging
from logging.handlers import RotatingFileHandler
import os
import queue
import sqlite3
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import traceback
import winreg
import xml.etree.ElementTree as ET
from datetime import datetime, timezone, timedelta

import pymysql
import pystray
from PIL import Image, ImageDraw
import win32api
import win32event
import win32evtlog
import winerror

# ================= 基础配置 =================
# 锁定程序真实所在目录，防止计划任务启动时工作目录落到 System32
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
    APP_EXEC = os.path.abspath(sys.executable)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    APP_EXEC = os.path.abspath(__file__)

LOG_CHANNEL = "Microsoft-Windows-PrintService/Operational"
XPATH_QUERY = "*[System[(EventID=307)]]"
CONFIG_FILE = os.path.join(APP_DIR, "config.json")
ERROR_LOG_FILE = os.path.join(APP_DIR, "audit_error.log")

TASK_AUTOSTART = "PrintAuditPro_AutoStart"
TASK_WATCHDOG = "PrintAuditPro_Watchdog"
MUTEX_NAME_GLOBAL = "Global\\PrintAuditPro_SingleInstance_Mutex_v3"
MUTEX_NAME_LOCAL = "Local\\PrintAuditPro_SingleInstance_Mutex_v3"

LOCAL_TZ = timezone(timedelta(hours=8))

DEFAULT_CONFIG = {
    "db_type": "sqlite",  # sqlite 或 mysql
    "sqlite_path": os.path.join(APP_DIR, "print_audit.db"),
    "mysql_host": "127.0.0.1",
    "mysql_port": 3306,
    "mysql_user": "root",
    "mysql_pass": "",
    "mysql_db": "print_audit",
    "auto_listen_on_start": True,
    "auto_config_event_log": True,   # 启动时自动启用并扩容系统打印日志
    "event_log_max_mb": 256          # 默认系统日志存储容量 (MB)，可设为 100/256/512/1024
}
# ============================================


def setup_logger() -> logging.Logger:
    """配置带大小轮转的运行与错误日志 (单文件上限 5MB，最多保留 3 份)"""
    logger = logging.getLogger("PrintAuditPro")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        handler = RotatingFileHandler(
            ERROR_LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=3, encoding="utf-8"
        )
        formatter = logging.Formatter(
            "%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
        )
        handler.setFormatter(formatter)
        logger.addHandler(handler)
    return logger


logger = setup_logger()


def install_global_exception_hooks():
    """捕获主线程与子线程的未处理异常，全部落盘到 audit_error.log"""
    def handle_exception(exc_type, exc_value, exc_tb):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_tb)
            return
        logger.error("未捕获的主线程异常:\n%s", "".join(traceback.format_exception(exc_type, exc_value, exc_tb)))

    def handle_thread_exception(args):
        logger.error(
            "未捕获的子线程异常 (%s):\n%s",
            args.thread.name if args.thread else "unknown",
            "".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback))
        )

    sys.excepthook = handle_exception
    threading.excepthook = handle_thread_exception


class SingleInstanceLock:
    """Windows 防多开互斥锁，彻底杜绝重复监听和重复写库"""
    def __init__(self):
        self.handle = None
        self.already_running = False

    def acquire(self) -> bool:
        for name in (MUTEX_NAME_GLOBAL, MUTEX_NAME_LOCAL):
            try:
                handle = win32event.CreateMutex(None, False, name)
                last_err = win32api.GetLastError()
                if last_err == winerror.ERROR_ALREADY_EXISTS:
                    if handle:
                        win32api.CloseHandle(handle)
                    self.already_running = True
                    return False
                self.handle = handle
                return True
            except Exception as e:
                logger.warning("尝试创建互斥锁 %s 失败: %s", name, e)
                continue
        return True

    def release(self):
        if self.handle:
            try:
                win32api.CloseHandle(self.handle)
            except Exception:
                pass
            self.handle = None


class DBManager:
    """统一管理 SQLite (WAL 并发模式) 与 MySQL 的连接、建库、写入与查询"""
    def __init__(self, config: dict):
        self.cfg = config

    def _resolve_sqlite_path(self):
        p = self.cfg.get("sqlite_path") or "print_audit.db"
        if not os.path.isabs(p):
            p = os.path.join(APP_DIR, p)
        return p

    def get_conn(self, with_db=True):
        if self.cfg["db_type"] == "sqlite":
            conn = sqlite3.connect(self._resolve_sqlite_path(), timeout=15.0)
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA synchronous=NORMAL;")
            conn.execute("PRAGMA busy_timeout=15000;")
            return conn
        else:
            kwargs = dict(
                host=self.cfg["mysql_host"],
                port=int(self.cfg["mysql_port"]),
                user=self.cfg["mysql_user"],
                password=self.cfg["mysql_pass"],
                charset="utf8mb4",
                connect_timeout=5
            )
            if with_db:
                kwargs["database"] = self.cfg["mysql_db"]
            return pymysql.connect(**kwargs)

    def init_database(self):
        """一键建库建表"""
        if self.cfg["db_type"] == "sqlite":
            conn = self.get_conn()
            try:
                cur = conn.cursor()
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS print_logs (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        print_time TEXT NOT NULL,
                        username TEXT NOT NULL,
                        document_name TEXT,
                        client_pc TEXT,
                        printer_name TEXT,
                        pages INTEGER DEFAULT 0,
                        size_bytes INTEGER DEFAULT 0,
                        job_id TEXT
                    )
                """)
                cur.execute("CREATE INDEX IF NOT EXISTS idx_time ON print_logs(print_time);")
                cur.execute("CREATE INDEX IF NOT EXISTS idx_user ON print_logs(username);")
                conn.commit()
            finally:
                conn.close()
        else:
            db_name = self.cfg["mysql_db"]
            conn = self.get_conn(with_db=False)
            try:
                cur = conn.cursor()
                cur.execute(
                    f"CREATE DATABASE IF NOT EXISTS `{db_name}` "
                    "DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;"
                )
                conn.commit()
            finally:
                conn.close()

            conn = self.get_conn(with_db=True)
            try:
                cur = conn.cursor()
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS print_logs (
                        id BIGINT AUTO_INCREMENT PRIMARY KEY,
                        print_time DATETIME NOT NULL,
                        username VARCHAR(128) NOT NULL,
                        document_name VARCHAR(512),
                        client_pc VARCHAR(128),
                        printer_name VARCHAR(255),
                        pages INT DEFAULT 0,
                        size_bytes BIGINT DEFAULT 0,
                        job_id VARCHAR(64),
                        INDEX idx_time (print_time),
                        INDEX idx_user (username)
                    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
                """)
                conn.commit()
            finally:
                conn.close()

    def insert_log(self, rec: dict):
        """写入日志，内置 2 次重试以抵御数据库瞬时抖动或锁竞争"""
        last_err = None
        for attempt in range(3):
            conn = None
            try:
                conn = self.get_conn()
                cur = conn.cursor()
                placeholder = "?" if self.cfg["db_type"] == "sqlite" else "%s"
                sql = f"""
                    INSERT INTO print_logs
                    (print_time, username, document_name, client_pc, printer_name, pages, size_bytes, job_id)
                    VALUES ({','.join([placeholder]*8)})
                """
                cur.execute(sql, (
                    rec["print_time"], rec["username"], rec["document_name"],
                    rec["client_pc"], rec["printer_name"], rec["pages"],
                    rec["size_bytes"], rec["job_id"]
                ))
                conn.commit()
                return
            except Exception as e:
                last_err = e
                logger.warning("数据库写入失败 (第 %d 次尝试): %s", attempt + 1, e)
                time.sleep(0.5)
            finally:
                if conn:
                    try:
                        conn.close()
                    except Exception:
                        pass
        raise last_err

    def query_logs(self, username="", doc_name="", limit=200):
        conn = self.get_conn()
        try:
            cur = conn.cursor()
            p = "?" if self.cfg["db_type"] == "sqlite" else "%s"
            conditions = []
            params = []

            if username.strip():
                conditions.append(f"username LIKE {p}")
                params.append(f"%{username.strip()}%")
            if doc_name.strip():
                conditions.append(f"document_name LIKE {p}")
                params.append(f"%{doc_name.strip()}%")

            where_clause = f"WHERE {' AND '.join(conditions)}" if conditions else ""
            sql = f"""
                SELECT print_time, username, document_name, client_pc, printer_name, pages
                FROM print_logs {where_clause}
                ORDER BY id DESC LIMIT {int(limit)}
            """
            cur.execute(sql, params)
            return cur.fetchall()
        finally:
            conn.close()


class PrintAuditProApp:
    def __init__(self, root: tk.Tk, silent_mode: bool = False):
        self.root = root
        self.silent_mode = silent_mode
        self.root.title("单位集中打印审计与部署系统 Pro v3.1 (高可用防丢数版)")
        self.root.geometry("1060x680")

        # 捕获 Tkinter UI 回调异常
        self.root.report_callback_exception = self._handle_tk_exception

        self.config = self.load_config()
        self.db = DBManager(self.config)
        self.subscription = None
        self.is_monitoring = False
        self.need_reconnect = False
        self.log_queue = queue.Queue()
        self.tray_icon = None

        try:
            self.db.init_database()
        except Exception as e:
            logger.error("启动时初始化数据库失败: %s", e)

        # 启动时自动配置 Windows 打印日志容量与真实文件名策略（静默执行，防丢数据）
        if self.config.get("auto_config_event_log", True):
            self.configure_event_log_env(silent=True)

        self.build_ui()
        self.refresh_data()
        self.refresh_autostart_status()

        # 拦截关闭按钮 -> 最小化到系统托盘
        self.root.protocol("WM_DELETE_WINDOW", self.hide_to_tray)
        self.root.after(200, self.process_queue)
        # 订阅健康巡检定时器（每 10 秒检查一次是否需要自动重连）
        self.root.after(10000, self.check_subscription_health)

        logger.info(
            "程序已启动 (silent_mode=%s, db_type=%s, log_max_mb=%s)",
            self.silent_mode, self.config["db_type"], self.config.get("event_log_max_mb", 256)
        )

        # 静默启动模式：自动开始监听并隐藏到系统托盘
        if self.silent_mode:
            self.root.after(300, self._enter_silent_mode)
        elif self.config.get("auto_listen_on_start", True):
            self.root.after(300, lambda: self.start_monitoring(silent=True))

    def _handle_tk_exception(self, exc_type, exc_value, exc_tb):
        logger.error("Tkinter 界面异常:\n%s", "".join(traceback.format_exception(exc_type, exc_value, exc_tb)))

    def _enter_silent_mode(self):
        self.start_monitoring(silent=True)
        self.hide_to_tray()

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    return {**DEFAULT_CONFIG, **data}
            except Exception as e:
                logger.warning("读取配置文件失败，使用默认配置: %s", e)
        return DEFAULT_CONFIG.copy()

    def save_config(self):
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(self.config, f, indent=2, ensure_ascii=False)

    # ================= UI 构建 =================
    def build_ui(self):
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        self.tab_monitor = ttk.Frame(notebook)
        self.tab_deploy = ttk.Frame(notebook)
        self.tab_db = ttk.Frame(notebook)

        notebook.add(self.tab_monitor, text=" 📊 实时监控与数据查询 ")
        notebook.add(self.tab_deploy, text=" 🚀 一键部署与保活 ")
        notebook.add(self.tab_db, text=" 🗄️ 数据库对接配置 ")

        self.build_monitor_tab()
        self.build_deploy_tab()
        self.build_db_tab()

    def build_monitor_tab(self):
        ctrl_frame = ttk.Frame(self.tab_monitor, padding=8)
        ctrl_frame.pack(fill=tk.X)

        self.btn_toggle = ttk.Button(ctrl_frame, text="▶ 开始监听", command=self.toggle_monitoring, width=11)
        self.btn_toggle.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Label(ctrl_frame, text="域用户:").pack(side=tk.LEFT)
        self.ent_user = ttk.Entry(ctrl_frame, width=13)
        self.ent_user.pack(side=tk.LEFT, padx=(2, 6))

        ttk.Label(ctrl_frame, text="文件名:").pack(side=tk.LEFT)
        self.ent_doc = ttk.Entry(ctrl_frame, width=16)
        self.ent_doc.pack(side=tk.LEFT, padx=(2, 6))

        ttk.Button(ctrl_frame, text="🔍 查询", command=self.refresh_data, width=8).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(ctrl_frame, text="导出 CSV", command=self.export_csv, width=9).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(ctrl_frame, text="📄 运行日志", command=self.open_error_log, width=10).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(ctrl_frame, text="最小化到托盘", command=self.hide_to_tray, width=12).pack(side=tk.LEFT)

        self.status_var = tk.StringVar(value="状态：未监听")
        self.lbl_status = ttk.Label(ctrl_frame, textvariable=self.status_var, foreground="gray")
        self.lbl_status.pack(side=tk.RIGHT)

        table_frame = ttk.Frame(self.tab_monitor, padding=(8, 0, 8, 8))
        table_frame.pack(fill=tk.BOTH, expand=True)

        cols = ("print_time", "username", "document_name", "client_pc", "printer_name", "pages")
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings")
        headers = {
            "print_time": ("打印时间", 145),
            "username": ("域控用户名", 120),
            "document_name": ("打印文件名", 290),
            "client_pc": ("客户端主机", 120),
            "printer_name": ("打印机名称", 180),
            "pages": ("页数", 60),
        }
        for c, (txt, w) in headers.items():
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=w, anchor=tk.CENTER if c in ("print_time", "pages") else tk.W)

        sy = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        sx = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

    def build_deploy_tab(self):
        frame = ttk.Frame(self.tab_deploy, padding=15)
        frame.pack(fill=tk.BOTH, expand=True)

        # 区域 1：系统日志存储量与审计环境自动配置
        lf1 = ttk.LabelFrame(frame, text="1. 系统打印日志存储量与审计环境（打开软件自动配置，防丢数据）", padding=10)
        lf1.pack(fill=tk.X, pady=(0, 10))

        row1 = ttk.Frame(lf1)
        row1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row1, text="Windows 打印日志最大容量：").pack(side=tk.LEFT)
        self.log_size_var = tk.StringVar(value=str(self.config.get("event_log_max_mb", 256)))
        size_combo = ttk.Combobox(
            row1, textvariable=self.log_size_var,
            values=["100", "256", "512", "1024"], width=8, state="readonly"
        )
        size_combo.pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(row1, text="MB（推荐 256MB 或 512MB）").pack(side=tk.LEFT, padx=(0, 14))

        ttk.Button(row1, text="⚡ 立即应用并保存", command=self.apply_event_log_config, width=18).pack(side=tk.LEFT)

        self.auto_config_log_var = tk.BooleanVar(value=self.config.get("auto_config_event_log", True))
        ttk.Checkbutton(
            lf1,
            text="每次打开软件时自动启用 PrintService/Operational 日志、自动扩容至上述容量并开启真实文件名记录",
            variable=self.auto_config_log_var,
            command=self.save_auto_config_log_option
        ).pack(anchor=tk.W)

        # 区域 2：开机自启 + 进程保活看门狗
        lf_auto = ttk.LabelFrame(frame, text="2. 开机自启与防死机进程保活看门狗（最高权限，自动绕过 UAC）", padding=10)
        lf_auto.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(
            lf_auto,
            text="开启后将注册双计划任务：① 登录系统自动静默托盘监听；② 看门狗每 5 分钟巡检一次，若程序崩溃或被误关则自动拉起（配合互斥锁绝不多开）。",
            foreground="#444444"
        ).pack(anchor=tk.W, pady=(0, 6))

        auto_bar = ttk.Frame(lf_auto)
        auto_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(auto_bar, text="🛡️ 开启开机自启 + 5分钟保活看门狗", command=self.enable_autostart_and_watchdog, width=34).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(auto_bar, text="❌ 移除自启与看门狗", command=self.disable_autostart_and_watchdog, width=18).pack(side=tk.LEFT, padx=(0, 15))

        self.autostart_status_var = tk.StringVar(value="当前状态：检测中...")
        self.lbl_autostart = ttk.Label(auto_bar, textvariable=self.autostart_status_var, foreground="gray")
        self.lbl_autostart.pack(side=tk.LEFT)

        self.auto_listen_var = tk.BooleanVar(value=self.config.get("auto_listen_on_start", True))
        ttk.Checkbutton(
            lf_auto,
            text="手动打开程序时也自动开始监听",
            variable=self.auto_listen_var,
            command=self.save_auto_listen_option
        ).pack(anchor=tk.W)

        # 区域 3：本地打印机管理与一键共享
        lf2 = ttk.LabelFrame(frame, text="3. 本地已安装打印机管理与一键共享", padding=10)
        lf2.pack(fill=tk.BOTH, expand=True)

        btn_bar = ttk.Frame(lf2)
        btn_bar.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(btn_bar, text="🔄 刷新打印机列表", command=self.load_printers, width=18).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(btn_bar, text="🌐 一键共享所有物理打印机", command=self.one_click_share_printers, width=24).pack(side=tk.LEFT)

        self.printer_tree = ttk.Treeview(lf2, columns=("name", "shared", "share_name", "port"), show="headings", height=6)
        for c, txt, w in [("name", "打印机名称", 260), ("shared", "是否已共享", 100), ("share_name", "共享名", 220), ("port", "端口/IP", 180)]:
            self.printer_tree.heading(c, text=txt)
            self.printer_tree.column(c, width=w, anchor=tk.W)
        self.printer_tree.pack(fill=tk.BOTH, expand=True)

    def build_db_tab(self):
        frame = ttk.Frame(self.tab_db, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        self.db_type_var = tk.StringVar(value=self.config["db_type"])
        type_frame = ttk.Frame(frame)
        type_frame.grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 12))
        ttk.Label(type_frame, text="数据库类型：").pack(side=tk.LEFT)
        ttk.Radiobutton(type_frame, text="本地 SQLite（内置免安装，已开启 WAL 并发防锁）", variable=self.db_type_var, value="sqlite").pack(side=tk.LEFT, padx=10)
        ttk.Radiobutton(type_frame, text="远程 MySQL（用于外部系统对接）", variable=self.db_type_var, value="mysql").pack(side=tk.LEFT, padx=10)

        fields = [
            ("MySQL 主机 IP：", "mysql_host"),
            ("MySQL 端口：", "mysql_port"),
            ("数据库用户名：", "mysql_user"),
            ("数据库密码：", "mysql_pass"),
            ("目标数据库名：", "mysql_db"),
        ]
        self.db_entries = {}
        for idx, (label, key) in enumerate(fields, start=1):
            ttk.Label(frame, text=label).grid(row=idx, column=0, sticky=tk.E, pady=6, padx=(0, 10))
            ent = ttk.Entry(frame, width=32, show="*" if key == "mysql_pass" else "")
            ent.insert(0, str(self.config[key]))
            ent.grid(row=idx, column=1, sticky=tk.W, pady=6)
            self.db_entries[key] = ent

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=7, column=0, columnspan=2, sticky=tk.W, pady=15)
        ttk.Button(btn_frame, text="🔌 测试连接", command=self.test_db_conn, width=14).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(btn_frame, text="🛠️ 一键建库建表并保存", command=self.init_and_save_db, width=22).pack(side=tk.LEFT)

        tip = (
            "说明：\n"
            "• 本地 SQLite 数据文件自动保存在程序同级目录下的 print_audit.db，已开启 WAL 模式防高并发锁表。\n"
            "• 程序异常及重连记录保存在同级目录的 audit_error.log（单文件最大 5MB，自动轮转）。\n"
            "• 若对接 MySQL，请确保账号拥有目标库的 CREATE、SELECT、INSERT 权限。"
        )
        ttk.Label(frame, text=tip, foreground="#555555").grid(row=8, column=0, columnspan=2, sticky=tk.W, pady=(10, 0))

    # ================= 系统日志存储量自动配置 =================
    def save_auto_config_log_option(self):
        self.config["auto_config_event_log"] = self.auto_config_log_var.get()
        self.save_config()

    def configure_event_log_env(self, silent: bool = True) -> bool:
        """启用 PrintService/Operational 日志、设置循环覆盖与大容量上限，并开启真实文件名策略"""
        try:
            max_mb = int(self.config.get("event_log_max_mb", 256))
            if max_mb < 64:
                max_mb = 64
            max_bytes = max_mb * 1024 * 1024  # 严格为 64KB 整数倍

            # /e:true 启用日志；/ms: 设置最大容量；/rt:false 满后循环覆盖不中断记录
            subprocess.run(
                ["wevtutil", "sl", LOG_CHANNEL, "/e:true", f"/ms:{max_bytes}", "/rt:false"],
                check=True, capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW
            )
            reg_path = r"SOFTWARE\Policies\Microsoft\Windows NT\Printers"
            key = winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, reg_path, 0, winreg.KEY_SET_VALUE)
            winreg.SetValueEx(key, "ShowJobTitleInEventLogs", 0, winreg.REG_DWORD, 1)
            winreg.CloseKey(key)

            logger.info("系统打印日志环境已自动配置完成 (容量=%dMB, 真实文件名策略=已开启)", max_mb)
            if not silent:
                messagebox.showinfo(
                    "配置成功",
                    f"已完成系统日志配置并保存：\n"
                    f"1. PrintService/Operational 日志已启用\n"
                    f"2. 日志存储上限已设为 {max_mb} MB（循环覆盖不中断）\n"
                    f"3. 已开启记录真实打印文件名策略"
                )
            return True
        except Exception as e:
            logger.error("自动配置系统打印日志环境失败: %s", e)
            if not silent:
                messagebox.showerror("配置失败", f"请确认已【以管理员身份运行】本程序。\n\n详情：{e}")
            return False

    def apply_event_log_config(self):
        try:
            self.config["event_log_max_mb"] = int(self.log_size_var.get())
            self.config["auto_config_event_log"] = self.auto_config_log_var.get()
            self.save_config()
        except Exception as e:
            messagebox.showerror("参数错误", f"日志容量设置无效：{e}")
            return
        self.configure_event_log_env(silent=False)

    # ================= 开机自启 + 进程保活看门狗 =================
    def save_auto_listen_option(self):
        self.config["auto_listen_on_start"] = self.auto_listen_var.get()
        self.save_config()

    def _task_exists(self, task_name: str) -> bool:
        try:
            res = subprocess.run(
                ["schtasks", "/Query", "/TN", task_name],
                capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW
            )
            return res.returncode == 0
        except Exception:
            return False

    def refresh_autostart_status(self):
        has_auto = self._task_exists(TASK_AUTOSTART)
        has_dog = self._task_exists(TASK_WATCHDOG)
        if has_auto and has_dog:
            self.autostart_status_var.set("当前状态：已开启（开机自启 + 5分钟保活看门狗运行中）")
            self.lbl_autostart.config(foreground="green")
        elif has_auto or has_dog:
            self.autostart_status_var.set("当前状态：部分开启（建议重新点击开启补全）")
            self.lbl_autostart.config(foreground="orange")
        else:
            self.autostart_status_var.set("当前状态：未开启")
            self.lbl_autostart.config(foreground="gray")

    def enable_autostart_and_watchdog(self):
        if getattr(sys, "frozen", False):
            tr_cmd = f'"{APP_EXEC}" --silent'
        else:
            tr_cmd = f'"{sys.executable}" "{APP_EXEC}" --silent'

        cmd_autostart = [
            "schtasks", "/Create",
            "/TN", TASK_AUTOSTART,
            "/TR", tr_cmd,
            "/SC", "ONLOGON",
            "/RL", "HIGHEST",
            "/F"
        ]
        cmd_watchdog = [
            "schtasks", "/Create",
            "/TN", TASK_WATCHDOG,
            "/TR", tr_cmd,
            "/SC", "MINUTE",
            "/MO", "5",
            "/RL", "HIGHEST",
            "/F"
        ]
        try:
            subprocess.run(cmd_autostart, check=True, capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW)
            subprocess.run(cmd_watchdog, check=True, capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW)
            logger.info("已成功创建开机自启与 5 分钟保活看门狗计划任务")
            self.refresh_autostart_status()
            messagebox.showinfo(
                "保活设置成功",
                "已完成双保险配置：\n"
                "1. 开机自启：服务器重启登录桌面后自动静默托盘监听。\n"
                "2. 保活看门狗：每 5 分钟巡检一次，若程序崩溃或被误关将自动重新拉起（内置互斥锁，程序正常运行时不会重复打开）。"
            )
        except Exception as e:
            logger.error("创建自启/看门狗任务失败: %s", e)
            messagebox.showerror("设置失败", f"创建计划任务失败，请确认已【以管理员身份运行】本程序。\n\n详情：{e}")

    def disable_autostart_and_watchdog(self):
        removed = []
        for task in (TASK_AUTOSTART, TASK_WATCHDOG):
            try:
                res = subprocess.run(
                    ["schtasks", "/Delete", "/TN", task, "/F"],
                    capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW
                )
                if res.returncode == 0:
                    removed.append(task)
            except Exception:
                pass
        self.refresh_autostart_status()
        logger.info("已移除计划任务: %s", removed)
        if removed:
            messagebox.showinfo("已移除", "已取消开机自启及 5 分钟保活看门狗任务。")
        else:
            messagebox.showinfo("提示", "当前未检测到已注册的自启或看门狗任务。")

    # ================= 核心业务逻辑 =================
    def open_error_log(self):
        if not os.path.exists(ERROR_LOG_FILE):
            with open(ERROR_LOG_FILE, "w", encoding="utf-8") as f:
                f.write("")
        try:
            os.startfile(ERROR_LOG_FILE)
        except Exception as e:
            messagebox.showerror("打开失败", f"无法打开日志文件 {ERROR_LOG_FILE}：\n{e}")

    def load_printers(self):
        for item in self.printer_tree.get_children():
            self.printer_tree.delete(item)
        cmd = "Get-Printer | Select-Object Name,Shared,ShareName,PortName | ConvertTo-Json -Compress"
        try:
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command", cmd],
                capture_output=True, text=True, encoding="utf-8", errors="ignore",
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            if not res.stdout.strip():
                return
            data = json.loads(res.stdout)
            if isinstance(data, dict):
                data = [data]
            for p in data:
                self.printer_tree.insert("", tk.END, values=(
                    p.get("Name", ""),
                    "已共享" if p.get("Shared") else "未共享",
                    p.get("ShareName") or "-",
                    p.get("PortName", "")
                ))
        except Exception as e:
            logger.error("读取打印机列表失败: %s", e)
            messagebox.showerror("读取失败", f"获取打印机列表失败：{e}")

    def one_click_share_printers(self):
        ps_script = (
            "Get-Printer | Where-Object { $_.Name -notmatch 'Microsoft|OneNote|Fax|PDF|XPS' } | "
            "ForEach-Object { Set-Printer -Name $_.Name -Shared $true -ShareName $_.Name }"
        )
        try:
            subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps_script],
                check=True, capture_output=True, text=True,
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            self.load_printers()
            logger.info("已执行一键共享物理打印机")
            messagebox.showinfo("共享完成", "已为所有物理打印机一键开启共享（已自动跳过虚拟打印机）。")
        except Exception as e:
            logger.error("一键共享物理打印机失败: %s", e)
            messagebox.showerror("操作失败", f"一键共享失败，请确认已以管理员身份运行。\n\n详情：{e}")

    def _collect_db_cfg(self):
        cfg = self.config.copy()
        cfg["db_type"] = self.db_type_var.get()
        for k, ent in self.db_entries.items():
            cfg[k] = int(ent.get().strip()) if k == "mysql_port" else ent.get().strip()
        return cfg

    def test_db_conn(self):
        cfg = self._collect_db_cfg()
        try:
            conn = DBManager(cfg).get_conn(with_db=False)
            conn.close()
            messagebox.showinfo("连接成功", f"成功连接到 {cfg['db_type'].upper()} 数据库服务器！")
        except Exception as e:
            logger.error("数据库连接测试失败: %s", e)
            messagebox.showerror("连接失败", f"无法连接数据库：\n{e}")

    def init_and_save_db(self):
        cfg = self._collect_db_cfg()
        try:
            mgr = DBManager(cfg)
            mgr.init_database()
            self.config = cfg
            self.db = mgr
            self.save_config()
            self.refresh_data()
            logger.info("数据库配置已保存并初始化成功: %s", cfg["db_type"])
            messagebox.showinfo("成功", "数据库与数据表已初始化完成，配置已保存生效！")
        except Exception as e:
            logger.error("数据库建库建表失败: %s", e)
            messagebox.showerror("初始化失败", f"建库建表失败，请检查账号权限：\n{e}")

    # ================= 事件监听、自动重连与数据刷新 =================
    def parse_event_307(self, xml_str: str) -> dict:
        root = ET.fromstring(xml_str)
        time_node = root.find(".//{*}TimeCreated")
        utc_str = time_node.attrib.get("SystemTime", "") if time_node is not None else ""
        try:
            dt_utc = datetime.fromisoformat(utc_str[:26].replace("Z", "")).replace(tzinfo=timezone.utc)
            print_time = dt_utc.astimezone(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            print_time = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")

        def get_param(tag, default=""):
            node = root.find(f".//{{*}}{tag}")
            return node.text.strip() if (node is not None and node.text) else default

        return {
            "job_id": get_param("Param1"),
            "document_name": get_param("Param2", "未知文档"),
            "username": get_param("Param3", "未知用户"),
            "client_pc": get_param("Param4", "").lstrip("\\"),
            "printer_name": get_param("Param5"),
            "size_bytes": int(get_param("Param7", "0") or 0),
            "pages": int(get_param("Param8", "0") or 0),
            "print_time": print_time,
        }

    def event_callback(self, action, context, event):
        if action == win32evtlog.EvtSubscribeActionError:
            logger.error("事件订阅收到异常信号 (错误码: %s)，标记自动重连", event)
            self.need_reconnect = True
            return

        if action == win32evtlog.EvtSubscribeActionDeliver:
            try:
                xml_content = win32evtlog.EvtRender(event, win32evtlog.EvtRenderEventXml)
                rec = self.parse_event_307(xml_content)
                self.db.insert_log(rec)
                self.log_queue.put(rec)
            except Exception as e:
                logger.error("处理或写入打印事件失败: %s", e)

    def check_subscription_health(self):
        """定期检查订阅健康状态，若底层日志服务重启导致断开则自动重建订阅"""
        if self.is_monitoring and self.need_reconnect:
            logger.warning("正在尝试自动重新连接 Windows 事件订阅...")
            self.status_var.set("状态：订阅断开，正在自动重连...")
            self.lbl_status.config(foreground="orange")
            try:
                if self.subscription:
                    try:
                        win32evtlog.EvtClose(self.subscription)
                    except Exception:
                        pass
                    self.subscription = None

                self.subscription = win32evtlog.EvtSubscribe(
                    LOG_CHANNEL, win32evtlog.EvtSubscribeToFutureEvents,
                    None, self.event_callback, None, XPATH_QUERY
                )
                self.need_reconnect = False
                self.status_var.set(f"状态：正在监听 ({self.config['db_type'].upper()})")
                self.lbl_status.config(foreground="green")
                logger.info("Windows 事件订阅自动重连成功")
            except Exception as e:
                logger.error("自动重连事件订阅失败，10秒后继续重试: %s", e)
        self.root.after(10000, self.check_subscription_health)

    def process_queue(self):
        while not self.log_queue.empty():
            rec = self.log_queue.get_nowait()
            self.tree.insert("", 0, values=(
                rec["print_time"], rec["username"], rec["document_name"],
                rec["client_pc"], rec["printer_name"], rec["pages"]
            ))
        self.root.after(200, self.process_queue)

    def start_monitoring(self, silent=False):
        if self.is_monitoring and not self.need_reconnect:
            return
        try:
            self.subscription = win32evtlog.EvtSubscribe(
                LOG_CHANNEL, win32evtlog.EvtSubscribeToFutureEvents,
                None, self.event_callback, None, XPATH_QUERY
            )
            self.is_monitoring = True
            self.need_reconnect = False
            self.btn_toggle.config(text="⏹ 停止监听")
            self.status_var.set(f"状态：正在监听 ({self.config['db_type'].upper()})")
            self.lbl_status.config(foreground="green")
            logger.info("已开始监听 Event ID 307")
        except Exception as e:
            self.is_monitoring = True  # 允许健康巡检后续自动重试
            self.need_reconnect = True
            self.status_var.set("状态：监听异常（等待重连）")
            self.lbl_status.config(foreground="red")
            logger.error("启动监听失败: %s", e)
            if not silent:
                messagebox.showerror("启动失败", f"请确认已以管理员身份运行，并在【一键部署与保活】页应用日志配置。\n\n详情：{e}")

    def stop_monitoring(self):
        self.is_monitoring = False
        self.need_reconnect = False
        if self.subscription:
            try:
                win32evtlog.EvtClose(self.subscription)
            except Exception:
                pass
            self.subscription = None
        self.btn_toggle.config(text="▶ 开始监听")
        self.status_var.set("状态：已停止")
        self.lbl_status.config(foreground="gray")
        logger.info("已手动停止监听")

    def toggle_monitoring(self):
        if not self.is_monitoring:
            self.start_monitoring(silent=False)
        else:
            self.stop_monitoring()

    def refresh_data(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        try:
            rows = self.db.query_logs(self.ent_user.get(), self.ent_doc.get())
            for r in rows:
                self.tree.insert("", tk.END, values=tuple(str(x) for x in r))
        except Exception as e:
            logger.error("查询数据失败: %s", e)
            self.status_var.set(f"查询失败: {e}")

    def export_csv(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
            initialfile=f"打印审计记录_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not path:
            return
        try:
            rows = self.db.query_logs(self.ent_user.get(), self.ent_doc.get(), limit=50000)
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["打印时间", "域控用户名", "打印文件名", "客户端主机", "打印机名称", "页数"])
                writer.writerows(rows)
            messagebox.showinfo("导出成功", f"已导出 {len(rows)} 条记录。")
        except Exception as e:
            logger.error("导出 CSV 失败: %s", e)
            messagebox.showerror("导出失败", f"导出失败：\n{e}")

    # ================= 系统托盘逻辑 =================
    def _create_tray_image(self):
        img = Image.new("RGB", (64, 64), color=(30, 110, 210))
        d = ImageDraw.Draw(img)
        d.rectangle([16, 12, 48, 26], fill="white")
        d.rectangle([10, 24, 54, 44], fill="white")
        d.rectangle([18, 36, 46, 54], fill=(220, 235, 255))
        return img

    def hide_to_tray(self):
        self.root.withdraw()
        if self.tray_icon is None:
            menu = pystray.Menu(
                pystray.MenuItem("显示主窗口", self.show_from_tray, default=True),
                pystray.MenuItem("查看运行日志", lambda icon, item: self.root.after(0, self.open_error_log)),
                pystray.MenuItem("彻底退出", self.quit_app)
            )
            self.tray_icon = pystray.Icon("PrintAudit", self._create_tray_image(), "打印审计监控Pro v3.1(运行中)", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()

    def show_from_tray(self, icon=None, item=None):
        self.root.after(0, self.root.deiconify)

    def quit_app(self, icon=None, item=None):
        logger.info("用户手动彻底退出程序")
        if self.tray_icon:
            self.tray_icon.stop()
        self.stop_monitoring()
        self.root.after(0, self.root.destroy)


if __name__ == "__main__":
    install_global_exception_hooks()
    is_silent = "--silent" in sys.argv

    # 1. 防多开互斥锁校验
    instance_lock = SingleInstanceLock()
    if not instance_lock.acquire():
        if not is_silent:
            tmp_root = tk.Tk()
            tmp_root.withdraw()
            messagebox.showinfo("程序已在运行", "打印审计监控Pro 已在后台运行中，请检查右下角系统托盘图标。")
            tmp_root.destroy()
        sys.exit(0)

    try:
        root = tk.Tk()
        if is_silent:
            root.withdraw()
        app = PrintAuditProApp(root, silent_mode=is_silent)
        root.mainloop()
    finally:
        instance_lock.release()
