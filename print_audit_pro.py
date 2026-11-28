import csv
import json
import os
import queue
import sqlite3
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import winreg
import xml.etree.ElementTree as ET
from datetime import datetime, timezone, timedelta

import pymysql
import pystray
from PIL import Image, ImageDraw
import win32evtlog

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
TASK_NAME = "PrintAuditPro_AutoStart"
LOCAL_TZ = timezone(timedelta(hours=8))

DEFAULT_CONFIG = {
    "db_type": "sqlite",  # sqlite 或 mysql
    "sqlite_path": os.path.join(APP_DIR, "print_audit.db"),
    "mysql_host": "127.0.0.1",
    "mysql_port": 3306,
    "mysql_user": "root",
    "mysql_pass": "",
    "mysql_db": "print_audit",
    "auto_listen_on_start": True
}
# ============================================


class DBManager:
    """统一管理 SQLite 与 MySQL 的连接、建库、写入与查询"""
    def __init__(self, config: dict):
        self.cfg = config

    def _resolve_sqlite_path(self):
        p = self.cfg.get("sqlite_path") or "print_audit.db"
        if not os.path.isabs(p):
            p = os.path.join(APP_DIR, p)
        return p

    def get_conn(self, with_db=True):
        if self.cfg["db_type"] == "sqlite":
            return sqlite3.connect(self._resolve_sqlite_path())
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
            conn.commit()
            conn.close()
        else:
            db_name = self.cfg["mysql_db"]
            conn = self.get_conn(with_db=False)
            cur = conn.cursor()
            cur.execute(
                f"CREATE DATABASE IF NOT EXISTS `{db_name}` "
                "DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;"
            )
            conn.commit()
            conn.close()

            conn = self.get_conn(with_db=True)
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
            conn.close()

    def insert_log(self, rec: dict):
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
        conn.close()

    def query_logs(self, username="", doc_name="", limit=200):
        conn = self.get_conn()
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
        rows = cur.fetchall()
        conn.close()
        return rows


class PrintAuditProApp:
    def __init__(self, root: tk.Tk, silent_mode: bool = False):
        self.root = root
        self.silent_mode = silent_mode
        self.root.title("单位集中打印审计与部署系统 Pro v2")
        self.root.geometry("1040x650")

        self.config = self.load_config()
        self.db = DBManager(self.config)
        self.subscription = None
        self.is_monitoring = False
        self.log_queue = queue.Queue()
        self.tray_icon = None

        try:
            self.db.init_database()
        except Exception:
            pass

        self.build_ui()
        self.refresh_data()
        self.refresh_autostart_status()

        # 拦截关闭按钮 -> 最小化到系统托盘
        self.root.protocol("WM_DELETE_WINDOW", self.hide_to_tray)
        self.root.after(200, self.process_queue)

        # 静默启动模式：自动开始监听并隐藏到系统托盘
        if self.silent_mode:
            self.root.after(300, self._enter_silent_mode)
        elif self.config.get("auto_listen_on_start", True):
            self.root.after(300, lambda: self.start_monitoring(silent=True))

    def _enter_silent_mode(self):
        self.start_monitoring(silent=True)
        self.hide_to_tray()

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    return {**DEFAULT_CONFIG, **data}
            except Exception:
                pass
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
        notebook.add(self.tab_deploy, text=" 🚀 一键部署与共享 ")
        notebook.add(self.tab_db, text=" 🗄️ 数据库对接配置 ")

        self.build_monitor_tab()
        self.build_deploy_tab()
        self.build_db_tab()

    def build_monitor_tab(self):
        ctrl_frame = ttk.Frame(self.tab_monitor, padding=8)
        ctrl_frame.pack(fill=tk.X)

        self.btn_toggle = ttk.Button(ctrl_frame, text="▶ 开始监听", command=self.toggle_monitoring, width=12)
        self.btn_toggle.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(ctrl_frame, text="域用户:").pack(side=tk.LEFT)
        self.ent_user = ttk.Entry(ctrl_frame, width=14)
        self.ent_user.pack(side=tk.LEFT, padx=(2, 8))

        ttk.Label(ctrl_frame, text="文件名:").pack(side=tk.LEFT)
        self.ent_doc = ttk.Entry(ctrl_frame, width=18)
        self.ent_doc.pack(side=tk.LEFT, padx=(2, 8))

        ttk.Button(ctrl_frame, text="🔍 查询", command=self.refresh_data, width=8).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(ctrl_frame, text="导出 CSV", command=self.export_csv, width=10).pack(side=tk.LEFT, padx=(0, 6))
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

        # 区域 1：一键环境初始化
        lf1 = ttk.LabelFrame(frame, text="1. 打印服务器审计环境一键部署（需管理员权限）", padding=10)
        lf1.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(
            lf1,
            text="自动执行：① 开启 PrintService/Operational 事件日志并扩容至 100MB；② 写入注册表策略允许记录真实打印文件名。"
        ).pack(anchor=tk.W, pady=(0, 6))
        ttk.Button(lf1, text="⚡ 一键部署审计环境", command=self.one_click_deploy_env, width=22).pack(anchor=tk.W)

        # 区域 2：开机自启与静默监听
        lf_auto = ttk.LabelFrame(frame, text="2. 开机自启与自动静默监听（基于系统计划任务，自动绕过 UAC 拦截）", padding=10)
        lf_auto.pack(fill=tk.X, pady=(0, 10))

        auto_bar = ttk.Frame(lf_auto)
        auto_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(auto_bar, text="✅ 开启开机自启（静默托盘监听）", command=self.enable_autostart, width=30).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(auto_bar, text="❌ 取消开机自启", command=self.disable_autostart, width=16).pack(side=tk.LEFT, padx=(0, 15))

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

        self.printer_tree = ttk.Treeview(lf2, columns=("name", "shared", "share_name", "port"), show="headings", height=7)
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
        ttk.Radiobutton(type_frame, text="本地 SQLite（内置免安装，默认推荐）", variable=self.db_type_var, value="sqlite").pack(side=tk.LEFT, padx=10)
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
            "• 本地 SQLite 数据文件自动保存在程序同级目录下的 print_audit.db，无需安装任何数据库。\n"
            "• 若对接 MySQL，请确保所填账号拥有目标库的 CREATE、SELECT、INSERT 权限。\n"
            "• MySQL 授权示例：GRANT ALL PRIVILEGES ON print_audit.* TO 'audit_user'@'%' IDENTIFIED BY '你的密码'; FLUSH PRIVILEGES;"
        )
        ttk.Label(frame, text=tip, foreground="#555555").grid(row=8, column=0, columnspan=2, sticky=tk.W, pady=(10, 0))

    # ================= 开机自启（计划任务） =================
    def save_auto_listen_option(self):
        self.config["auto_listen_on_start"] = self.auto_listen_var.get()
        self.save_config()

    def refresh_autostart_status(self):
        try:
            res = subprocess.run(
                ["schtasks", "/Query", "/TN", TASK_NAME],
                capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW
            )
            if res.returncode == 0:
                self.autostart_status_var.set("当前状态：已开启（登录系统自动静默托盘监听）")
                self.lbl_autostart.config(foreground="green")
            else:
                self.autostart_status_var.set("当前状态：未开启")
                self.lbl_autostart.config(foreground="gray")
        except Exception:
            self.autostart_status_var.set("当前状态：未知")

    def enable_autostart(self):
        if getattr(sys, "frozen", False):
            tr_cmd = f'"{APP_EXEC}" --silent'
        else:
            tr_cmd = f'"{sys.executable}" "{APP_EXEC}" --silent'

        cmd = [
            "schtasks", "/Create",
            "/TN", TASK_NAME,
            "/TR", tr_cmd,
            "/SC", "ONLOGON",
            "/RL", "HIGHEST",
            "/F"
        ]
        try:
            subprocess.run(
                cmd, check=True, capture_output=True, text=True,
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            self.refresh_autostart_status()
            messagebox.showinfo(
                "设置成功",
                "已开启开机自启！\n\n下次服务器重启并登录桌面后，程序将以管理员权限自动启动、自动开启监听并静默隐藏到右下角系统托盘。"
            )
        except Exception as e:
            messagebox.showerror("设置失败", f"创建计划任务失败，请确认已【以管理员身份运行】本程序。\n\n详情：{e}")

    def disable_autostart(self):
        try:
            subprocess.run(
                ["schtasks", "/Delete", "/TN", TASK_NAME, "/F"],
                check=True, capture_output=True, text=True,
                creationflags=subprocess.CREATE_NO_WINDOW
            )
            self.refresh_autostart_status()
            messagebox.showinfo("已取消", "已移除开机自启计划任务。")
        except Exception as e:
            self.refresh_autostart_status()
            messagebox.showwarning("提示", f"未检测到开机自启任务或删除失败：\n{e}")

    # ================= 核心业务逻辑 =================
    def one_click_deploy_env(self):
        try:
            subprocess.run(
                ["wevtutil", "sl", LOG_CHANNEL, "/e:true", "/ms:104857600"],
                check=True, capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW
            )
            reg_path = r"SOFTWARE\Policies\Microsoft\Windows NT\Printers"
            key = winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, reg_path, 0, winreg.KEY_SET_VALUE)
            winreg.SetValueEx(key, "ShowJobTitleInEventLogs", 0, winreg.REG_DWORD, 1)
            winreg.CloseKey(key)

            messagebox.showinfo(
                "部署成功",
                "已完成：\n1. PrintService/Operational 日志已启用（容量 100MB）\n2. 已开启记录真实打印文件名策略"
            )
        except Exception as e:
            messagebox.showerror("部署失败", f"请确认已【以管理员身份运行】本程序。\n\n详情：{e}")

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
            messagebox.showinfo("共享完成", "已为所有物理打印机一键开启共享（已自动跳过虚拟打印机）。")
        except Exception as e:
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
            messagebox.showinfo("成功", "数据库与数据表已初始化完成，配置已保存生效！")
        except Exception as e:
            messagebox.showerror("初始化失败", f"建库建表失败，请检查账号权限：\n{e}")

    # ================= 事件监听与数据刷新 =================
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
        if action == win32evtlog.EvtSubscribeActionDeliver:
            try:
                xml_content = win32evtlog.EvtRender(event, win32evtlog.EvtRenderEventXml)
                rec = self.parse_event_307(xml_content)
                self.db.insert_log(rec)
                self.log_queue.put(rec)
            except Exception as e:
                print(f"[写入异常] {e}")

    def process_queue(self):
        while not self.log_queue.empty():
            rec = self.log_queue.get_nowait()
            self.tree.insert("", 0, values=(
                rec["print_time"], rec["username"], rec["document_name"],
                rec["client_pc"], rec["printer_name"], rec["pages"]
            ))
        self.root.after(200, self.process_queue)

    def start_monitoring(self, silent=False):
        if self.is_monitoring:
            return
        try:
            self.subscription = win32evtlog.EvtSubscribe(
                LOG_CHANNEL, win32evtlog.EvtSubscribeToFutureEvents,
                None, self.event_callback, None, XPATH_QUERY
            )
            self.is_monitoring = True
            self.btn_toggle.config(text="⏹ 停止监听")
            self.status_var.set(f"状态：正在监听 ({self.config['db_type'].upper()})")
            self.lbl_status.config(foreground="green")
        except Exception as e:
            self.status_var.set("状态：未监听（请先一键部署审计环境）")
            self.lbl_status.config(foreground="red")
            if not silent:
                messagebox.showerror("启动失败", f"请先在【一键部署与共享】页点击一键部署环境。\n\n详情：{e}")

    def stop_monitoring(self):
        if self.subscription:
            try:
                win32evtlog.EvtClose(self.subscription)
            except Exception:
                pass
            self.subscription = None
        self.is_monitoring = False
        self.btn_toggle.config(text="▶ 开始监听")
        self.status_var.set("状态：已停止")
        self.lbl_status.config(foreground="gray")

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
            self.status_var.set(f"查询失败: {e}")

    def export_csv(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
            initialfile=f"打印审计记录_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not path:
            return
        rows = self.db.query_logs(self.ent_user.get(), self.ent_doc.get(), limit=50000)
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["打印时间", "域控用户名", "打印文件名", "客户端主机", "打印机名称", "页数"])
            writer.writerows(rows)
        messagebox.showinfo("导出成功", f"已导出 {len(rows)} 条记录。")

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
                pystray.MenuItem("彻底退出", self.quit_app)
            )
            self.tray_icon = pystray.Icon("PrintAudit", self._create_tray_image(), "打印审计监控Pro(运行中)", menu)
            threading.Thread(target=self.tray_icon.run, daemon=True).start()

    def show_from_tray(self, icon=None, item=None):
        self.root.after(0, self.root.deiconify)

    def quit_app(self, icon=None, item=None):
        if self.tray_icon:
            self.tray_icon.stop()
        self.stop_monitoring()
        self.root.after(0, self.root.destroy)


if __name__ == "__main__":
    is_silent = "--silent" in sys.argv
    root = tk.Tk()
    if is_silent:
        root.withdraw()
    app = PrintAuditProApp(root, silent_mode=is_silent)
    root.mainloop()
