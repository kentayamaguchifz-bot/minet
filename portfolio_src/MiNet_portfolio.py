import concurrent.futures
import csv
import math
import os
import re
import socket
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog, colorchooser
from netmiko import ConnectHandler

try:
    import winsound
    HAS_WINSOUND = True
except ImportError:
    HAS_WINSOUND = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import serial
    import serial.tools.list_ports
    HAS_SERIAL = True
except ImportError:
    HAS_SERIAL = False


APP_VERSION = "7.2.33"

PATCH_NOTES_TEXT = """Portfolio Base Edition (Release Notes Initialized)

- Multi-site VLAN / CIDR identification support

- Unified Import / Export / Template workflow with automatic backups

- Persistent Ping history management (configs/ping_history.json)

"""

MANUAL_TEXT = """====================================================================
MiNet ver4.25.33 操作マニュアル (使い方ガイド)
====================================================================
■ 1. ポートマネージャー（高速1回勝負ログイン・エリア①表示・_SSH/_telnet明記）
  ・STEP 1. SW選択 : 「エリア①」列で拠点を確認しながらスイッチを選択できます。
  ・接続方式       : 末尾が _SSH か _telnet かを一目で判別できます。
  ・高速ログイン   : 入力したID/PWのみで1回接続するため、実機ログを汚しません。
                     8秒以上かかる場合はパスワード違いや _SSH/_telnet 違いの警告が出ます。
                     「✕ 中断」ボタンでいつでも待機を中止できます。
  ・トランク設定   : 「🔀 トランク設定(別画面)」から Native VLAN と許可VLANを安全に設定できます。

■ 2. トポロジーマップ（WWW周囲コンパクト配置・VLANバッジ自動回避）
  ・自動整列       : WWWクラウドとエリアの現在位置から一番近い角にトップ機器を置き、
                     ノード・子エリア②・VLANバッジが重ならないよう綺麗に整列します。
  ・トポロジー初期化: 大エリアも小エリアもWWWクラウドの周囲へコンパクトに配置します。

■ 3. 機器一覧 [F10] ＆ スプレッドシート一括編集
  ・機器一覧       : 初期表示は エリア①→エリア②→階層→ホスト名 順。
                     列ヘッダーをクリックすると昇順▲／降順▼でソートできます。
  ・スプレッドシート: マウスドラッグ範囲選択・Excel台帳列順統一・Ctrl+C/V/D/Z/F 対応。
====================================================================
■ 4. 各ボタンの意味と使い方（How to）
====================================================================
【メイン画面】
・今すぐ更新 [F5]     : 全監視対象へ今すぐPingを送り、状態・RTT・推定帯域を更新します。
・監視中(停止) [F6]   : 定期死活監視ループの一時停止／再開を切り替えます。
・表示: マップ [F2]   : トポロジーマップとグリッド表示を切り替えます。
・ルート通信アニメ [F3]: 通信経路上のパケット流れや遮断箇所をアニメーション表示します。
・速度グラフ [F8]     : 推定帯域の推移グラフ表示・統計確認・CSV出力を行います。
・Pingツール [F9]     : 指定IPへの単発／連続Pingで疎通や遅延を個別切り分けします。
・機器一覧 [F10]      : 機器の登録・編集・インポート・表示切替・削除・VLAN表管理を行います。
・設定＆HELP [F1]     : 品質プリセット選択・ツールバー配置/Fキー変更・マニュアル閲覧を行います。
・トポロジー初期化    : エリアとノードを再配置し、重なりを自動調整して画面へフィットします。
・自動整列            : 現在位置を活かしつつカード・子エリア・配線ラベルの重なりを解消します。

【ポートマネージャー】
・🔑 ログイン          : 選択スイッチへのログイン可否を素早く確認します（成功設定を自動記憶）。
・↻ ポート取得        : ポート状態・速度・所属VLAN・接続先情報を取得して一覧へ反映します。
・✕ 中断              : 接続・取得待機の途中キャンセルを行います。
・✔ 選択ポートへVLAN投入・保存 : アクセスVLANを設定して保存します（トランク誤上書き防止付）。
・🔀 トランク設定(別画面): Native VLANと許可VLANを指定し、コマンド確認後に投入します。
・⚡ 選択ポート詳細診断 / ↻ 選択ポート再起動 : 通信遮断を伴う操作のため注意確認後に実行します。
・🗺 ARP機器をトポロジーへ追加 : ARPとMAC学習表を突き合わせ、選択機器を配下へ追加します。

"""

ROLE_HIERARCHY = {
    "CORE_PC":  {"rank": 0, "label": "監視端末 (CORE PC)"},
    "WWW":      {"rank": 1, "label": "WWW / WAN クラウド"},
    "ROUTER":   {"rank": 2, "label": "ルーター / FW"},
    "L3_SW":    {"rank": 3, "label": "L3スイッチ"},
    "L2_SW":    {"rank": 4, "label": "L2スイッチ (インテリジェントHUB)"},
    "DUMB_HUB": {"rank": 5, "label": "バカHUB (リピータHUB)"},
    "END_PC":   {"rank": 6, "label": "個人PC / 末端機器"},
}

VENDOR_COMMAND_MATRIX = {
    "cisco": {
        "label": "Cisco (IOS / IOS-XE)",
        "paging_off": "terminal length 0",
        "paging_on": "terminal default length",
        "save": "write memory",
        "actions": [
            {"id": "sys",     "name": "システム・CPU稼働",     "disruptive": False, "cmds": ["show version", "show processes cpu sorted | head 20"]},
            {"id": "env",     "name": "ファン・電源・温度",     "disruptive": False, "cmds": ["show environment all", "show inventory"]},
            {"id": "port",    "name": "ポートLink/Speed一覧",  "disruptive": False, "cmds": ["show interfaces status"]},
            {"id": "err",     "name": "ポートCRC/エラー統計",  "disruptive": False, "cmds": ["show interfaces counters errors"]},
            {"id": "mac",     "name": "MACアドレス学習表",     "disruptive": False, "cmds": ["show mac address-table dynamic"]},
            {"id": "arp",     "name": "ARP / L3 I/F状態",      "disruptive": False, "cmds": ["show ip interface brief", "show ip arp"]},
            {"id": "vlan",    "name": "VLAN / トランク状態",   "disruptive": False, "cmds": ["show vlan brief", "show interfaces trunk"]},
            {"id": "run",     "name": "現行Config取得",        "disruptive": False, "cmds": ["show running-config"]},
            {"id": "exp_cfg", "name": "💾 コンフィグ出力",    "disruptive": False, "special": "EXPORT_CONFIG"},
            {"id": "log",     "name": "直近システムログ",      "disruptive": False, "cmds": ["show logging | tail 50"]},
            {"id": "bundle",  "name": "全調査ログ一括取得",    "disruptive": False, "cmds": [
                "show version", "show environment all", "show ip interface brief",
                "show interfaces status", "show interfaces counters errors",
                "show vlan brief", "show interfaces trunk", "show mac address-table dynamic",
                "show ip arp", "show running-config"
            ]},
            {"id": "tdr_one", "name": "⚡ 選択ポートTDR診断",  "disruptive": True,  "special": "TDR_ONE"},
            {"id": "tdr_all", "name": "⚡ 全24ポート一括TDR",   "disruptive": True,  "special": "TDR_ALL"},
            {"id": "bounce",  "name": "↻ 選択ポート再起動",    "disruptive": True,  "special": "BOUNCE"},
        ]
    },
    "alaxala": {
        "label": "Alaxala (AX-OS)",
        "paging_off": "",
        "paging_on": "",
        "save": "save",
        "actions": [
            {"id": "sys",     "name": "システム・装置状態",     "disruptive": False, "cmds": ["show system", "show version"]},
            {"id": "env",     "name": "ファン・電源・温度",     "disruptive": False, "cmds": ["show environment"]},
            {"id": "port",    "name": "ポートLink/Speed一覧",  "disruptive": False, "cmds": ["show port"]},
            {"id": "err",     "name": "ポートエラー/統計情報",  "disruptive": False, "cmds": ["show port statistics"]},
            {"id": "mac",     "name": "MACアドレス学習表",     "disruptive": False, "cmds": ["show mac-address"]},
            {"id": "arp",     "name": "ARP / L3 I/F状態",      "disruptive": False, "cmds": ["show ip interface", "show ip arp"]},
            {"id": "vlan",    "name": "VLAN構成一覧",          "disruptive": False, "cmds": ["show vlan"]},
            {"id": "run",     "name": "現行Config取得",        "disruptive": False, "cmds": ["show running-config"]},
            {"id": "exp_cfg", "name": "💾 コンフィグ出力",    "disruptive": False, "special": "EXPORT_CONFIG"},
            {"id": "log",     "name": "直近リンク断・ログ",    "disruptive": False, "cmds": ["show logging reverse"]},
            {"id": "bundle",  "name": "全調査ログ一括取得",    "disruptive": False, "cmds": [
                "show system", "show version", "show environment", "show ip interface",
                "show port", "show port statistics", "show vlan", "show mac-address",
                "show ip arp", "show running-config"
            ]},
            {"id": "tdr_one", "name": "⚡ 選択ポート詳細診断",  "disruptive": True,  "special": "TDR_ONE"},
            {"id": "bounce",  "name": "↻ 選択ポート再起動",    "disruptive": True,  "special": "BOUNCE"},
        ]
    },
    "apresia": {
        "label": "Apresia (AEOS)",
        "paging_off": "terminal length 0",
        "paging_on": "terminal length 24",
        "save": "save",
        "actions": [
            {"id": "sys",     "name": "システム・装置状態",     "disruptive": False, "cmds": ["show system", "show version"]},
            {"id": "env",     "name": "ハードウェア状態",       "disruptive": False, "cmds": ["show hardware"]},
            {"id": "port",    "name": "ポートLink/Speed一覧",  "disruptive": False, "cmds": ["show port"]},
            {"id": "err",     "name": "ポートエラー統計",       "disruptive": False, "cmds": ["show port statistics"]},
            {"id": "mac",     "name": "FDB / MAC学習表",       "disruptive": False, "cmds": ["show fdb"]},
            {"id": "arp",     "name": "ARP / IP I/F状態",      "disruptive": False, "cmds": ["show ip interface", "show ip arp"]},
            {"id": "vlan",    "name": "VLAN構成一覧",          "disruptive": False, "cmds": ["show vlan"]},
            {"id": "run",     "name": "現行Config取得",        "disruptive": False, "cmds": ["show running-config"]},
            {"id": "exp_cfg", "name": "💾 コンフィグ出力",    "disruptive": False, "special": "EXPORT_CONFIG"},
            {"id": "bundle",  "name": "全調査ログ一括取得",    "disruptive": False, "cmds": [
                "show system", "show version", "show hardware", "show ip interface",
                "show port", "show port statistics", "show vlan", "show fdb",
                "show ip arp", "show running-config"
            ]},
            {"id": "bounce",  "name": "↻ 選択ポート再起動",    "disruptive": True,  "special": "BOUNCE"},
        ]
    },
    "apresia_light": {
        "label": "ApresiaLightFM (APLFM / D-Link系CLI)",
        "paging_off": "disable clipaging",
        "paging_on": "enable clipaging",
        "save": "save",
        "actions": [
            {"id": "sys",     "name": "システム・CPU稼働",     "disruptive": False, "cmds": ["show switch", "show utilization"]},
            {"id": "env",     "name": "SFP・装置診断",         "disruptive": False, "cmds": ["show switch", "show sfp"]},
            {"id": "port",    "name": "ポートLink/Speed一覧",  "disruptive": False, "cmds": ["show ports"]},
            {"id": "err",     "name": "ポートエラー/パケット", "disruptive": False, "cmds": ["show error ports", "show packet ports"]},
            {"id": "mac",     "name": "FDB / MAC学習表",       "disruptive": False, "cmds": ["show fdb"]},
            {"id": "arp",     "name": "ARP / IP I/F状態",      "disruptive": False, "cmds": ["show ipif", "show arpentry"]},
            {"id": "vlan",    "name": "VLAN構成一覧",          "disruptive": False, "cmds": ["show vlan"]},
            {"id": "run",     "name": "現行Config取得",        "disruptive": False, "cmds": ["show config current_config"]},
            {"id": "exp_cfg", "name": "💾 コンフィグ出力",    "disruptive": False, "special": "EXPORT_CONFIG"},
            {"id": "log",     "name": "直近システムログ",      "disruptive": False, "cmds": ["show log"]},
            {"id": "bundle",  "name": "全調査ログ一括取得",    "disruptive": False, "cmds": [
                "show switch", "show utilization", "show ipif", "show ports",
                "show error ports", "show vlan", "show fdb", "show arpentry",
                "show config current_config"
            ]},
            {"id": "bounce",  "name": "↻ 選択ポート再起動",    "disruptive": True,  "special": "BOUNCE"},
        ]
    },
    "fortinet": {
        "label": "FortiGate (FortiOS)",
        "paging_off": "config system console\nset output standard\nend",
        "paging_on": "config system console\nset output more\nend",
        "save": "",
        "actions": [
            {"id": "sys",     "name": "システム・HA状態",       "disruptive": False, "cmds": ["get system status", "get system performance status"]},
            {"id": "port",    "name": "物理I/F・リンク状態",    "disruptive": False, "cmds": ["get system interface physical"]},
            {"id": "arp",     "name": "ARP / ルーティング表",   "disruptive": False, "cmds": ["get system arp", "get router info routing-table all"]},
            {"id": "vpn",     "name": "IPsec VPNトンネル状態",  "disruptive": False, "cmds": ["get vpn ipsec tunnel summary"]},
            {"id": "run",     "name": "全Config取得",          "disruptive": False, "cmds": ["show full-configuration"]},
            {"id": "exp_cfg", "name": "💾 コンフィグ出力",    "disruptive": False, "special": "EXPORT_CONFIG"},
            {"id": "bundle",  "name": "全調査ログ一括取得",    "disruptive": False, "cmds": [
                "get system status", "get system performance status",
                "get system interface physical", "get system arp",
                "get router info routing-table all", "get vpn ipsec tunnel summary",
                "show full-configuration"
            ]},
        ]
    }
}

# HUB ARP探索・ARP探索中断ボタンを廃止したスッキリ構成
DEFAULT_TOOLBAR_CONFIG = [
    {"id": "refresh",     "label": "今すぐ更新",       "visible": True, "key": "F5"},
    {"id": "running",     "label": "監視中 (停止)",    "visible": True, "key": "F6"},
    {"id": "view",        "label": "表示: マップ",     "visible": True, "key": "F2"},
    {"id": "route_anim",  "label": "ルート通信アニメ", "visible": True, "key": "F3"},
    {"id": "speed_graph", "label": "速度グラフ",       "visible": True, "key": "F8"},
    {"id": "ping_tool",   "label": "Pingツール",       "visible": True, "key": "F9"},
    {"id": "dev_list",    "label": "機器一覧",         "visible": True, "key": "F10"},
    {"id": "help_cfg",    "label": "設定＆HELP",       "visible": True, "key": "F1"},
]


def get_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_resource_path(filename):
    """PyInstaller(--onefile --add-data)同梱先と実行フォルダの両方からリソースを探す。"""
    meipass = getattr(sys, '_MEIPASS', None)
    if meipass:
        p = os.path.join(meipass, filename)
        if os.path.exists(p):
            return p
    p2 = os.path.join(get_base_dir(), filename)
    if os.path.exists(p2):
        return p2
    return ""



QUALITY_PRESETS = {
    "ultra": {
        "label": "ウルトラパフォーマンス",
        "desc": "超軽量・低スペック向け（影・グリッド・バッジ簡略化、監視間隔長め）",
        "perf_threshold": 1,
        "show_grid": False,
        "show_shadows": False,
        "show_vlan_badges": False,
        "anim_delay_ms": 50,
        "monitor_wait_base": 25,
    },
    "performance": {
        "label": "パフォーマンス",
        "desc": "バランス軽量（一定台数以上で自動軽量化、普段使いに軽快）",
        "perf_threshold": 20,
        "show_grid": False,
        "show_shadows": False,
        "show_vlan_badges": True,
        "anim_delay_ms": 33,
        "monitor_wait_base": 15,
    },
    "quality": {
        "label": "クオリティ",
        "desc": "標準品質・視認性重視（角丸カード・バッジ・バランス描画）",
        "perf_threshold": 45,
        "show_grid": True,
        "show_shadows": True,
        "show_vlan_badges": True,
        "anim_delay_ms": 20,
        "monitor_wait_base": 10,
    },
    "high": {
        "label": "ハイクオリティ",
        "desc": "フルサイズ・高スペックPC向け（全情報・影・グリッド・高頻度描画）",
        "perf_threshold": 9999,
        "show_grid": True,
        "show_shadows": True,
        "show_vlan_badges": True,
        "anim_delay_ms": 16,
        "monitor_wait_base": 10,
    },
}


class MiNetV2App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"MiNet ver{APP_VERSION}")
        self.root.geometry("1420x860")
        self.root.configure(bg="#0F172A")

        self.base_dir = get_base_dir()
        self._init_modern_ttk_style()
        self._apply_modern_window_style(self.root)
        self._apply_app_icon()
        self.settings_path = os.path.join(self.base_dir, "settings.txt")
        self.version_path = os.path.join(self.base_dir, "version.txt")
        self.log_dir = os.path.join(self.base_dir, "logs")
        os.makedirs(self.log_dir, exist_ok=True)
        self.port_cache_path = os.path.join(self.base_dir, "port_cache.json")
        self.saved_port_cache = self._load_port_cache()
        self.arp_mac_cache_path = os.path.join(self.base_dir, "arp_mac_cache.json")
        self.saved_arp_mac_cache = self._load_arp_mac_cache()

        # 状態管理
        self.view_mode = "Map"
        self.auto_monitor_on_startup = False
        self.monitoring = False
        self.ping_running = False
        self.auto_export_48h_enabled = True
        self.auto_export_48h_dir = os.path.join(self.log_dir, "speed_48h")
        self.last_48h_export_ts = 0.0
        self.ping_ip_history = []
        self.zoom = 0.85
        self.pan_x = 0.0
        self.pan_y = 0.0
        self.drag_mode = None
        self.drag_node_id = None
        self.drag_area_name = None
        self.drag_subarea_key = None
        self.drag_start_x = 0
        self.drag_start_y = 0
        self.selected_node_id = None

        # 60fps アニメーション（通信量・速度連動）
        self.anim_active = False
        self.anim_particles = []
        self.anim_last_time = time.perf_counter()

        # 単一ウィンドウ管理
        self.open_windows = {}

        # イースターエッグ（ロゴ33回クリック）用状態
        self._logo_click_count = 0
        self._logo_last_click_time = 0.0

        # 処理優先・軽量化用状態
        self._drag_redraw_pending = False
        self._wheel_redraw_pending = False
        self._pan_dirty = False
        self.perf_threshold = 25
        self.quality_mode = "performance"
        self.last_success_auth = {}

        # カスタム背景 ＆ エリアリンク設定
        self.bg_config = {
            "bg_color": "#0F172A",
            "image_path": "",
            "show_image": True,
            "show_areas": True,
            "show_grid": True,
            "cloud_w": 280.0,
            "cloud_h": 125.0,
            "show_intra_links": True,
            "show_vlan_badges": True,
        }
        self._bg_photo_raw = None
        self._bg_photo_ref = None
        self.area_defs = []

        # マスターデータ
        self.nodes = {}
        self.vlan_segments = []
        self.toolbar_cfg = [dict(item) for item in DEFAULT_TOOLBAR_CONFIG]
        self.toolbar_buttons = {}
        self.local_ip = "127.0.0.1"
        self.local_subnet_prefix = ""
        self.local_info_text = "Connected: Checking..."
        self.local_link_mbps = 1000.0
        self.topology_errors = []

        self._write_version_file()
        self._init_default_vlan_segments()
        self._init_default_areas()
        self._load_settings()
        self._load_settings_61733_extra()
        self._reload_bg_image()
        self._detect_local_network()
        self._ensure_www_cloud_node()

        self._build_top_bar()
        self._build_error_banner()
        self._build_main_area()
        self._build_bottom_bar()
        self._bind_shortcuts()

        self.validate_topology_structure()
        self.draw_view()

        def _initial_fit_once():
            if self.view_mode == "Map":
                self.root.update_idletasks()
                self.fit_to_screen()

        self.canvas.bind("<Map>", lambda e: self.root.after(40, _initial_fit_once), add="+")
        self.root.after(80, _initial_fit_once)
        self.root.after(260, _initial_fit_once)
        self.root.after(650, _initial_fit_once)
        self.root.after(50, lambda: self._show_splash_3s(3000))
        self.root.after(1500, self._check_and_export_48h_speed_csv)
        if self.monitoring:
            threading.Thread(target=self._monitor_loop, daemon=True).start()


    def get_quality_spec(self):
        return QUALITY_PRESETS.get(self.quality_mode, QUALITY_PRESETS["performance"])

    def apply_quality_preset(self, mode_key, save=True):
        if mode_key not in QUALITY_PRESETS:
            mode_key = "performance"
        self.quality_mode = mode_key
        qspec = self.get_quality_spec()
        self.perf_threshold = qspec["perf_threshold"]
        if mode_key == "ultra":
            self.bg_config["show_grid"] = False
            self.bg_config["show_vlan_badges"] = False
        elif mode_key == "performance":
            self.bg_config["show_grid"] = False
        elif mode_key in ("quality", "high"):
            self.bg_config["show_grid"] = True
            self.bg_config["show_vlan_badges"] = True
        if hasattr(self, "btn_vlan_badges"):
            self.btn_vlan_badges.config(text="VLAN表示: ON" if self.bg_config.get("show_vlan_badges", True) else "VLAN表示: OFF")
        if save:
            self._save_settings()
        self.draw_view()

    def _separate_area_rects(self, placed_rects, min_gap=75.0, fixed_indices=None):
        fixed_indices = fixed_indices or set()
        rects = [list(r) for r in placed_rects]
        n = len(rects)
        for _ in range(30):
            moved = False
            for i in range(n):
                for j in range(i + 1, n):
                    if i in fixed_indices and j in fixed_indices:
                        continue
                    ax1, ay1, ax2, ay2 = rects[i]
                    bx1, by1, bx2, by2 = rects[j]
                    ov_x = min(ax2 + min_gap, bx2 + min_gap) - max(ax1 - min_gap, bx1 - min_gap)
                    ov_y = min(ay2 + min_gap, by2 + min_gap) - max(ay1 - min_gap, by1 - min_gap)
                    if ov_x > 0 and ov_y > 0:
                        if ov_x < ov_y:
                            shift = ov_x / 2.0 + 4.0
                            sgn = 1.0 if ((ax1 + ax2) / 2.0) <= ((bx1 + bx2) / 2.0) else -1.0
                            if i not in fixed_indices and j not in fixed_indices:
                                rects[i][0] -= shift * sgn; rects[i][2] -= shift * sgn
                                rects[j][0] += shift * sgn; rects[j][2] += shift * sgn
                            elif i not in fixed_indices:
                                rects[i][0] -= shift * 2.0 * sgn; rects[i][2] -= shift * 2.0 * sgn
                            else:
                                rects[j][0] += shift * 2.0 * sgn; rects[j][2] += shift * 2.0 * sgn
                        else:
                            shift = ov_y / 2.0 + 4.0
                            sgn = 1.0 if ((ay1 + ay2) / 2.0) <= ((by1 + by2) / 2.0) else -1.0
                            if i not in fixed_indices and j not in fixed_indices:
                                rects[i][1] -= shift * sgn; rects[i][3] -= shift * sgn
                                rects[j][1] += shift * sgn; rects[j][3] += shift * sgn
                            elif i not in fixed_indices:
                                rects[i][1] -= shift * 2.0 * sgn; rects[i][3] -= shift * 2.0 * sgn
                            else:
                                rects[j][1] += shift * 2.0 * sgn; rects[j][3] += shift * 2.0 * sgn
                        moved = True
            if not moved:
                break
        return [tuple(r) for r in rects]

    def _ip_to_int(self, ip_str):
        parts = (ip_str or "").strip().split(".")
        if len(parts) != 4 or not all(p.isdigit() and 0 <= int(p) <= 255 for p in parts):
            return None
        return (int(parts[0]) << 24) | (int(parts[1]) << 16) | (int(parts[2]) << 8) | int(parts[3])

    def _parse_ip_range_or_prefix(self, raw_spec):
        s = (raw_spec or "").strip()
        if not s:
            return None, ""
        m_full_rng = re.match(r"^(\d+\.\d+\.\d+\.\d+)\s*[-~〜～]\s*(\d+\.\d+\.\d+\.\d+)$", s)
        if m_full_rng:
            a_i = self._ip_to_int(m_full_rng.group(1))
            b_i = self._ip_to_int(m_full_rng.group(2))
            if a_i is not None and b_i is not None:
                if a_i > b_i:
                    a_i, b_i = b_i, a_i
                return ("range", (a_i, b_i)), f"{m_full_rng.group(1)}-{m_full_rng.group(2)}"
        m_short_rng = re.match(r"^(\d+\.\d+\.\d+\.)(\d+)\s*[-~〜～]\s*(\d+)$", s)
        if m_short_rng:
            pref = m_short_rng.group(1)
            lo_o = max(0, min(255, int(m_short_rng.group(2))))
            hi_o = max(0, min(255, int(m_short_rng.group(3))))
            if lo_o > hi_o:
                lo_o, hi_o = hi_o, lo_o
            a_i = self._ip_to_int(f"{pref}{lo_o}")
            b_i = self._ip_to_int(f"{pref}{hi_o}")
            if a_i is not None and b_i is not None:
                return ("range", (a_i, b_i)), f"{pref}{lo_o}-{hi_o}"
        if not s.endswith(".") and len(s.split(".")) == 3 and all(p.isdigit() for p in s.split(".")):
            s = s + "."
        return ("prefix", s), s

        self.validate_topology_structure()
        self.draw_view()
        def _initial_fit_once():
            if self.view_mode == "Map":
                self.root.update_idletasks()
                self.fit_to_screen()
        self.canvas.bind("<Map>", lambda e: self.root.after(30, _initial_fit_once), add="+")
        self.root.after(80, _initial_fit_once)
        self.root.after(300, _initial_fit_once)
        self.root.after(800, _initial_fit_once)
        threading.Thread(target=self._monitor_loop, daemon=True).start()

    def _apply_modern_window_style(self, win):
        """Windows 10/11 のダークタイトルバー（DWMWA_USE_IMMERSIVE_DARK_MODE）を適用する。"""
        try:
            import ctypes
            win.update_idletasks()
            hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
            if not hwnd:
                hwnd = win.winfo_id()
            val = ctypes.c_int(1)
            for attr in (20, 19):
                try:
                    ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val))
                except Exception:
                    pass
        except Exception:
            pass

    def _init_modern_ttk_style(self):
        """Treeview / Notebook / Combobox / Scrollbar を今風のフラット・ダークスレート調へ統一する。"""
        try:
            style = ttk.Style(self.root)
            style.theme_use("clam")
            style.configure(
                "Treeview",
                background="#0F172A",
                foreground="#F1F5F9",
                fieldbackground="#0F172A",
                borderwidth=0,
                rowheight=26,
                font=("Yu Gothic UI", 9),
            )
            style.map(
                "Treeview",
                background=[("selected", "#1D4ED8")],
                foreground=[("selected", "#FFFFFF")],
            )
            style.configure(
                "Treeview.Heading",
                background="#1E293B",
                foreground="#38BDF8",
                relief="flat",
                borderwidth=0,
                padding=(6, 5),
                font=("Yu Gothic UI", 9, "bold"),
            )
            style.map(
                "Treeview.Heading",
                background=[("active", "#334155")],
                foreground=[("active", "#FFFFFF")],
            )
            style.configure(
                "TNotebook",
                background="#0B1120",
                borderwidth=0,
                tabmargins=(4, 4, 4, 0),
            )
            style.configure(
                "TNotebook.Tab",
                background="#1E293B",
                foreground="#94A3B8",
                padding=(14, 6),
                borderwidth=0,
                font=("Yu Gothic UI", 9, "bold"),
            )
            style.map(
                "TNotebook.Tab",
                background=[("selected", "#0F172A"), ("active", "#334155")],
                foreground=[("selected", "#38BDF8"), ("active", "#FFFFFF")],
            )
            style.configure(
                "TCombobox",
                fieldbackground="#1E293B",
                background="#334155",
                foreground="#F8FAFC",
                arrowcolor="#38BDF8",
                borderwidth=0,
                padding=3,
            )
            style.map(
                "TCombobox",
                fieldbackground=[("readonly", "#1E293B")],
                foreground=[("readonly", "#F8FAFC")],
            )
            style.configure(
                "Vertical.TScrollbar",
                background="#334155",
                troughcolor="#0F172A",
                borderwidth=0,
                arrowcolor="#94A3B8",
            )
            style.configure(
                "Horizontal.TScrollbar",
                background="#334155",
                troughcolor="#0F172A",
                borderwidth=0,
                arrowcolor="#94A3B8",
            )
        except Exception:
            pass

    def _create_rounded_rect(self, x1, y1, x2, y2, radius=10.0, **kwargs):
        """Canvas上に滑らかな角丸（ラウンド）矩形を描画する今風UIヘルパー。"""
        r = max(0.0, min(float(radius), abs(x2 - x1) / 2.0, abs(y2 - y1) / 2.0))
        if r < 1.5:
            return self.canvas.create_rectangle(x1, y1, x2, y2, **kwargs)
        pts = [
            x1 + r, y1,
            x2 - r, y1,
            x2, y1,
            x2, y1 + r,
            x2, y2 - r,
            x2, y2,
            x2 - r, y2,
            x1 + r, y2,
            x1, y2,
            x1, y2 - r,
            x1, y1 + r,
            x1, y1,
        ]
        return self.canvas.create_polygon(pts, smooth=True, splinesteps=12, **kwargs)


    def _show_splash_3s(self, duration_ms=3000):
        """起動直後に minet_splash.jpg をアプリ全画面で約3秒表示して自動クローズする。"""
        img_path = get_resource_path("minet_splash.jpg")
        if not img_path or not os.path.exists(img_path):
            return
        try:
            self.root.update_idletasks()
            rx = self.root.winfo_rootx()
            ry = self.root.winfo_rooty()
            rw = max(640, self.root.winfo_width())
            rh = max(400, self.root.winfo_height())

            top = tk.Toplevel(self.root)
            top.overrideredirect(True)
            top.attributes("-topmost", True)
            self._apply_app_icon(top)
            top.geometry(f"{rw}x{rh}+{rx}+{ry}")
            top.configure(bg="#050B18")

            photo = None
            try:
                from PIL import Image, ImageTk
                im = Image.open(img_path).convert("RGB")
                iw, ih = im.size
                scale = max(rw / float(max(1, iw)), rh / float(max(1, ih)))
                nw, nh = max(1, int(round(iw * scale))), max(1, int(round(ih * scale)))
                im_r = im.resize((nw, nh), Image.Resampling.LANCZOS)
                left = max(0, (nw - rw) // 2)
                top_y = max(0, (nh - rh) // 2)
                im_c = im_r.crop((left, top_y, left + rw, top_y + rh))
                photo = ImageTk.PhotoImage(im_c)
            except Exception:
                try:
                    photo = tk.PhotoImage(file=img_path)
                except Exception:
                    photo = None
            if photo is None:
                top.destroy()
                return

            lbl = tk.Label(top, image=photo, bd=0, bg="#050B18")
            lbl.image = photo
            lbl.place(x=0, y=0, width=rw, height=rh)
            top.bind("<Button-1>", lambda e: top.destroy() if top.winfo_exists() else None)
            top.after(duration_ms, lambda: top.destroy() if top.winfo_exists() else None)
        except Exception:
            pass


    def build_config_export_filename(self, area, hostname, ip, ext=".txt"):
        import datetime
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        a = re.sub(r"[^A-Za-z0-9._-]+", "_", str(area or "AREA").strip()).strip("_") or "AREA"
        h = re.sub(r"[^A-Za-z0-9._-]+", "_", str(hostname or "HOST").strip()).strip("_") or "HOST"
        i = re.sub(r"[^A-Za-z0-9._-]+", "_", str(ip or "0.0.0.0").strip()).strip("_") or "0.0.0.0"
        ext = ext if ext.startswith(".") else f".{ext}"
        return f"{ts}_{a}_{h}_{i}{ext}"

    def _apply_app_icon(self, target_win=None):
        """ウィンドウタイトルバー・タスクバー・全子ウィンドウへ新生 minet_icon.ico を適用する。"""
        win = target_win if target_win is not None else self.root
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("Minebea.MiNet.NetworkMonitor.v4")
        except Exception:
            pass
        ico_path = get_resource_path("minet_icon.ico")
        if ico_path and os.path.exists(ico_path):
            try:
                win.iconbitmap(default=ico_path)
            except Exception:
                pass
            try:
                win.iconbitmap(ico_path)
            except Exception:
                pass
            try:
                import ctypes
                win.update_idletasks()
                hwnd = ctypes.windll.user32.GetParent(win.winfo_id()) or win.winfo_id()
                IMAGE_ICON = 1
                LR_LOADFROMFILE = 0x0010
                WM_SETICON = 0x0080
                ICON_SMALL = 0
                ICON_BIG = 1
                hicon_sm = ctypes.windll.user32.LoadImageW(0, ico_path, IMAGE_ICON, 16, 16, LR_LOADFROMFILE)
                hicon_bg = ctypes.windll.user32.LoadImageW(0, ico_path, IMAGE_ICON, 32, 32, LR_LOADFROMFILE)
                if hicon_sm:
                    ctypes.windll.user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, hicon_sm)
                if hicon_bg:
                    ctypes.windll.user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, hicon_bg)
            except Exception:
                pass

    def _write_version_file(self):
        try:
            with open(self.version_path, mode="w", encoding="utf-8-sig") as f:
                f.write(PATCH_NOTES_TEXT + "\n" + MANUAL_TEXT)
        except Exception:
            pass

    def is_save_mode(self):
        """別ウィンドウが1つでも開いていればメインウィンドウをセーブモードにする。"""
        alive_keys = []
        for k, w in list(self.open_windows.items()):
            try:
                if w is not None and w.winfo_exists():
                    alive_keys.append(k)
                else:
                    self.open_windows.pop(k, None)
            except Exception:
                self.open_windows.pop(k, None)
        return len(alive_keys) > 0

    def is_ping_paused_by_save_mode(self):
        """速度グラフが開いている間だけは計測継続、それ以外の別ウィンドウ中はPing監視も一時休止して超軽量化。"""
        # === MINET_V7233_PING_HOOK_0 ===
        try:
            _p_target = getattr(self, 'ping_ip', None) or (self.ping_entry.get() if hasattr(self, 'ping_entry') and hasattr(self.ping_entry, 'get') else None)
            if _p_target:
                _m7233_record_ping_ip(_p_target)
        except Exception:
            pass
        if not self.is_save_mode():
            return False
        return "SPEED_GRAPH" not in self.open_windows

    def _update_save_mode_ui(self):
        if not hasattr(self, "lbl_perf_mode"):
            return
        if self.is_save_mode():
            self.lbl_perf_mode.config(text="セーブモード", fg="#88C0D0")
            try:
                self.canvas.delete("ANIM_LAYER")
            except Exception:
                pass
        else:
            vis_cnt = sum(1 for n in self.nodes.values() if not n.get("hidden", False))
            if vis_cnt >= self.perf_threshold:
                self.lbl_perf_mode.config(text=f"軽量モード ({vis_cnt}台)", fg="#F1C40F")
            else:
                self.lbl_perf_mode.config(text=f"表示台数: {vis_cnt}台", fg="#9AA5B4")
            self.draw_view()

    def _bring_window_to_front(self, win, parent=None):
        """新規ウィンドウ・子ウィンドウを、デュアルモニター環境でも親(MiNet本体)と同じモニターの中央・前面に出現させる。"""
        owner = parent if (parent is not None and parent.winfo_exists()) else self.root
        try:
            win.transient(owner)
        except Exception:
            pass
        try:
            owner.update_idletasks()
            win.update_idletasks()
            ox, oy = owner.winfo_rootx(), owner.winfo_rooty()
            ow, oh = max(400, owner.winfo_width()), max(300, owner.winfo_height())

            geo = win.geometry()
            m_geo = re.match(r"^(\d+)x(\d+)", geo or "")
            if m_geo and int(m_geo.group(1)) > 50 and int(m_geo.group(2)) > 50:
                ww, wh = int(m_geo.group(1)), int(m_geo.group(2))
            else:
                ww = max(360, win.winfo_reqwidth())
                wh = max(240, win.winfo_reqheight())

            nx = ox + max(16, (ow - ww) // 2)
            ny = oy + max(16, (oh - wh) // 2)
            win.geometry(f"{ww}x{wh}+{nx}+{ny}")
        except Exception:
            pass
        self._apply_modern_window_style(win)
        self._apply_app_icon(win)
        try:
            win.deiconify()
            win.lift()
            win.attributes("-topmost", True)
            win.focus_force()
            win.after(200, lambda w=win: w.attributes("-topmost", False) if w.winfo_exists() else None)
        except Exception:
            pass

    def _open_singleton_window(self, win_key, builder_fn, parent=None):
        existing = self.open_windows.get(win_key)
        if existing is not None:
            try:
                if existing.winfo_exists():
                    self._bring_window_to_front(existing, parent=parent)
                    return existing
            except Exception:
                pass

        win = tk.Toplevel(self.root)
        self.open_windows[win_key] = win

        def on_close():
            self.open_windows.pop(win_key, None)
            try:
                win.destroy()
            except Exception:
                pass
            self.root.after(50, self._update_save_mode_ui)

        win.protocol("WM_DELETE_WINDOW", on_close)
        builder_fn(win)
        self._bring_window_to_front(win, parent=parent)
        self._update_save_mode_ui()
        return win

    # =========================================================================
    # 同期用マスターヘルパー：トポロジー上の L3 / L2 スイッチ一覧を取得
    # =========================================================================
    def get_synced_switches(self):
        sw_list = []
        for nid, n in self.nodes.items():
            if n.get("hidden", False):
                continue
            role = n.get("role", "")
            if role in ("L3_SW", "L2_SW") and n.get("ip", "").strip():
                sw_list.append(n)
        return sw_list

    def is_manageable_switch(self, nid):
        n = self.nodes.get(nid)
        if not n or n.get("hidden", False):
            return False
        return n.get("role", "") in ("L3_SW", "L2_SW")

    # =========================================================================
    # 機器種別（役割階層）の自動判別 ＆ トポロジー整合性検証
    # =========================================================================
    def infer_device_role(self, label, ip="", memo="", explicitly_role=""):
        if explicitly_role in ROLE_HIERARCHY:
            return explicitly_role
        text = f"{label} {memo}".upper()
        if "WWW" in text or "CLOUD" in text or "WAN" in text:
            return "WWW"
        if any(k in text for k in ("RT0", "RT1", "RT2", "FW-", "FW0", "FORTI", "ROUTER", "GATEWAY")):
            return "ROUTER"
        if any(k in text for k in ("L3", "C9300", "EDP-SW", "RR2SW", "RR4SW", "CORE-SW", "13200")):
            return "L3_SW"
        if any(k in text for k in ("POE", "AX1240", "AX2340", "AX2530", "AX36", "APRESIA", "2960", "SW-", "ES-", "PES-")):
            return "L2_SW"
        if any(k in text for k in ("バカ", "DUMB", "REPEATER", "リピータ", "CENTRECOM", "108GT", "UNMANAGED")):
            return "DUMB_HUB"
        return "END_PC"

    def infer_default_device_type(self, label, memo="", remote_flag=""):
        text = f"{label} {memo}".lower()
        is_telnet = (remote_flag.strip().lower() == "a")
        if any(k in text for k in ("aplfm", "apresialight", "fm108", "fm116", "fm124", "d-link", "dgs-")):
            return "apresia_light_telnet" if is_telnet else "apresia_light_SSH"
        if "cisco" in text or "c9300" in text or "2960" in text or "edp-sw" in text:
            return "cisco_ios_telnet" if is_telnet else "cisco_ios_SSH"
        if "forti" in text or "fw-" in text or "rt0" in text:
            return "fortinet_SSH"
        if "apresia" in text:
            return "apresia_aeos_telnet" if is_telnet else "apresia_aeos_SSH"
        return "alaxala_ax36s_telnet" if is_telnet else "alaxala_ax36s_SSH"

    def is_remote_site_ip(self, ip_addr):
        ip = (ip_addr or "").strip()
        if not ip or not re.match(r"^\d+\.\d+\.\d+\.\d+$", ip):
            return False
        if not self.local_subnet_prefix:
            return False
        return not ip.startswith(self.local_subnet_prefix)

    def _ensure_www_cloud_node(self):
        if "WWW_CLOUD" not in self.nodes:
            self.nodes["WWW_CLOUD"] = {
                "id": "WWW_CLOUD", "label": "WWW / WAN クラウド", "ip": "WAN",
                "dns": "Internet / WAN", "mac": "", "port": "WAN", "vlan": "WAN",
                "role": "WWW", "hidden": False,
                "username": "", "password": "", "device_type": "", "vlan_id": "00", "vlan_name": "VLAN00",
                "parent": "", "memo": "拠点間WAN・外部クラウド網",
                "x": 640.0, "y": 110.0,
                "status": "ONLINE", "rtt_ms": 1, "loss_pct": 0, "speed_mbps": 1000.0, "history": []
            }

    def _pick_site_top_node(self, area_nids, visible_nodes):
        """
        同一エリア（拠点）内のノード群から、拠点トップ機器（最も上位の階層・番号の若い機器）を選出する。
        """
        if not area_nids:
            return ""
        def _top_key(nid):
            n = visible_nodes[nid]
            r = self.infer_device_role(n.get("label", ""), n.get("ip", ""), n.get("memo", ""), n.get("role", ""))
            rk = ROLE_HIERARCHY.get(r, {"rank": 6})["rank"]
            # ROUTER(2) -> L3_SW(3) -> L2_SW(4) -> ... の順で最優先。CORE_PCは拠点トップにしない
            is_core = 1 if nid == "CORE_PC" else 0
            return (is_core, rk, n.get("label", nid).lower(), n.get("ip", ""))
        return sorted(area_nids, key=_top_key)[0]

    def _enforce_site_star_tree_parents(self, visible_nodes=None, force_rebuild=False):
        """
        【WWW中心スター型 ＋ 各拠点トップ機器からの同エリア内ツリー結線ルール】
        1. 各エリア（拠点）ごとにトップ機器を1台選出し、そのトップ機器の親を WWW_CLOUD に接続（スター型）
        2. 同一エリア内のその他すべての機器は、必ず「同じエリア内」の上位親機器へ接続（ツリー構造）
        """
        if visible_nodes is None:
            visible_nodes = {nid: n for nid, n in self.nodes.items() if not n.get("hidden", False)}
        self._ensure_www_cloud_node()

        area_groups = {}
        for nid, n in visible_nodes.items():
            if nid == "WWW_CLOUD":
                continue
            aname = self.infer_area_for_node(n) or "__UNASSIGNED__"
            area_groups.setdefault(aname, []).append(nid)

        for aname, nids in area_groups.items():
            non_core = [nid for nid in nids if nid != "CORE_PC"]
            if not non_core:
                continue
            top_id = self._pick_site_top_node(non_core, visible_nodes)
            # 拠点トップ機器は中央の WWW_CLOUD へスター型接続
            self.nodes[top_id]["parent"] = "WWW_CLOUD"

            # 拠点内の各ノードのランクを計算
            rank_map = {}
            for nid in nids:
                n = visible_nodes[nid]
                r = self.infer_device_role(n.get("label", ""), n.get("ip", ""), n.get("memo", ""), n.get("role", ""))
                n["role"] = r
                rank_map[nid] = ROLE_HIERARCHY.get(r, {"rank": 6})["rank"]

            # 同一エリア内のその他機器は、必ず同じエリア内の親機器に接続する
            for nid in nids:
                if nid == top_id:
                    continue
                n = self.nodes[nid]
                cur_pid = n.get("parent", "")
                cur_same_area = (
                    cur_pid in nids
                    and cur_pid != nid
                    and cur_pid != "CORE_PC"
                    and not self._would_create_cycle(nid, cur_pid, visible_nodes)
                )
                if (not force_rebuild) and cur_same_area:
                    continue

                if nid == "CORE_PC":
                    n["parent"] = top_id
                    continue

                my_rank = rank_map[nid]
                my_ip = n.get("ip", "")
                my_oct3 = my_ip.split(".")[2] if len(my_ip.split(".")) == 4 else ""
                my_a2 = (n.get("area2") or "").strip()

                # 同じエリア内から最適な上位親機器を探索
                strict_cands = [
                    cid for cid in non_core
                    if cid != nid and rank_map[cid] < my_rank and not self._would_create_cycle(nid, cid, visible_nodes)
                ]
                if strict_cands:
                    def _cand_score(cid):
                        cn = visible_nodes[cid]
                        c_ip = cn.get("ip", "")
                        c_oct3 = c_ip.split(".")[2] if len(c_ip.split(".")) == 4 else ""
                        c_a2 = (cn.get("area2") or "").strip()
                        # 優先度: ①直近の上位階層(rank差が小さい) ②同じエリア②(部屋) ③同じ第3オクテット ④名前順
                        rank_diff = my_rank - rank_map[cid]
                        same_a2 = 0 if (my_a2 and c_a2 == my_a2) else 1
                        same_oct3 = 0 if (my_oct3 and c_oct3 == my_oct3) else 1
                        return (rank_diff, same_a2, same_oct3, cn.get("label", cid).lower())
                    n["parent"] = min(strict_cands, key=_cand_score)
                else:
                    # 同一エリア内に厳密な上位階層が無い場合（同格L2同士など）は拠点トップ機器へ接続
                    n["parent"] = top_id

    def _would_create_cycle(self, child_id, cand_parent_id, nodes_dict):
        cur = cand_parent_id
        visited = {child_id}
        while cur and cur in nodes_dict:
            if cur in visited:
                return True
            visited.add(cur)
            cur = nodes_dict[cur].get("parent", "")
        return False

    def auto_assign_hierarchical_parent(self, node_id):
        if node_id not in self.nodes or node_id in ("CORE_PC", "WWW_CLOUD"):
            return
        node = self.nodes[node_id]
        role = self.infer_device_role(node.get("label", ""), node.get("ip", ""), node.get("memo", ""), node.get("role", ""))
        node["role"] = role
        my_area = self.infer_area_for_node(node)
        ip = node.get("ip", "")

        # 同じエリア内の候補を最優先で探索
        same_area_nids = [
            nid for nid, n in self.nodes.items()
            if nid != node_id and nid not in ("CORE_PC", "WWW_CLOUD")
            and not n.get("hidden", False)
            and self.infer_area_for_node(n) == my_area
        ]

        if role == "ROUTER":
            node["parent"] = "WWW_CLOUD"
            return

        allowed = {
            "L3_SW": [2],
            "L2_SW": [3, 2],
            "DUMB_HUB": [4, 3, 2],
            "END_PC": [5, 4, 3, 2],
        }.get(role, [4, 3, 2])

        parent = self._find_best_parent_by_ranks(ip, allowed, node_id, restrict_area=my_area)
        if parent:
            node["parent"] = parent
        elif same_area_nids:
            visible = {k: v for k, v in self.nodes.items() if not v.get("hidden", False)}
            top_id = self._pick_site_top_node(same_area_nids, visible)
            node["parent"] = top_id if top_id != node_id else "WWW_CLOUD"
        else:
            node["parent"] = "WWW_CLOUD"

    def _find_best_parent_by_ranks(self, child_ip, allowed_ranks, exclude_id, restrict_area=None):
        child_oct3 = child_ip.split(".")[2] if len(child_ip.split(".")) == 4 else ""
        child_a2 = (self.nodes.get(exclude_id, {}).get("area2") or "").strip()

        def _area_ok(cand):
            if restrict_area is None:
                return True
            return self.infer_area_for_node(cand) == restrict_area

        for target_rank in allowed_ranks:
            # 1) 同エリア＆同エリア②(部屋)
            if child_a2:
                for nid, cand in self.nodes.items():
                    if nid == exclude_id or cand.get("hidden") or not _area_ok(cand):
                        continue
                    c_role = self.infer_device_role(cand.get("label", ""), cand.get("ip", ""), cand.get("memo", ""), cand.get("role", ""))
                    if ROLE_HIERARCHY[c_role]["rank"] == target_rank and (cand.get("area2") or "").strip() == child_a2:
                        return nid
            # 2) 同エリア＆同第3オクテット
            for nid, cand in self.nodes.items():
                if nid == exclude_id or cand.get("hidden") or not _area_ok(cand):
                    continue
                c_role = self.infer_device_role(cand.get("label", ""), cand.get("ip", ""), cand.get("memo", ""), cand.get("role", ""))
                if ROLE_HIERARCHY[c_role]["rank"] == target_rank:
                    cand_ip = cand.get("ip", "")
                    cand_oct3 = cand_ip.split(".")[2] if len(cand_ip.split(".")) == 4 else ""
                    if child_oct3 and cand_oct3 == child_oct3:
                        return nid
            # 3) 同エリア内の対象階層
            for nid, cand in self.nodes.items():
                if nid == exclude_id or cand.get("hidden") or not _area_ok(cand):
                    continue
                c_role = self.infer_device_role(cand.get("label", ""), cand.get("ip", ""), cand.get("memo", ""), cand.get("role", ""))
                if ROLE_HIERARCHY[c_role]["rank"] == target_rank:
                    return nid
        return ""

    def validate_topology_structure(self):
        errors = []
        for nid, node in self.nodes.items():
            if node.get("hidden") or nid in ("CORE_PC", "WWW_CLOUD"):
                continue

            role = self.infer_device_role(node.get("label", ""), node.get("ip", ""), node.get("memo", ""), node.get("role", ""))
            node["role"] = role
            my_rank = ROLE_HIERARCHY[role]["rank"]
            my_area = self.infer_area_for_node(node)
            pid = node.get("parent", "")

            if not pid or pid not in self.nodes:
                errors.append(f"【未接続】「{node['label']}」({ROLE_HIERARCHY[role]['label']}) の上位接続先(親ノード)が設定されていません。")
                continue

            if pid == "CORE_PC":
                errors.append(f"【構成違反】「{node['label']}」が CORE PC に直接接続されています。同一エリアの親機器へ変更してください。")
                continue

            pnode = self.nodes[pid]
            prole = self.infer_device_role(pnode.get("label", ""), pnode.get("ip", ""), pnode.get("memo", ""), pnode.get("role", ""))
            p_rank = ROLE_HIERARCHY[prole]["rank"]
            p_area = self.infer_area_for_node(pnode)

            if pid != "WWW_CLOUD" and my_area and p_area and my_area != p_area:
                errors.append(
                    f"【他エリア接続】「{node['label']}」({my_area}) が別エリアの「{pnode['label']}」({p_area}) に接続されています。"
                )
            elif p_rank > my_rank:
                errors.append(
                    f"【階層逆転】「{node['label']}」({ROLE_HIERARCHY[role]['label']}) が、"
                    f"下位の「{pnode['label']}」({ROLE_HIERARCHY[prole]['label']}) 配下に接続されています。"
                )

        self.topology_errors = errors
        if hasattr(self, "err_banner"):
            if errors:
                self.lbl_err_banner.config(text=f"⚠ トポロジー構成エラー検知 ({len(errors)}件): {errors[0]}")
                self.err_banner.pack(fill=tk.X, before=self.main_frame)
            else:
                self.err_banner.pack_forget()
        return errors

    def auto_repair_topology(self):
        self._enforce_site_star_tree_parents(force_rebuild=True)
        self.validate_topology_structure()
        self._save_settings()
        self.reset_topology_layout()

    def open_topology_error_dialog(self):
        def build(win):
            win.title("トポロジー構成診断・エラー詳細")
            win.geometry("760x440")
            win.configure(bg="#111827")

            tk.Label(win, text="ルーター → L3 → L2 → バカHUB → 個人PC の階層ルールに基づく診断結果です。",
                     font=("Yu Gothic UI", 9, "bold"), fg="#F1C40F", bg="#111827").pack(anchor="w", padx=14, pady=(10, 6))

            txt = scrolledtext.ScrolledText(win, font=("Yu Gothic UI", 9), bg="#090D16", fg="#FF8A80", height=14)
            txt.pack(fill=tk.BOTH, expand=True, padx=14, pady=6)

            if self.topology_errors:
                for i, err in enumerate(self.topology_errors, 1):
                    txt.insert(tk.END, f"{i}. {err}\n\n")
            else:
                txt.config(fg="#A3BE8C")
                txt.insert(tk.END, "現在、トポロジー構成に階層エラーはありません。")

            def fix_now():
                self.auto_repair_topology()
                win.destroy()
                messagebox.showinfo("自動修復完了", "階層ルールに基づき上位接続先を再構成しました。")

            bf = tk.Frame(win, bg="#111827", pady=8)
            bf.pack(fill=tk.X, padx=14)
            tk.Button(bf, text="🔧 階層ルールに従って自動修復・再整列する", command=fix_now, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT)
            tk.Button(bf, text="閉じる", command=win.destroy, bg="#4B5262", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT)

        self._open_singleton_window("TOPO_ERRORS", build)

    # =========================================================================
    # VLAN・IPセグメント初期データ ＆ IPからのVLAN自動判定
    # =========================================================================
    # =========================================================================
    # カスタム背景 ＆ エリア管理（機器一覧データと自動リンク）
    # =========================================================================
    def _attach_treeview_sort(self, tv, col_types=None):
        """
        任意の ttk.Treeview に全列ヘッダークリック昇降順ソートを付与する汎用ヘルパー。
        col_types: {col_id: "ip" | "port" | "speed" | "vlan" | "num" | "str"}
        """
        col_types = col_types or {}
        base_headings = {c: tv.heading(c, "text") for c in tv["columns"]}
        state = {"col": None, "rev": False}

        def make_key(val_str, ctype):
            s = str(val_str or "").strip()
            if ctype == "ip":
                m = re.search(r"(\d+)\.(\d+)\.(\d+)\.(\d+)", s)
                if m:
                    return (0, tuple(int(g) for g in m.groups()), s.lower())
                return (1, (999, 999, 999, 999), s.lower())
            if ctype == "port":
                nums = [int(x) for x in re.findall(r"\d+", s)]
                return (0 if nums else 1, tuple(nums), s.lower())
            if ctype == "speed":
                m = re.search(r"([\d.]+)\s*([GMK])?", s, re.IGNORECASE)
                if m:
                    v = float(m.group(1))
                    unit = (m.group(2) or "").upper()
                    if unit == "G":
                        v *= 1000.0
                    elif unit == "K":
                        v /= 1000.0
                    return (0, v, s.lower())
                return (1, -1.0, s.lower())
            if ctype == "vlan" or ctype == "num":
                m = re.search(r"(\d+)", s)
                if m:
                    return (0, int(m.group(1)), s.lower())
                return (1, 999999, s.lower())
            return (0 if s else 1, s.lower())

        def sort_col(c):
            if state["col"] == c:
                state["rev"] = not state["rev"]
            else:
                state["col"] = c
                state["rev"] = False
            ctype = col_types.get(c, "str")
            rows = [(tv.set(iid, c), iid) for iid in tv.get_children("")]
            rows.sort(key=lambda x: make_key(x[0], ctype), reverse=state["rev"])
            for idx, (_, iid) in enumerate(rows):
                tv.move(iid, "", idx)
            for col_id in tv["columns"]:
                arrow = (" ▼" if state["rev"] else " ▲") if col_id == c else ""
                tv.heading(col_id, text=base_headings.get(col_id, col_id) + arrow)

        def _on_hdr_dclick_sort(event):
            if getattr(tv, "_m61733_wired", False):
                return
            if tv.identify_region(event.x, event.y) == "heading":
                cid = tv.identify_column(event.x)
                if cid and cid.startswith("#"):
                    idx = int(cid[1:]) - 1
                    dcols = tv["displaycolumns"]
                    cur_d = list(tv["columns"]) if (not dcols or dcols == ("#all",)) else list(dcols)
                    if 0 <= idx < len(cur_d):
                        col_id = cur_d[idx]
                        if col_id in ("chk", "vis"):
                            return "break"
                        sort_col(col_id)
                        return "break"
        tv.bind("<Double-Button-1>", _on_hdr_dclick_sort, add="+")

    def _move_treeview_column(self, tv, col_id, direction, order_save_key=None):
        """指定列（col_id）を左(-1)または右(+1)へ入れ替え、保存・反映する。"""
        dcols = tv["displaycolumns"]
        cols_cur = list(tv["columns"]) if (not dcols or dcols == ("#all",)) else list(dcols)
        if col_id not in cols_cur:
            return
        idx = cols_cur.index(col_id)
        new_idx = idx + int(direction)
        if not (0 <= new_idx < len(cols_cur)):
            return
        cols_cur[idx], cols_cur[new_idx] = cols_cur[new_idx], cols_cur[idx]
        tv.configure(displaycolumns=cols_cur)
        tv.update_idletasks()
        if order_save_key:
            if not hasattr(self, "_tv_col_orders"):
                self._tv_col_orders = {}
            self._tv_col_orders[order_save_key] = list(cols_cur)
            try:
                self._save_settings()
            except Exception:
                pass

    def _attach_treeview_column_move_controls(self, parent_frame, tv, headers_map, order_save_key=None):
        """表操作バーに「クリック選択列表示」と「← / →」の列入れ替えボタンを追加する（プルダウン不使用）。"""
        cols_list = list(tv["columns"])
        default_col = "label" if "label" in cols_list else (cols_list[1] if len(cols_list) > 1 else cols_list[0])
        sel_col_var = tk.StringVar(value=default_col)

        lbl_sel = tk.Label(
            parent_frame,
            text=f"選択列: {headers_map.get(default_col, default_col)}",
            fg="#38BDF8", bg=parent_frame.cget("bg"), font=("Yu Gothic UI", 8, "bold")
        )
        lbl_sel.pack(side=tk.LEFT, padx=(6, 4))
        tv._m61733_sel_lbl = lbl_sel
        tv._m61733_headers = dict(headers_map or {})
        tv._m61733_sel_var = sel_col_var
        tv._selected_move_col = default_col

        def _apply_col_selection(cid):
            if not cid:
                return
            tv._selected_move_col = cid
            sel_col_var.set(cid)
            hmap = getattr(tv, "_m61733_headers", {}) or headers_map
            lbl = getattr(tv, "_m61733_sel_lbl", None) or lbl_sel
            try:
                if lbl and lbl.winfo_exists():
                    lbl.config(text=f"選択列: {hmap.get(cid, cid)}")
            except Exception:
                pass

        tv._m61733_apply_sel_col = _apply_col_selection

        def _sync_from_tv_click(evt=None):
            if evt is not None and tv.identify_region(evt.x, evt.y) == "heading":
                c_id = tv.identify_column(evt.x)
                if c_id and c_id.startswith("#"):
                    c_idx = int(c_id[1:]) - 1
                    dcols = tv["displaycolumns"]
                    cur_d = list(tv["columns"]) if (not dcols or dcols == ("#all",)) else list(dcols)
                    if 0 <= c_idx < len(cur_d):
                        cid = cur_d[c_idx]
                        _apply_col_selection(cid)
                        tv.after(15, lambda c=cid: _apply_col_selection(c))

        tv.bind("<ButtonPress-1>", _sync_from_tv_click, add="+")

        def _shift_col(delta):
            cid = getattr(tv, "_selected_move_col", None) or sel_col_var.get()
            if cid:
                self._move_treeview_column(tv, cid, delta, order_save_key=order_save_key)

        tk.Button(
            parent_frame, text="←", command=lambda: _shift_col(-1),
            bg="#334155", fg="#FFFFFF", font=("Yu Gothic UI", 8, "bold"),
            relief=tk.FLAT, padx=7, pady=2, cursor="hand2"
        ).pack(side=tk.LEFT, padx=1)
        tk.Button(
            parent_frame, text="→", command=lambda: _shift_col(1),
            bg="#334155", fg="#FFFFFF", font=("Yu Gothic UI", 8, "bold"),
            relief=tk.FLAT, padx=7, pady=2, cursor="hand2"
        ).pack(side=tk.LEFT, padx=1)

    def _attach_treeview_column_dnd(self, tv, order_save_key=None):
        """Treeview の縦列ヘッダーをドラッグ＆ドロップで並び替え可能にする（確実に列を入れ替え）。"""
        dnd_state = {"col": None, "press_x": 0, "moved": False}

        def _get_disp_cols():
            dcols = tv["displaycolumns"]
            if not dcols or dcols == ("#all",):
                return list(tv["columns"])
            return list(dcols)

        def _col_index_from_x(x_coord):
            cols_cur = _get_disp_cols()
            c_id = tv.identify_column(x_coord)
            if c_id and c_id.startswith("#"):
                idx = int(c_id[1:]) - 1
                if 0 <= idx < len(cols_cur):
                    return idx
            # ヘッダ外や右端へドロップした場合のフォールバック位置計算
            cur_x = 0
            for i_c, col_id in enumerate(cols_cur):
                w_c = int(tv.column(col_id, "width") or 80)
                if x_coord < cur_x + w_c:
                    return i_c
                cur_x += w_c
            return len(cols_cur) - 1 if cols_cur else -1

        def _on_press(event):
            if tv.identify_region(event.x, event.y) == "heading":
                idx = _col_index_from_x(event.x)
                cols_cur = _get_disp_cols()
                if 0 <= idx < len(cols_cur):
                    dnd_state["col"] = cols_cur[idx]
                    dnd_state["press_x"] = event.x
                    dnd_state["moved"] = False

        def _on_motion(event):
            if dnd_state["col"] is None:
                return
            if abs(event.x - dnd_state["press_x"]) >= 4:
                dnd_state["moved"] = True
                try:
                    tv.configure(cursor="fleur")
                except Exception:
                    pass

        def _on_release(event):
            src_col = dnd_state["col"]
            was_moved = dnd_state["moved"]
            dnd_state["col"] = None
            dnd_state["moved"] = False
            try:
                tv.configure(cursor="")
            except Exception:
                pass
            if not was_moved or not src_col:
                return
            cols_cur = _get_disp_cols()
            if src_col not in cols_cur:
                return
            t_idx = _col_index_from_x(event.x)
            if 0 <= t_idx < len(cols_cur):
                dst_col = cols_cur[t_idx]
                if dst_col != src_col:
                    cols_cur.remove(src_col)
                    cols_cur.insert(t_idx, src_col)
                    tv.configure(displaycolumns=cols_cur)
                    tv.update_idletasks()
                    if order_save_key:
                        if not hasattr(self, "_tv_col_orders"):
                            self._tv_col_orders = {}
                        self._tv_col_orders[order_save_key] = list(cols_cur)
                        try:
                            self._save_settings()
                        except Exception:
                            pass
            return "break"

        tv.bind("<ButtonPress-1>", _on_press, add="+")
        tv.bind("<B1-Motion>", _on_motion, add="+")
        tv.bind("<ButtonRelease-1>", _on_release, add="+")

        # 行のドラッグ＆ドロップ並び替えも併設
        row_state = {"src_row": None, "dragging": False}

        def _on_row_press(event):
            if tv.identify_region(event.x, event.y) == "heading":
                row_state["src_row"] = None
                row_state["dragging"] = False
                return
            rid = tv.identify_row(event.y)
            if rid:
                row_state["src_row"] = rid
                row_state["dragging"] = True

        def _on_row_release(event):
            s_row = row_state["src_row"]
            is_rdrag = row_state["dragging"]
            row_state["src_row"] = None
            row_state["dragging"] = False
            if not is_rdrag or not s_row:
                return
            t_row = tv.identify_row(event.y)
            if t_row and t_row != s_row:
                kids = list(tv.get_children(""))
                if s_row in kids and t_row in kids:
                    tv.move(s_row, "", kids.index(t_row))

        tv.bind("<ButtonPress-1>", _on_row_press, add="+")
        tv.bind("<ButtonRelease-1>", _on_row_release, add="+")

    # =========================================================================
    # 親機器ID <-> ホスト名(IP) 変換ヘルパー（DEV_タイムスタンプ直表示を解消）
    # =========================================================================
    def format_parent_display(self, pid):
        if not pid:
            return ""
        n = self.nodes.get(pid)
        if not n:
            return pid
        ip = n.get("ip", "").strip()
        lbl = n.get("label", pid)
        if ip and ip != "WAN":
            return f"{lbl} ({ip}) [{pid}]"
        return f"{lbl} [{pid}]"

    def parse_parent_display(self, disp_str):
        s = (disp_str or "").strip()
        if not s:
            return ""
        m = re.search(r"\[([^\]]+)\]$", s)
        if m and m.group(1) in self.nodes:
            return m.group(1)
        if s in self.nodes:
            return s
        # IPまたはホスト名一致フォールバック
        for nid, n in self.nodes.items():
            if n.get("ip", "") == s or n.get("label", "") == s:
                return nid
        return ""

    def get_parent_display_choices(self, exclude_nid=None):
        choices = [""]
        for nid in self.nodes:
            if nid != exclude_nid:
                choices.append(self.format_parent_display(nid))
        return choices

    # =========================================================================
    # SW ファン・温度の安全オンデマンド取得 ＆ サマリー解析
    # =========================================================================
    def parse_env_summary(self, env_text):
        if not env_text:
            return ""
        # 温度抽出（例: 38C, 38 C, 38℃, Temperature: 42）
        temps = re.findall(r"(\d{2,3})\s*(?:°?C|℃|deg)", env_text, re.IGNORECASE)
        if not temps:
            temps = re.findall(r"temp(?:erature)?[^\d]{1,12}(\d{2,3})", env_text, re.IGNORECASE)
        valid_temps = [int(t) for t in temps if 10 <= int(t) <= 105]
        temp_str = f"{max(valid_temps)}℃" if valid_temps else ""

        low = env_text.lower()
        if any(k in low for k in ("fan fail", "fault", "critical", "not ok", "stopped", "error", "alarm")):
            fan_str = "FAN:異常!"
        elif any(k in low for k in ("fan", "normal", "ok", "good", "active", "green")):
            fan_str = "FAN:OK"
        else:
            fan_str = ""

        parts = [p for p in (temp_str, fan_str) if p]
        if parts:
            return "🌡 " + " / ".join(parts)
        return "🌡 取得済(正常)"

    def fetch_sw_env_async(self, nid):
        sw = self.nodes.get(nid)
        if not sw or not self.is_manageable_switch(nid):
            return
        sw["env_info"] = "🌡 取得中..."
        self.draw_view()

        def worker():
            try:
                vkey = self._get_vendor_key(sw.get("device_type", ""))
                vspec = VENDOR_COMMAND_MATRIX[vkey]
                env_cmd = "show environment all" if vkey == "cisco" else ("show hardware" if vkey == "apresia" else "show environment")
                with self._connect_node_with_fallback(sw) as conn:
                    try:
                        conn.enable()
                    except Exception:
                        pass
                    if vspec["paging_off"]:
                        conn.send_command_timing(vspec["paging_off"])
                    out = self._send_cmd_handle_paging(conn, env_cmd)
                summary = self.parse_env_summary(out)
                sw["env_info"] = f"{summary} ({time.strftime('%H:%M')})"
                self._save_settings()
            except Exception:
                sw["env_info"] = "🌡 取得失敗"
            self.root.after(0, self.draw_view)

        threading.Thread(target=worker, daemon=True).start()

    def get_area2_choices(self):
        base = ["Zone-A", "Zone-B", "Floor-1", "Floor-2"]
        for n in self.nodes.values():
            a2 = (n.get("area2") or "").strip()
            if a2 and a2 not in base:
                base.append(a2)
        return base

    def get_area_def_by_name(self, aname):
        for ad in self.area_defs:
            if ad["name"] == aname:
                return ad
        return None

    def compute_area_rect(self, aname, visible_nodes, precomputed_nodes=None, size_cache=None):
        """
        エリアのカスタム座標(x1,y1,x2,y2)があればそれを返し、
        未設定ならリンクしている機器のバウンディングボックスから高速計算する。
        """
        adef = self.get_area_def_by_name(aname)
        if adef and adef.get("x1") is not None and adef.get("x2") is not None:
            return float(adef["x1"]), float(adef["y1"]), float(adef["x2"]), float(adef["y2"])

        anodelist = precomputed_nodes if precomputed_nodes is not None else [
            nd for nid, nd in visible_nodes.items() if nid != "WWW_CLOUD" and self.infer_area_for_node(nd) == aname
        ]
        if not anodelist:
            return None
        xs1, ys1, xs2, ys2 = [], [], [], []
        for nd in anodelist:
            bw, bh = size_cache[nd["id"]] if (size_cache and nd.get("id") in size_cache) else self._calc_node_card_size(nd)
            xs1.append(nd["x"] - bw / 2.0)
            xs2.append(nd["x"] + bw / 2.0)
            ys1.append(nd["y"] - bh / 2.0)
            ys2.append(nd["y"] + bh / 2.0)
        return min(xs1) - 34.0, min(ys1) - 46.0, max(xs2) + 34.0, max(ys2) + 28.0

    def _init_default_areas(self):
        self.area_defs = [
        ]

    def ensure_area_defined(self, area_name):
        nm = (area_name or "").strip()
        if not nm:
            return
        if any(a["name"] == nm for a in self.area_defs):
            return
        palette = [
            ("#1B2E26", "#58D68D"),
            ("#1A2634", "#5DADE2"),
            ("#2B251B", "#F5B041"),
            ("#271E30", "#AF7AC5"),
            ("#2E1D22", "#EC7063"),
            ("#1B2C2E", "#48C9B0"),
        ]
        fill_c, out_c = palette[len(self.area_defs) % len(palette)]
        self.area_defs.append({"name": nm, "keyword": nm, "fill": fill_c, "outline": out_c, "locked": False, "x1": None, "y1": None, "x2": None, "y2": None})

    def get_area_choices(self):
        base = []
        for ad in self.area_defs:
            if ad["name"] not in base:
                base.append(ad["name"])
        for n in self.nodes.values():
            a = (n.get("area") or "").strip()
            if a and a not in base:
                base.append(a)
        return base

    def _reload_bg_image(self):
        self._bg_photo_raw = None
        self._bg_photo_ref = None
        p = (self.bg_config.get("image_path") or "").strip()
        if p and os.path.exists(p):
            try:
                self._bg_photo_raw = tk.PhotoImage(file=p)
                self._bg_photo_ref = self._bg_photo_raw
            except Exception:
                self._bg_photo_raw = None
                self._bg_photo_ref = None

    def infer_area_for_node(self, node):
        explicit = (node.get("area") or "").strip()
        if explicit:
            return explicit
        text = f"{node.get('label', '')} {node.get('memo', '')} {node.get('vlan', '')}".upper()
        for adef in self.area_defs:
            kws = [k.strip().upper() for k in adef.get("keyword", "").split(",") if k.strip()]
            if any(k in text for k in kws):
                return adef["name"]
        return ""

    def auto_link_nodes_to_areas(self, overwrite=False):
        linked_cnt = 0
        for nid, node in self.nodes.items():
            if nid in ("WWW_CLOUD",):
                continue
            if not overwrite and (node.get("area") or "").strip():
                continue
            text = f"{node.get('label', '')} {node.get('memo', '')} {node.get('vlan', '')}".upper()
            matched = ""
            for adef in self.area_defs:
                kws = [k.strip().upper() for k in adef.get("keyword", "").split(",") if k.strip()]
                if any(k in text for k in kws):
                    matched = adef["name"]
                    break
            if matched:
                node["area"] = matched
                linked_cnt += 1
        self._save_settings()
        self.draw_view()
        return linked_cnt

    def generate_areas_from_device_list(self):
        added = 0
        existing_names = {a["name"] for a in self.area_defs}
        for nid, node in self.nodes.items():
            if nid in ("CORE_PC", "WWW_CLOUD") or node.get("hidden", False):
                continue
            cand_area = (node.get("area") or "").strip()
            if not cand_area:
                memo = (node.get("memo") or "").strip()
                if memo:
                    cand_area = memo.split()[0][:18]
                else:
                    cand_area = self.infer_area_for_node(node)
            if cand_area:
                node["area"] = cand_area
                if cand_area not in existing_names:
                    self.ensure_area_defined(cand_area)
                    existing_names.add(cand_area)
                    added += 1
        self._save_settings()
        self.draw_view()
        return added

    def auto_layout_by_area(self):
        self.reset_topology_layout()

    def open_bg_area_settings_window(self):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - 背景・エリア設定")
            win.geometry("820x620")
            win.configure(bg="#111827")

            bg_box = tk.LabelFrame(win, text=" トポロジー背景カスタマイズ ", font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B", padx=10, pady=8)
            bg_box.pack(fill=tk.X, padx=12, pady=(10, 6))

            r1 = tk.Frame(bg_box, bg="#1E293B")
            r1.pack(fill=tk.X, pady=3)
            tk.Label(r1, text="背景色 (HEX):", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_bgcol = tk.Entry(r1, width=10, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_bgcol.insert(0, self.bg_config.get("bg_color", "#0F172A"))
            ent_bgcol.pack(side=tk.LEFT, padx=6, ipady=2)

            for preset_name, pcol in [("ダーク(既定)", "#0F172A"), ("ネイビー", "#121B28"), ("スレート", "#1F242D"), ("ブラック", "#0D0F12")]:
                tk.Button(r1, text=preset_name, command=lambda c=pcol: (ent_bgcol.delete(0, tk.END), ent_bgcol.insert(0, c)),
                          bg=pcol, fg="white", font=("Yu Gothic UI", 7), relief=tk.RIDGE, padx=6).pack(side=tk.LEFT, padx=2)

            r2 = tk.Frame(bg_box, bg="#1E293B")
            r2.pack(fill=tk.X, pady=4)
            tk.Label(r2, text="背景画像 (PNG/GIF):", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_img = tk.Entry(r2, width=42, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_img.insert(0, self.bg_config.get("image_path", ""))
            ent_img.pack(side=tk.LEFT, padx=6, ipady=2)

            def browse_img():
                p = filedialog.askopenfilename(parent=win, title="背景画像を選択 (PNG / GIF)", filetypes=[("PNG / GIF", "*.png *.gif"), ("All files", "*.*")])
                if p:
                    ent_img.delete(0, tk.END)
                    ent_img.insert(0, p)

            tk.Button(r2, text="参照...", command=browse_img, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8).pack(side=tk.LEFT, padx=2)
            tk.Button(r2, text="クリア", command=lambda: ent_img.delete(0, tk.END), bg="#7E2222", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=6).pack(side=tk.LEFT, padx=2)

            r3 = tk.Frame(bg_box, bg="#1E293B")
            r3.pack(fill=tk.X, pady=3)
            var_show_img = tk.BooleanVar(value=self.bg_config.get("show_image", True))
            var_show_areas = tk.BooleanVar(value=self.bg_config.get("show_areas", True))
            var_show_grid = tk.BooleanVar(value=self.bg_config.get("show_grid", True))
            for lbl, var in [("背景画像を表示", var_show_img), ("エリア枠(ゾーン)を表示", var_show_areas), ("方眼グリッドを表示 (50台未満)", var_show_grid)]:
                tk.Checkbutton(r3, text=lbl, variable=var, bg="#1E293B", fg="#ECEFF4", selectcolor="#334155",
                               activebackground="#1E293B", activeforeground="white", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT, padx=8)

            def apply_bg_settings():
                c_val = ent_bgcol.get().strip() or "#0F172A"
                if not c_val.startswith("#"):
                    c_val = "#" + c_val
                self.bg_config["bg_color"] = c_val
                self.bg_config["image_path"] = ent_img.get().strip()
                self.bg_config["show_image"] = var_show_img.get()
                self.bg_config["show_areas"] = var_show_areas.get()
                self.bg_config["show_grid"] = var_show_grid.get()
                self._reload_bg_image()
                self.canvas.configure(bg=c_val)
                self._save_settings()
                self.draw_view()

            tk.Button(r3, text="✔ 背景設定を反映", command=apply_bg_settings, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=12, pady=3).pack(side=tk.RIGHT)

            area_box = tk.LabelFrame(win, text=" エリア定義 ＆ 機器一覧データとの自動リンク ", font=("Yu Gothic UI", 9, "bold"), fg="#EBCB8B", bg="#1E293B", padx=10, pady=8)
            area_box.pack(fill=tk.BOTH, expand=True, padx=12, pady=(4, 10))

            a_form = tk.Frame(area_box, bg="#1E293B")
            a_form.pack(fill=tk.X, pady=(0, 6))
            tk.Label(a_form, text="エリア名:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_aname = tk.Entry(a_form, width=16, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_aname.pack(side=tk.LEFT, padx=4, ipady=2)

            tk.Label(a_form, text="リンクKW(カンマ区切):", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_akw = tk.Entry(a_form, width=22, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_akw.pack(side=tk.LEFT, padx=4, ipady=2)

            def _pick_palette_color(target_entry, swatch_btn, title_txt):
                cur_c = target_entry.get().strip() or "#1B2E26"
                if not cur_c.startswith("#"):
                    cur_c = "#" + cur_c
                picked = colorchooser.askcolor(color=cur_c, title=title_txt, parent=win)
                if picked and picked[1]:
                    hx = picked[1].upper()
                    target_entry.delete(0, tk.END)
                    target_entry.insert(0, hx)
                    try:
                        swatch_btn.configure(bg=hx)
                    except Exception:
                        pass

            def _sync_swatch_from_entry(target_entry, swatch_btn):
                v_c = target_entry.get().strip()
                if v_c and not v_c.startswith("#"):
                    v_c = "#" + v_c
                if v_c:
                    try:
                        swatch_btn.configure(bg=v_c)
                    except Exception:
                        pass

            tk.Label(a_form, text="塗色:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_afill = tk.Entry(a_form, width=8, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_afill.insert(0, "#1B2E26")
            ent_afill.pack(side=tk.LEFT, padx=(3, 1), ipady=2)
            btn_fill_swatch = tk.Button(
                a_form, text="🎨", width=2, bg="#1B2E26", fg="#FFFFFF",
                font=("Yu Gothic UI", 8, "bold"), relief=tk.RIDGE, cursor="hand2"
            )
            btn_fill_swatch.configure(command=lambda: _pick_palette_color(ent_afill, btn_fill_swatch, "エリア塗色（背景）を選択"))
            btn_fill_swatch.pack(side=tk.LEFT, padx=(0, 4))
            ent_afill.bind("<KeyRelease>", lambda e: _sync_swatch_from_entry(ent_afill, btn_fill_swatch))

            tk.Label(a_form, text="枠色:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_aout = tk.Entry(a_form, width=8, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_aout.insert(0, "#58D68D")
            ent_aout.pack(side=tk.LEFT, padx=(3, 1), ipady=2)
            btn_out_swatch = tk.Button(
                a_form, text="🎨", width=2, bg="#58D68D", fg="#0B1120",
                font=("Yu Gothic UI", 8, "bold"), relief=tk.RIDGE, cursor="hand2"
            )
            btn_out_swatch.configure(command=lambda: _pick_palette_color(ent_aout, btn_out_swatch, "エリア枠色を選択"))
            btn_out_swatch.pack(side=tk.LEFT, padx=(0, 4))
            ent_aout.bind("<KeyRelease>", lambda e: _sync_swatch_from_entry(ent_aout, btn_out_swatch))

            tv_area = ttk.Treeview(area_box, columns=("name", "kw", "fill", "outline", "count"), show="headings", height=9)
            for c, h, w in [("name", "エリア名", 160), ("kw", "機器一覧リンクキーワード", 240), ("fill", "背景色", 85), ("outline", "枠色", 85), ("count", "リンク台数", 80)]:
                tv_area.heading(c, text=h)
                tv_area.column(c, width=w, anchor="center" if c in ("fill", "outline", "count") else "w")
            tv_area.pack(fill=tk.BOTH, expand=True, pady=4)
            self._attach_treeview_sort(tv_area, {"name": "str", "kw": "str", "fill": "str", "outline": "str", "count": "num"})

            def reload_areas():
                for it in tv_area.get_children():
                    tv_area.delete(it)
                for idx, adef in enumerate(self.area_defs):
                    cnt = sum(1 for n in self.nodes.values() if not n.get("hidden") and self.infer_area_for_node(n) == adef["name"])
                    tv_area.insert("", tk.END, iid=str(idx), values=(adef["name"], adef.get("keyword", ""), adef.get("fill", "#1A2634"), adef.get("outline", "#5DADE2"), f"{cnt} 台"))

            def on_area_sel(event):
                sel = tv_area.selection()
                if not sel:
                    return
                ad = self.area_defs[int(sel[0])]
                ent_aname.delete(0, tk.END); ent_aname.insert(0, ad["name"])
                ent_akw.delete(0, tk.END); ent_akw.insert(0, ad.get("keyword", ""))
                f_val = ad.get("fill", "#1A2634")
                o_val = ad.get("outline", "#5DADE2")
                ent_afill.delete(0, tk.END); ent_afill.insert(0, f_val)
                ent_aout.delete(0, tk.END); ent_aout.insert(0, o_val)
                _sync_swatch_from_entry(ent_afill, btn_fill_swatch)
                _sync_swatch_from_entry(ent_aout, btn_out_swatch)

            tv_area.bind("<<TreeviewSelect>>", on_area_sel)

            def add_upd_area():
                nm = ent_aname.get().strip()
                if not nm:
                    messagebox.showwarning("入力不足", "エリア名を入力してください。", parent=win)
                    return
                kw = ent_akw.get().strip() or nm
                fl = ent_afill.get().strip() or "#1A2634"
                ol = ent_aout.get().strip() or "#5DADE2"
                for ad in self.area_defs:
                    if ad["name"] == nm:
                        ad["keyword"], ad["fill"], ad["outline"] = kw, fl, ol
                        break
                else:
                    self.area_defs.append({"name": nm, "keyword": kw, "fill": fl, "outline": ol})
                self._save_settings()
                reload_areas()
                self.draw_view()

            def del_area():
                sel = tv_area.selection()
                if not sel:
                    return
                del self.area_defs[int(sel[0])]
                self._save_settings()
                reload_areas()
                self.draw_view()

            def run_link_from_list():
                added = self.generate_areas_from_device_list()
                linked = self.auto_link_nodes_to_areas(overwrite=False)
                reload_areas()
                messagebox.showinfo("リンク完了", f"機器一覧の情報をもとにエリアを同期しました。\n新規エリア生成: {added}件 / 追加リンク: {linked}台", parent=win)

            def run_relink_all():
                linked = self.auto_link_nodes_to_areas(overwrite=True)
                reload_areas()
                messagebox.showinfo("再リンク完了", f"キーワード条件で {linked} 台の機器をエリアへ再リンクしました。", parent=win)

            def run_area_layout():
                apply_bg_settings()
                self.auto_layout_by_area()
                reload_areas()

            ab = tk.Frame(area_box, bg="#1E293B", pady=4)
            ab.pack(fill=tk.X)
            tk.Button(ab, text="＋ エリア追加/更新", command=add_upd_area, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.LEFT, padx=2)
            tk.Button(ab, text="✕ 削除", command=del_area, bg="#C0392B", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8, pady=4).pack(side=tk.LEFT, padx=2)
            tk.Button(ab, text="🔗 機器一覧からエリア自動生成＆リンク", command=run_link_from_list, bg="#2E7D7B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.LEFT, padx=6)
            tk.Button(ab, text="↻ KWで全機器再リンク", command=run_relink_all, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8, pady=4).pack(side=tk.LEFT, padx=2)


            reload_areas()

        self._open_singleton_window("BG_AREA_SETTINGS", build)

    def _init_default_vlan_segments(self):
        self.vlan_segments = [
        ]

    def resolve_vlan_by_ip(self, ip_addr, site_hint=""):
        ip = (ip_addr or "").strip()
        if not ip:
            return "00", "VLAN00", "VLAN 00"
        ip_int = self._ip_to_int(ip)
        sh = (site_hint or "").strip()

        def _match_seg(seg):
            rng_s = (seg.get("ip_range") or "").strip()
            if rng_s:
                kind, _ = self._parse_ip_range_or_prefix(rng_s)
                if kind == "range" and ip_int is not None:
                    lo_i, hi_i = _
                    if lo_i <= ip_int <= hi_i:
                        return True
            pref = (seg.get("prefix") or "").strip()
            if pref:
                kind, norm_p = self._parse_ip_range_or_prefix(pref)
                if kind == "range" and ip_int is not None:
                    if _[0] <= ip_int <= _[1]:
                        return True
                elif norm_p and ip.startswith(norm_p):
                    return True
            parts = ip.split(".")
            if len(parts) == 4:
                oct3 = parts[2]
                o3 = (seg.get("octet3") or "").strip()
                if not pref and not rng_s and o3 and o3 == oct3:
                    return True
            return False

        if sh:
            for seg in self.vlan_segments:
                if (seg.get("site") or "").strip() == sh and _match_seg(seg):
                    vid = seg.get("vlan_id") or "00"
                    vname = seg.get("vlan_name") or f"VLAN{vid}"
                    desc = seg.get("desc") or (seg.get("site") or "")
                    lbl = f"VLAN {vid}" + (f" ({desc})" if desc else "")
                    return vid, vname, lbl

        for seg in self.vlan_segments:
            if _match_seg(seg):
                vid = seg.get("vlan_id") or "00"
                vname = seg.get("vlan_name") or f"VLAN{vid}"
                desc = seg.get("desc") or (seg.get("site") or "")
                lbl = f"VLAN {vid}" + (f" ({desc})" if desc else "")
                return vid, vname, lbl

        return "00", "VLAN00", "VLAN 00"

    def recalculate_all_nodes_vlan(self):
        for nid, node in self.nodes.items():
            if nid == "WWW_CLOUD":
                continue
            ip = node.get("ip", "").strip()
            vid, vname, vlbl = self.resolve_vlan_by_ip(ip)
            node["vlan_id"] = vid
            node["vlan_name"] = vname
            node["vlan"] = vlbl
        self._save_settings()
        self.draw_view()

    def _detect_local_network(self):
        try:
            hostname = socket.gethostname()
            ip = socket.gethostbyname(hostname)
            self.local_ip = ip
            octets = ip.split(".")
            if len(octets) == 4:
                self.local_subnet_prefix = f"{octets[0]}.{octets[1]}.{octets[2]}."
            _, _, vlan_desc = self.resolve_vlan_by_ip(ip)
            gw = f"{octets[0]}.{octets[1]}.{octets[2]}.1" if len(octets) == 4 else "-"

            self.local_link_mbps = self._get_nic_link_speed_mbps()
            self.local_info_text = f"Connected: [NIC {int(self.local_link_mbps)}Mbps] Local IP: {ip} ({vlan_desc}) | GW: {gw}"
            if "CORE_PC" not in self.nodes:
                self.nodes["CORE_PC"] = {
                    "id": "CORE_PC", "label": "Local Host", "ip": ip,
                    "dns": hostname, "mac": "", "port": "LOCAL", "vlan": vlan_desc,
                    "role": "CORE_PC", "hidden": False,
                    "username": "", "password": "", "device_type": "", "vlan_id": "00", "vlan_name": "VLAN00",
                    "parent": "", "memo": "Management Terminal", "x": 320.0, "y": 420.0,
                    "status": "ONLINE", "rtt_ms": 0.1, "loss_pct": 0, "speed_mbps": self.local_link_mbps, "history": []
                }
        except Exception:
            self.local_info_text = "Connected: Local PC"

    def _get_nic_link_speed_mbps(self):
        try:
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command",
                 "(Get-NetAdapter | Where-Object {$_.Status -eq 'Up'} | Select-Object -First 1).LinkSpeed"],
                capture_output=True, timeout=3, startupinfo=si
            )
            out = res.stdout.decode("utf-8", errors="ignore").strip()
            if "Gbps" in out:
                return float(re.findall(r"[\d.]+", out)[0]) * 1000.0
            if "Mbps" in out:
                return float(re.findall(r"[\d.]+", out)[0])
        except Exception:
            pass
        return 1000.0

    # =========================================================================
    # 上部ツールバー
    # =========================================================================
    def _build_top_bar(self):
        self.top_bar = tk.Frame(self.root, bg="#0B1120", height=45)
        self.top_bar.pack(fill=tk.X)
        self.top_bar.pack_propagate(False)

        left_box = tk.Frame(self.top_bar, bg="#0B1120")
        left_box.pack(side=tk.LEFT, padx=10)
        self._top_logo_photo = None
        for _lname in ("minet_logo.png", "minet_logo.gif"):
            _lp = get_resource_path(_lname)
            if _lp and os.path.exists(_lp):
                try:
                    target_h = 41
                    try:
                        from PIL import Image, ImageTk
                        pil_img = Image.open(_lp).convert("RGBA")
                        pw, ph = pil_img.size
                        if ph > 0:
                            new_w = max(1, int(round(pw * (target_h / float(ph)))))
                            new_w = min(new_w, 340)
                            pil_img = pil_img.resize((new_w, target_h), Image.Resampling.LANCZOS)
                            self._top_logo_photo = ImageTk.PhotoImage(pil_img)
                            break
                    except Exception:
                        pass
                    _raw_l = tk.PhotoImage(file=_lp)
                    _h = _raw_l.height()
                    if _h > target_h:
                        _scale = max(1, int(round(_h / float(target_h))))
                        if _scale > 1:
                            _raw_l = _raw_l.subsample(_scale, _scale)
                    elif _h > 0 and _h < target_h:
                        _z = max(2, int(round(target_h / float(_h))))
                        _raw_l = _raw_l.zoom(_z, _z)
                    self._top_logo_photo = _raw_l
                    break
                except Exception:
                    self._top_logo_photo = None

        if self._top_logo_photo is not None:
            lbl_logo = tk.Label(left_box, image=self._top_logo_photo, bg="#0B1120", cursor="hand2")
            lbl_logo.pack(side=tk.LEFT, pady=1)
        else:
            lbl_logo = tk.Label(left_box, text="MiNet", font=("Segoe UI", 14, "bold"), fg="#FFFFFF", bg="#0B1120", cursor="hand2")
            lbl_logo.pack(side=tk.LEFT)

        lbl_ver = tk.Label(left_box, text=f"ver{APP_VERSION}", font=("Consolas", 8, "bold"), fg="#EBCB8B", bg="#0B1120", cursor="hand2")
        lbl_ver.pack(side=tk.LEFT, padx=(6, 8), pady=(2, 0))

        lbl_logo.bind("<Button-1>", self._on_logo_click)
        lbl_ver.bind("<Button-1>", self._on_logo_click)

        self.lbl_updated = tk.Label(left_box, text="最終更新: --:--:--", font=("Yu Gothic UI", 8), fg="#9AA5B4", bg="#0B1120")
        self.lbl_updated.pack(side=tk.LEFT, pady=(2, 0))

        self.btn_container = tk.Frame(self.top_bar, bg="#0B1120")
        self.btn_container.pack(side=tk.RIGHT, padx=10)
        self._rebuild_toolbar_buttons()

    def _on_logo_click(self, event=None):
        now = time.perf_counter()
        if now - self._logo_last_click_time > 2.5:
            self._logo_click_count = 0
        self._logo_last_click_time = now
        self._logo_click_count += 1
        if self._logo_click_count >= 33:
            self._logo_click_count = 0
            self.open_easter_egg_kong_game()

    def open_easter_egg_kong_game(self):
        """
        初代アーケード版(1981)を忠実リスペクトした全4ステージ完全版：
        STAGE 1 (25m 鉄骨＆樽＆ハンマー)
        STAGE 2 (Sample Topology)
        STAGE 3 (75m エレベーター＆スプリング)
        STAGE 4 (100m ファイナル・リベット8本外し＆コング落下エンディング)
        ※外部画像素材・音源ファイル不要（Canvasドット絵描画 ＋ winsound 8bit効果音）
        """
        def build(win):
            win.title("🦍 KONG CLIMB 1981 COMPLETE (全4ステージ・8bit音源)")
            win.geometry("680x600")
            win.configure(bg="#050608")
            win.resizable(False, False)

            sound_on = tk.BooleanVar(value=True)

            def play_sfx(notes):
                if not sound_on.get() or not HAS_WINSOUND:
                    return
                def _worker():
                    for freq, dur in notes:
                        try:
                            if freq <= 0:
                                time.sleep(dur / 1000.0)
                            else:
                                winsound.Beep(int(max(37, min(32000, freq))), int(max(15, dur)))
                        except Exception:
                            break
                threading.Thread(target=_worker, daemon=True).start()

            hdr = tk.Frame(win, bg="#11131A", pady=5, padx=10)
            hdr.pack(fill=tk.X)
            lbl_hud = tk.Label(hdr, text="1UP 000000  HIGH 005000  BONUS 5000  L=01  ♥ ♥ ♥",
                               font=("Consolas", 10, "bold"), fg="#F1C40F", bg="#11131A")
            lbl_hud.pack(side=tk.LEFT)
            tk.Checkbutton(hdr, text="🔊 8bit音", variable=sound_on, bg="#11131A", fg="#69F0AE",
                           selectcolor="#1F2430", activebackground="#11131A", activeforeground="#69F0AE",
                           font=("Yu Gothic UI", 8, "bold")).pack(side=tk.RIGHT)

            cv = tk.Canvas(win, width=660, height=520, bg="#000000", highlightthickness=0)
            cv.pack(padx=10, pady=(4, 2))

            tk.Label(win, text="[←/→]移動  [↑/↓]はしご  [Space]ジャンプ  [R]リトライ  [1〜4]ステージ選択",
                     font=("Yu Gothic UI", 8), fg="#9AA5B4", bg="#050608").pack(pady=(0, 4))

            def make_stage_data(st_num):
                if st_num == 1:
                    return {
                        "name": "25m (STEEL BEAMS)",
                        "platforms": [
                            (20, 480, 640, 494, 0.0),
                            (20, 395, 590, 409, -0.02),
                            (70, 310, 640, 324, 0.02),
                            (20, 225, 590, 239, -0.02),
                            (70, 140, 640, 154, 0.01),
                            (220, 68, 420, 82, 0.0),
                        ],
                        "ladders": [
                            (540, 395, 480), (260, 395, 480),
                            (120, 310, 395), (340, 310, 395),
                            (530, 225, 310), (240, 225, 310),
                            (130, 140, 225), (460, 140, 225),
                            (370, 68, 140),
                        ],
                        "hammers": [(105, 365), (490, 195)],
                        "conveyors": [], "elevators": [], "rivets": [],
                        "kong_pos": (110, 114), "lady_pos": (290, 48),
                        "goal_rect": (220, 30, 420, 74), "start": (70.0, 464.0),
                    }
                if st_num == 2:
                    return {
                        "name": "50m (PIE FACTORY)",
                        "platforms": [
                            (20, 480, 640, 494, 0.0), (20, 390, 640, 404, 0.0),
                            (20, 300, 640, 314, 0.0), (20, 210, 640, 224, 0.0),
                            (20, 125, 640, 139, 0.0), (230, 58, 430, 72, 0.0),
                        ],
                        "ladders": [
                            (110, 390, 480), (540, 390, 480), (220, 300, 390), (440, 300, 390),
                            (100, 210, 300), (560, 210, 300), (200, 125, 210), (460, 125, 210),
                            (330, 58, 125),
                        ],
                        "hammers": [(330, 360), (330, 180)],
                        "conveyors": [(1, 1.3), (2, -1.5), (3, 1.4)],
                        "elevators": [], "rivets": [],
                        "kong_pos": (120, 100), "lady_pos": (300, 38),
                        "goal_rect": (230, 20, 430, 64), "start": (60.0, 464.0),
                    }
                if st_num == 3:
                    return {
                        "name": "75m (ELEVATORS)",
                        "platforms": [
                            (20, 480, 260, 494, 0.0), (400, 480, 640, 494, 0.0),
                            (20, 360, 190, 374, 0.0), (270, 340, 390, 354, 0.0), (470, 360, 640, 374, 0.0),
                            (20, 230, 190, 244, 0.0), (470, 230, 640, 244, 0.0),
                            (20, 135, 640, 149, 0.0), (250, 62, 430, 76, 0.0),
                        ],
                        "ladders": [
                            (70, 360, 480), (580, 360, 480), (80, 230, 360), (570, 230, 360),
                            (110, 135, 230), (540, 135, 230), (350, 62, 135),
                        ],
                        "hammers": [(330, 310)], "conveyors": [],
                        "elevators": [
                            {"x": 225.0, "y": 440.0, "vy": -1.6, "min_y": 170.0, "max_y": 465.0, "w": 56},
                            {"x": 430.0, "y": 210.0, "vy": 1.6,  "min_y": 170.0, "max_y": 465.0, "w": 56},
                        ],
                        "rivets": [], "kong_pos": (110, 110), "lady_pos": (310, 42),
                        "goal_rect": (250, 20, 430, 68), "start": (60.0, 464.0),
                    }
                return {
                    "name": "100m (FINAL RIVETS!)",
                    "platforms": [
                        (30, 480, 630, 494, 0.0), (50, 390, 610, 404, 0.0),
                        (70, 300, 590, 314, 0.0), (90, 210, 570, 224, 0.0),
                        (120, 125, 540, 139, 0.0), (250, 58, 410, 72, 0.0),
                    ],
                    "ladders": [
                        (70, 390, 480), (590, 390, 480), (330, 390, 480),
                        (90, 300, 390), (570, 300, 390),
                        (110, 210, 300), (550, 210, 300), (330, 210, 300),
                        (140, 125, 210), (520, 125, 210),
                    ],
                    "hammers": [(330, 270), (160, 180)], "conveyors": [], "elevators": [],
                    "rivets": [
                        {"x": 195, "y": 390, "alive": True}, {"x": 465, "y": 390, "alive": True},
                        {"x": 195, "y": 300, "alive": True}, {"x": 465, "y": 300, "alive": True},
                        {"x": 195, "y": 210, "alive": True}, {"x": 465, "y": 210, "alive": True},
                        {"x": 195, "y": 125, "alive": True}, {"x": 465, "y": 125, "alive": True},
                    ],
                    "kong_pos": (330, 96), "lady_pos": (330, 38),
                    "goal_rect": None, "start": (80.0, 464.0),
                }

            g = {
                "stage": 1, "score": 0, "high": 5000, "lives": 3, "bonus": 5000,
                "st": None, "px": 70.0, "py": 464.0, "vx": 0.0, "vy": 0.0, "facing": 1,
                "on_ground": True, "on_ladder": False, "hammer_t": 0,
                "enemies": [], "spawn_t": 0, "conv_dir": 1, "conv_t": 0, "tick_cnt": 0,
                "state": "PLAY", "state_t": 0, "kong_fall_y": 0.0, "keys": set()
            }

            def load_stage(st_num, keep_score=True):
                g["stage"] = st_num
                if not keep_score:
                    g["score"] = 0
                    g["lives"] = 3
                g["st"] = make_stage_data(st_num)
                g["px"], g["py"] = g["st"]["start"]
                g["vx"], g["vy"] = 0.0, 0.0
                g["on_ground"] = True
                g["on_ladder"] = False
                g["hammer_t"] = 0
                g["bonus"] = 5000
                g["enemies"] = []
                g["spawn_t"] = 0
                g["state"] = "PLAY"
                g["state_t"] = 0
                g["kong_fall_y"] = g["st"]["kong_pos"][1]
                if st_num in (2, 4):
                    g["enemies"].append({"type": "fire", "x": 520.0, "y": 378.0, "vx": -1.8, "vy": 0.0, "scored": False})
                    g["enemies"].append({"type": "fire", "x": 200.0, "y": 288.0, "vx": 1.8, "vy": 0.0, "scored": False})
                play_sfx([(523, 70), (659, 70), (784, 110)])

            load_stage(1, keep_score=False)

            def on_kdown(e):
                k = e.keysym.lower()
                g["keys"].add(k)
                if k == "r":
                    load_stage(1, keep_score=False)
                elif k in ("1", "2", "3", "4"):
                    load_stage(int(k), keep_score=True)
                elif k == "space":
                    if g["state"] == "GAME_OVER":
                        load_stage(1, keep_score=False)
                    elif g["state"] == "ALL_CLEAR":
                        load_stage(1, keep_score=True)
                    elif g["state"] == "STAGE_CLEAR":
                        load_stage(g["stage"] + 1 if g["stage"] < 4 else 1, keep_score=True)
                    elif g["state"] == "PLAY" and g["on_ground"] and not g["on_ladder"] and g["hammer_t"] <= 0:
                        g["vy"] = -8.2
                        g["on_ground"] = False
                        play_sfx([(440, 35), (660, 45)])

            def on_kup(e):
                g["keys"].discard(e.keysym.lower())

            win.bind("<KeyPress>", on_kdown)
            win.bind("<KeyRelease>", on_kup)
            win.focus_force()

            def draw_pixel_kong(x, y, beat_phase):
                arm_dy = -6 if beat_phase else 4
                cv.create_rectangle(x - 24, y - 16, x + 24, y + 18, fill="#7E3517", outline="#4A1C0A", width=2)
                cv.create_rectangle(x - 16, y - 4, x + 16, y + 14, fill="#D99B66", outline="")
                cv.create_rectangle(x - 14, y - 26, x + 14, y - 10, fill="#7E3517", outline="#4A1C0A")
                cv.create_rectangle(x - 10, y - 20, x + 10, y - 12, fill="#E6B88A", outline="")
                cv.create_rectangle(x - 6, y - 23, x - 2, y - 19, fill="#FFFFFF", outline="")
                cv.create_rectangle(x + 2, y - 23, x + 6, y - 19, fill="#FFFFFF", outline="")
                cv.create_rectangle(x - 36, y - 10 + arm_dy, x - 22, y + 12 + arm_dy, fill="#7E3517", outline="#4A1C0A")
                cv.create_rectangle(x + 22, y - 10 - arm_dy, x + 36, y + 12 - arm_dy, fill="#7E3517", outline="#4A1C0A")

            def draw_pixel_lady(x, y):
                cv.create_polygon(x, y - 2, x - 11, y + 16, x + 11, y + 16, fill="#FF69B4", outline="#FFFFFF")
                cv.create_oval(x - 6, y - 14, x + 6, y - 2, fill="#FFDFC4", outline="")
                cv.create_rectangle(x - 8, y - 16, x + 8, y - 10, fill="#F1C40F", outline="")

            def draw_pixel_hero(x, y, facing, hammer_t, step_f):
                cv.create_rectangle(x - 8, y - 16, x + 8, y - 11, fill="#E74C3C", outline="")
                cv.create_rectangle(x - 6, y - 11, x + 6, y - 3, fill="#FFDFC4", outline="")
                cv.create_rectangle(x - 7, y - 3, x + 7, y + 10, fill="#2980B9", outline="#E74C3C")
                leg_off = 3 if step_f else -3
                cv.create_rectangle(x - 7, y + 10, x - 1, y + 16 + (0 if g["on_ground"] else -2), fill="#7E3517", outline="")
                cv.create_rectangle(x + 1, y + 10, x + 7, y + 16 + (leg_off // 3), fill="#7E3517", outline="")
                if hammer_t > 0:
                    swing_up = (g["tick_cnt"] // 4) % 2 == 0
                    if swing_up:
                        cv.create_line(x, y - 10, x, y - 32, fill="#E6B88A", width=3)
                        cv.create_rectangle(x - 10, y - 40, x + 10, y - 28, fill="#F1C40F", outline="#FFFFFF")
                    else:
                        hx = x + facing * 22
                        cv.create_line(x, y, hx, y, fill="#E6B88A", width=3)
                        cv.create_rectangle(hx - 6, y - 10, hx + 6, y + 10, fill="#F1C40F", outline="#FFFFFF")

            def tick():
                if not win.winfo_exists():
                    return
                g["tick_cnt"] += 1
                st = g["st"]

                if g["state"] == "PLAY":
                    if g["tick_cnt"] % 35 == 0 and g["bonus"] > 0:
                        g["bonus"] = max(0, g["bonus"] - 100)
                    if g["hammer_t"] > 0:
                        g["hammer_t"] -= 1
                        if g["tick_cnt"] % 8 == 0:
                            play_sfx([(587 if (g["tick_cnt"] // 8) % 2 == 0 else 784, 30)])

                    g["conv_t"] += 1
                    if g["conv_t"] >= 160:
                        g["conv_t"] = 0
                        g["conv_dir"] = -g["conv_dir"]

                    for el in st["elevators"]:
                        el["y"] += el["vy"]
                        if el["y"] <= el["min_y"] or el["y"] >= el["max_y"]:
                            el["vy"] = -el["vy"]

                    spd = 3.5
                    if "left" in g["keys"] or "a" in g["keys"]:
                        g["px"] = max(32.0, g["px"] - spd)
                        g["facing"] = -1
                    if "right" in g["keys"] or "d" in g["keys"]:
                        g["px"] = min(628.0, g["px"] + spd)
                        g["facing"] = 1

                    near_lad = None
                    if g["hammer_t"] <= 0:
                        for lx, ly1, ly2 in st["ladders"]:
                            if abs(g["px"] - lx) <= 15 and (ly1 - 14) <= g["py"] <= (ly2 + 4):
                                near_lad = (lx, ly1, ly2)
                                break
                    if near_lad and any(k in g["keys"] for k in ("up", "w", "down", "s")):
                        g["on_ladder"] = True
                        g["vy"] = 0.0
                        if "up" in g["keys"] or "w" in g["keys"]:
                            g["py"] = max(near_lad[1] - 16, g["py"] - 3.0)
                        if "down" in g["keys"] or "s" in g["keys"]:
                            g["py"] = min(near_lad[2] - 16, g["py"] + 3.0)
                    elif not near_lad:
                        g["on_ladder"] = False

                    if not g["on_ladder"]:
                        g["vy"] += 0.48
                        ny = g["py"] + g["vy"]
                        g["on_ground"] = False
                        over_gap = any((not rv["alive"]) and abs(g["px"] - rv["x"]) < 14 and abs((ny + 16) - rv["y"]) < 14 for rv in st["rivets"])
                        if not over_gap:
                            for p_idx, (x1, y1, x2, y2, _) in enumerate(st["platforms"]):
                                if x1 - 4 <= g["px"] <= x2 + 4 and g["py"] + 16 <= y1 + 10 and ny + 16 >= y1 and g["vy"] >= 0:
                                    ny = y1 - 16
                                    g["vy"] = 0.0
                                    g["on_ground"] = True
                                    for c_pidx, c_vx in st["conveyors"]:
                                        if c_pidx == p_idx:
                                            g["px"] = max(32.0, min(628.0, g["px"] + c_vx * g["conv_dir"]))
                                    break
                        if not g["on_ground"]:
                            for el in st["elevators"]:
                                if el["x"] - el["w"]/2 <= g["px"] <= el["x"] + el["w"]/2 and g["py"] + 16 <= el["y"] + 10 and ny + 16 >= el["y"] - 4 and g["vy"] >= 0:
                                    ny = el["y"] - 16
                                    g["vy"] = 0.0
                                    g["on_ground"] = True
                                    break
                        g["py"] = ny
                        if g["py"] > 530:
                            g["state"] = "DEAD"
                            g["state_t"] = 45
                            play_sfx([(330, 90), (262, 90), (196, 180)])

                    rem_h = []
                    for hx, hy in st["hammers"]:
                        if math.hypot(g["px"] - hx, g["py"] - hy) < 22:
                            g["hammer_t"] = 220
                            g["score"] += 200
                            play_sfx([(659, 60), (880, 90)])
                        else:
                            rem_h.append((hx, hy))
                    st["hammers"] = rem_h

                    if st["rivets"]:
                        for rv in st["rivets"]:
                            if rv["alive"] and abs(g["px"] - rv["x"]) < 14 and abs((g["py"] + 16) - rv["y"]) < 12:
                                rv["alive"] = False
                                g["score"] += 100
                                play_sfx([(784, 50), (1046, 70)])
                        if all(not rv["alive"] for rv in st["rivets"]):
                            g["score"] += g["bonus"] + 2000
                            g["high"] = max(g["high"], g["score"])
                            g["state"] = "ALL_CLEAR"
                            g["state_t"] = 0
                            play_sfx([(523, 80), (659, 80), (784, 80), (1046, 220)])

                    if st["goal_rect"] is not None:
                        gx1, gy1, gx2, gy2 = st["goal_rect"]
                        if gx1 <= g["px"] <= gx2 and gy1 <= g["py"] <= gy2:
                            g["score"] += g["bonus"] + 1000
                            g["high"] = max(g["high"], g["score"])
                            g["state"] = "STAGE_CLEAR"
                            play_sfx([(523, 70), (659, 70), (784, 70), (1046, 160)])

                    g["spawn_t"] += 1
                    if g["stage"] == 1 and g["spawn_t"] >= 72:
                        g["spawn_t"] = 0
                        g["enemies"].append({"type": "barrel", "x": 140.0, "y": 124.0, "vx": 2.9, "vy": 0.0, "scored": False})
                    elif g["stage"] == 2 and g["spawn_t"] >= 95 and len(g["enemies"]) < 5:
                        g["spawn_t"] = 0
                        g["enemies"].append({"type": "pie", "x": 50.0, "y": 288.0, "vx": 2.1, "vy": 0.0, "scored": False})
                    elif g["stage"] == 3 and g["spawn_t"] >= 68:
                        g["spawn_t"] = 0
                        g["enemies"].append({"type": "spring", "x": 140.0, "y": 115.0, "vx": 3.4, "vy": -5.5, "scored": False})
                    elif g["stage"] == 4 and g["spawn_t"] >= 110 and len(g["enemies"]) < 5:
                        g["spawn_t"] = 0
                        g["enemies"].append({"type": "fire", "x": 330.0, "y": 288.0, "vx": 2.2 if (g["tick_cnt"] % 2 == 0) else -2.2, "vy": 0.0, "scored": False})

                    alive_e = []
                    for en in g["enemies"]:
                        etype = en["type"]
                        if etype == "spring":
                            en["vy"] += 0.38
                            en["x"] += en["vx"]
                            en["y"] += en["vy"]
                            if en["y"] >= 122 and en["x"] < 560:
                                en["y"] = 122
                                en["vy"] = -7.2
                            if en["x"] < 660 and en["y"] < 520:
                                alive_e.append(en)
                        else:
                            en["vy"] += 0.42
                            en["x"] += en["vx"]
                            ny = en["y"] + en["vy"]
                            for x1, y1, x2, y2, _ in st["platforms"]:
                                if x1 <= en["x"] <= x2 and en["y"] + 9 <= y1 + 10 and ny + 9 >= y1 and en["vy"] >= 0:
                                    ny = y1 - 9
                                    en["vy"] = 0.0
                                    break
                            en["y"] = ny
                            if en["x"] < 28 or en["x"] > 632:
                                en["vx"] = -en["vx"]
                            if en["y"] < 515:
                                alive_e.append(en)

                        if not en["scored"] and abs(en["x"] - g["px"]) < 16 and 12 < (en["y"] - g["py"]) < 52:
                            en["scored"] = True
                            g["score"] += 100
                            play_sfx([(880, 35)])

                        dist = math.hypot(en["x"] - g["px"], en["y"] - (g["py"] + 2))
                        if g["hammer_t"] > 0 and dist < 30:
                            g["score"] += 300
                            if en in alive_e:
                                alive_e.remove(en)
                            play_sfx([(988, 45), (1318, 60)])
                        elif dist < 16:
                            g["state"] = "DEAD"
                            g["state_t"] = 45
                            play_sfx([(330, 90), (262, 90), (196, 180)])
                    g["enemies"] = alive_e

                elif g["state"] == "DEAD":
                    g["state_t"] -= 1
                    if g["state_t"] <= 0:
                        g["lives"] -= 1
                        if g["lives"] <= 0:
                            g["state"] = "GAME_OVER"
                        else:
                            load_stage(g["stage"], keep_score=True)

                elif g["state"] == "ALL_CLEAR":
                    g["kong_fall_y"] = min(460.0, g["kong_fall_y"] + 5.5)

                cv.delete("all")
                cv.create_text(14, 14, text=f"STAGE {g['stage']}: {st['name']}", anchor="w", fill="#5DADE2", font=("Consolas", 9, "bold"))

                pf_fill = "#2471A3" if g["stage"] == 4 else "#C0392B"
                pf_out = "#5DADE2" if g["stage"] == 4 else "#E74C3C"
                for p_idx, (x1, y1, x2, y2, _) in enumerate(st["platforms"]):
                    if g["stage"] == 4 and g["state"] == "ALL_CLEAR" and p_idx in (1, 2, 3, 4):
                        continue
                    cv.create_rectangle(x1, y1, x2, y2, fill=pf_fill, outline=pf_out, width=1)
                    for c_pidx, c_vx in st["conveyors"]:
                        if c_pidx == p_idx:
                            arr = ">>>" if (c_vx * g["conv_dir"]) > 0 else "<<<"
                            cv.create_text((x1 + x2) / 2, (y1 + y2) / 2, text=f"{arr} CONVEYOR {arr}", fill="#F1C40F", font=("Consolas", 7, "bold"))

                for lx, ly1, ly2 in st["ladders"]:
                    cv.create_line(lx - 8, ly1, lx - 8, ly2, fill="#5DADE2", width=2)
                    cv.create_line(lx + 8, ly1, lx + 8, ly2, fill="#5DADE2", width=2)
                    for ry in range(ly1 + 8, ly2, 12):
                        cv.create_line(lx - 8, ry, lx + 8, ry, fill="#AED6F1", width=2)

                for el in st["elevators"]:
                    cv.create_line(el["x"], el["min_y"], el["x"], el["max_y"], fill="#34495E", dash=(3, 3))
                    cv.create_rectangle(el["x"] - el["w"]/2, el["y"], el["x"] + el["w"]/2, el["y"] + 10, fill="#F39C12", outline="#FFFFFF")

                for rv in st["rivets"]:
                    if rv["alive"]:
                        cv.create_rectangle(rv["x"] - 8, rv["y"] - 2, rv["x"] + 8, rv["y"] + 14, fill="#F1C40F", outline="#FFFFFF", width=2)

                for hx, hy in st["hammers"]:
                    cv.create_line(hx, hy - 8, hx, hy + 10, fill="#E6B88A", width=3)
                    cv.create_rectangle(hx - 9, hy - 14, hx + 9, hy - 4, fill="#F1C40F", outline="#FFFFFF")

                kx, ky = st["kong_pos"]
                draw_pixel_kong(kx, g["kong_fall_y"] if g["state"] == "ALL_CLEAR" else ky, (g["tick_cnt"] // 15) % 2 == 0)
                draw_pixel_lady(*st["lady_pos"])
                if g["state"] == "ALL_CLEAR":
                    cv.create_text(st["lady_pos"][0], st["lady_pos"][1] - 22, text="♥ THANK YOU! ♥", fill="#FF69B4", font=("Consolas", 11, "bold"))

                for en in g["enemies"]:
                    et = en["type"]
                    if et == "barrel":
                        cv.create_oval(en["x"] - 9, en["y"] - 9, en["x"] + 9, en["y"] + 9, fill="#D35400", outline="#F5B041", width=2)
                    elif et == "pie":
                        cv.create_rectangle(en["x"] - 10, en["y"] - 6, en["x"] + 10, en["y"] + 8, fill="#BDC3C7", outline="#FFFFFF")
                    elif et == "spring":
                        cv.create_rectangle(en["x"] - 7, en["y"] - 11, en["x"] + 7, en["y"] + 9, fill="#9B59B6", outline="#E8DAEF", width=2)
                    else:
                        cv.create_oval(en["x"] - 8, en["y"] - 10, en["x"] + 8, en["y"] + 8, fill="#FF5722", outline="#FFEB3B", width=2)

                draw_pixel_hero(g["px"], g["py"], g["facing"], g["hammer_t"], (g["tick_cnt"] // 6) % 2 == 0)

                if g["state"] == "GAME_OVER":
                    cv.create_rectangle(170, 200, 490, 310, fill="#11131A", outline="#E74C3C", width=2)
                    cv.create_text(330, 238, text="GAME OVER", font=("Consolas", 22, "bold"), fill="#FF6B6B")
                    cv.create_text(330, 278, text="Press [Space] or [R] to Retry", font=("Consolas", 10), fill="#ECEFF4")
                elif g["state"] == "STAGE_CLEAR":
                    cv.create_rectangle(150, 195, 510, 315, fill="#11131A", outline="#2ECC71", width=2)
                    cv.create_text(330, 232, text=f"STAGE {g['stage']} CLEAR!", font=("Consolas", 20, "bold"), fill="#2ECC71")
                    cv.create_text(330, 265, text=f"BONUS +{g['bonus']} pts", font=("Consolas", 11, "bold"), fill="#F1C40F")
                    cv.create_text(330, 292, text="Press [Space] for Next Stage", font=("Consolas", 10), fill="#ECEFF4")
                elif g["state"] == "ALL_CLEAR":
                    cv.create_rectangle(130, 190, 530, 330, fill="#11131A", outline="#F1C40F", width=3)
                    cv.create_text(330, 228, text="🎉 ALL 4 STAGES CLEAR! 🎉", font=("Consolas", 18, "bold"), fill="#F1C40F")
                    cv.create_text(330, 265, text=f"FINAL SCORE: {g['score']:06d}", font=("Consolas", 13, "bold"), fill="#69F0AE")
                    cv.create_text(330, 300, text="Press [Space] for Loop 2 / [R] Restart", font=("Consolas", 10), fill="#ECEFF4")

                hearts = " ".join(["♥"] * max(0, g["lives"]))
                lbl_hud.config(text=f"1UP {g['score']:06d}  HIGH {max(g['high'], g['score']):06d}  BONUS {g['bonus']:04d}  L=0{g['stage']}  {hearts}")
                win.after(24, tick)

            tick()

        self._open_singleton_window("KONG_EASTER_EGG", build)

    def _build_error_banner(self):
        self.err_banner = tk.Frame(self.root, bg="#7E2222", height=30)
        self.lbl_err_banner = tk.Label(self.err_banner, text="", font=("Yu Gothic UI", 9, "bold"), fg="#FFFFFF", bg="#7E2222")
        self.lbl_err_banner.pack(side=tk.LEFT, padx=12, pady=3)
        tk.Button(self.err_banner, text="詳細・自動修復", command=self.open_topology_error_dialog,
                  bg="#F1C40F", fg="#0B1120", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=1).pack(side=tk.RIGHT, padx=10, pady=3)

    def _get_action_map(self):
        return {
            "refresh":     ("#3B6998", "white",   self.ping_all_async),
            "running":     ("#3E8E5A" if self.monitoring else "#7E2222", "white", self.toggle_monitoring),
            "view":        ("#6A4C93", "white",   self.toggle_view_mode),
            "route_anim":  ("#D97B29", "white",   self.toggle_route_animation),
            "speed_graph": ("#2B7A8B", "white",   self.open_speed_graph_window),
            "ping_tool":   ("#9E6B2B", "white",   self.open_ping_tool_window),
            "dev_list":    ("#4B5262", "white",   self.open_device_list_window),
            "help_cfg":    ("#34495E", "#EBCB8B", self.open_settings_help_window),
        }

    def _rebuild_toolbar_buttons(self):
        for w in self.btn_container.winfo_children():
            w.destroy()
        self.toolbar_buttons.clear()

        actions = self._get_action_map()
        for item in self.toolbar_cfg:
            if not item.get("visible", True):
                continue
            bid = item["id"]
            if bid not in actions:
                continue
            bg, fg, cmd = actions[bid]
            lbl = item["label"]
            if bid == "running":
                lbl = "監視中" if self.monitoring else "停止中"
            elif bid == "view":
                lbl = "表示: マップ" if self.view_mode == "Map" else "表示: グリッド"
            elif bid == "route_anim":
                lbl = "アニメ停止" if self.anim_active else "ルート通信アニメ"

            key_hint = f" [{item['key']}]" if item.get("key") else ""
            b = tk.Button(
                self.btn_container, text=lbl + key_hint, bg=bg, fg=fg,
                font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=9, pady=6,
                cursor="hand2", command=cmd
            )
            b.pack(side=tk.LEFT, padx=2)
            self.toolbar_buttons[bid] = b

    def _bind_shortcuts(self):
        for k_num in range(1, 13):
            self.root.unbind(f"<F{k_num}>")
        self.root.unbind("<Escape>")
        actions = self._get_action_map()
        for item in self.toolbar_cfg:
            k = item.get("key", "").strip()
            bid = item["id"]
            if k and bid in actions:
                _, _, cmd = actions[bid]
                try:
                    self.root.bind(f"<{k}>", lambda e, fn=cmd: fn())
                except Exception:
                    pass

    def _build_main_area(self):
        self.main_frame = tk.Frame(self.root, bg="#0F172A")
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(self.main_frame, bg="#0F172A", highlightthickness=0)
        self.canvas.pack(fill=tk.BOTH, expand=True)

        self.canvas.bind("<ButtonPress-1>", self.on_canvas_lpress)
        self.canvas.bind("<B1-Motion>", self.on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_canvas_release)

        self.canvas.bind("<ButtonPress-2>", self.on_canvas_mpress)
        self.canvas.bind("<B2-Motion>", self.on_canvas_mdrag)
        self.canvas.bind("<ButtonRelease-2>", self.on_canvas_release)

        self.canvas.bind("<ButtonPress-3>", self.on_canvas_rclick)
        self.canvas.bind("<Double-Button-1>", self.on_canvas_dclick)
        self.canvas.bind("<MouseWheel>", self.on_canvas_wheel)

        self.grid_frame = tk.Frame(self.main_frame, bg="#0F172A")

    def _extract_lines_from_diagram_file(self, path):
        """Excel(.xlsx/.xls), CSV, PDF からテキスト行を抽出する。"""
        low = path.lower()
        lines = []
        if low.endswith((".xlsx", ".xls")):
            if not HAS_OPENPYXL:
                raise RuntimeError("Excel(.xlsx)読み込みには openpyxl が必要です。")
            wb = openpyxl.load_workbook(path, data_only=True)
            for sname in wb.sheetnames:
                ws = wb[sname]
                for r in range(1, ws.max_row + 1):
                    vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(20, ws.max_column + 1))]
                    if any(vals):
                        lines.append(" | ".join([v for v in vals if v]))
            return lines

        if low.endswith(".pdf"):
            extracted_pdf = []
            try:
                import pypdf
                reader = pypdf.PdfReader(path)
                for page in reader.pages:
                    pt = page.extract_text() or ""
                    if pt.strip():
                        extracted_pdf.append(pt)
            except Exception:
                pass
            if not extracted_pdf:
                try:
                    from pdfminer.high_level import extract_text as pdfminer_extract
                    pt = pdfminer_extract(path) or ""
                    if pt.strip():
                        extracted_pdf.append(pt)
                except Exception:
                    pass
            for block in extracted_pdf:
                for ln in block.splitlines():
                    s = ln.strip()
                    if s:
                        lines.append(s)
            return lines

        for enc in ("utf-8-sig", "cp932", "utf-8"):
            try:
                with open(path, mode="r", encoding=enc) as f:
                    for row in csv.reader(f):
                        joined = " | ".join([c.strip() for c in row if c and c.strip()])
                        if joined:
                            lines.append(joined)
                if lines:
                    return lines
            except Exception:
                continue
        return lines

    def _reorganize_topology_from_diagram_lines(self, lines):
        """
        系統図・台帳テキスト行から機器と接続関係（親-子）を抽出し、トポロジーを再編成する。
        対応パターン:
          1) '親機器 -> 子機器' / '親機器 => 子機器' / '親機器 → 子機器' / '親機器 - 子機器'
          2) 同一行内の複数IP/ホスト名で、先頭側を上位親・後続を配下子として関連付け
          3) 既存ノードのラベル・IP・メモとの照合による親ポインタ更新
        """
        ip_re = re.compile(r"(\b(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d)(?:\.(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d)){3}\b)")
        host_re = re.compile(r"\b[A-Za-z][A-Za-z0-9_-]{2,}(?:-[A-Za-z0-9]+)+\b")

        def _match_existing_nid(token):
            t = (token or "").strip()
            if not t:
                return ""
            if t in self.nodes:
                return t
            m_ip = ip_re.search(t)
            if m_ip:
                ip_hit = m_ip.group(1)
                for nid, nd in self.nodes.items():
                    if (nd.get("ip") or "").strip() == ip_hit:
                        return nid
            t_low = t.lower()
            for nid, nd in self.nodes.items():
                lbl = (nd.get("label") or "").strip().lower()
                if lbl and (lbl == t_low or t_low in lbl or lbl in t_low):
                    return nid
            return ""

        updated_links = 0
        added_nodes = 0

        for raw_ln in lines:
            # 矢印・接続記号による「親 -> 子」抽出
            m_arrow = re.split(r"\s*(?:->|=>|→|⇒|-->|──>|〜>|▶)\s*", raw_ln)
            if len(m_arrow) >= 2:
                for idx_a in range(len(m_arrow) - 1):
                    left_t = m_arrow[idx_a].strip(" |[]()")
                    right_t = m_arrow[idx_a + 1].strip(" |[]()")
                    p_nid = _match_existing_nid(left_t)
                    c_nid = _match_existing_nid(right_t)
                    if not c_nid:
                        m_rip = ip_re.search(right_t)
                        m_rh = host_re.search(right_t)
                        if m_rip or m_rh:
                            c_ip = m_rip.group(1) if m_rip else ""
                            c_lbl = m_rh.group(0) if m_rh else c_ip
                            c_nid = f"DEV_{c_ip}" if c_ip else f"DEV_{re.sub(r'[^A-Za-z0-9_]', '_', c_lbl)}"
                            if c_nid not in self.nodes:
                                vid, vname, vlbl = self.resolve_vlan_by_ip(c_ip)
                                self.nodes[c_nid] = {
                                    "id": c_nid, "label": c_lbl, "ip": c_ip,
                                    "dns": "", "mac": "", "port": "", "vlan": vlbl,
                                    "role": self.infer_device_role(c_lbl, c_ip, raw_ln),
                                    "hidden": False, "username": "", "password": "", "device_type": "",
                                    "vlan_id": vid, "vlan_name": vname, "parent": p_nid or "WWW_CLOUD",
                                    "area": "", "area2": "", "env_info": "", "memo": f"系統図取込: {raw_ln[:40]}",
                                    "x": 600.0, "y": 400.0, "status": "UNKNOWN", "rtt_ms": 0,
                                    "loss_pct": 0, "speed_mbps": 0.0, "history": []
                                }
                                added_nodes += 1
                    if p_nid and c_nid and p_nid != c_nid and not self._would_create_cycle(c_nid, p_nid, self.nodes):
                        if self.nodes[c_nid].get("parent") != p_nid:
                            self.nodes[c_nid]["parent"] = p_nid
                            updated_links += 1
                continue

            # 行内に複数のIPやホスト名が並ぶ場合、先頭機器を親・後続を子として関連付け
            found_ips = ip_re.findall(raw_ln)
            if len(found_ips) >= 2:
                p_nid = _match_existing_nid(found_ips[0])
                if p_nid:
                    for sub_ip in found_ips[1:]:
                        c_nid = _match_existing_nid(sub_ip)
                        if c_nid and c_nid != p_nid and not self._would_create_cycle(c_nid, p_nid, self.nodes):
                            if self.nodes[c_nid].get("parent") != p_nid:
                                self.nodes[c_nid]["parent"] = p_nid
                                updated_links += 1

        return updated_links, added_nodes

    def import_diagram_and_reorganize_topology(self, parent_win=None):
        """系統図ファイル（Excel / CSV / PDF）を読み込み、トポロジーを再編成・再整列する。"""
        owner = parent_win or self.root
        path = filedialog.askopenfilename(
            parent=owner,
            initialdir=self.base_dir,
            title="系統図・構成図ファイル (Excel / CSV / PDF) を選択",
            filetypes=[
                ("系統図 (Excel / CSV / PDF)", "*.xlsx *.xls *.csv *.pdf"),
                ("Excel files", "*.xlsx *.xls"),
                ("PDF files", "*.pdf"),
                ("CSV files", "*.csv"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return
        try:
            lines = self._extract_lines_from_diagram_file(path)
            if not lines:
                messagebox.showwarning("抽出結果なし", "選択したファイルから系統図・機器情報を抽出できませんでした。", parent=owner)
                return
            links_cnt, added_cnt = self._reorganize_topology_from_diagram_lines(lines)
            self.validate_topology_structure()
            self._save_settings()
            self.reset_topology_layout()
            messagebox.showinfo(
                "系統図トポロジー再編成完了",
                f"ファイル: {os.path.basename(path)}\n抽出行数: {len(lines)}行\n接続更新: {links_cnt}件 / 新規追加: {added_cnt}台\nトポロジーを再編成して整列しました。",
                parent=owner,
            )
        except Exception as e:
            messagebox.showerror("系統図読込エラー", str(e), parent=owner)

    def _build_bottom_bar(self):
        bot = tk.Frame(self.root, bg="#0B1120", height=32)
        bot.pack(fill=tk.X)
        bot.pack_propagate(False)

        self.lbl_status_left = tk.Label(bot, text=self.local_info_text, font=("Consolas", 9, "bold"), fg="#64B5F6", bg="#0B1120")
        self.lbl_status_left.pack(side=tk.LEFT, padx=12)

        self.lbl_perf_mode = tk.Label(bot, text="", font=("Yu Gothic UI", 8, "bold"), fg="#A3BE8C", bg="#0B1120")
        self.lbl_perf_mode.pack(side=tk.LEFT, padx=8)

        tk.Button(bot, text="📐 系統図から再編成", bg="#1F618D", fg="#FFFFFF", font=("Yu Gothic UI", 8, "bold"),
                  relief=tk.FLAT, padx=9, pady=2, command=lambda: self.import_diagram_and_reorganize_topology(self.root)).pack(side=tk.RIGHT, padx=4, pady=3)
        tk.Button(bot, text="自動整列", bg="#334155", fg="#ECEFF4", font=("Yu Gothic UI", 8, "bold"),
                  relief=tk.FLAT, padx=10, pady=2, command=self.auto_layout).pack(side=tk.RIGHT, padx=4, pady=3)
        tk.Button(bot, text="設定", bg="#2E4053", fg="#88C0D0", font=("Yu Gothic UI", 8, "bold"),
                  relief=tk.FLAT, padx=12, pady=2, command=self.open_bg_area_settings_window).pack(side=tk.RIGHT, padx=4, pady=3)

        self.lbl_zoom = tk.Label(bot, text="Zoom: 85% (Wheel / Drag)", font=("Consolas", 9, "bold"), fg="#EBCB8B", bg="#0B1120", cursor="hand2")
        self.lbl_zoom.pack(side=tk.RIGHT, padx=10)
        self.lbl_zoom.bind("<Button-1>", lambda e: self.fit_to_screen())

    # =========================================================================
    # 描画エンジン（マップ＆グリッド）
    # =========================================================================
    def draw_view(self):
        if self.view_mode == "Map":
            self.grid_frame.pack_forget()
            self.canvas.pack(fill=tk.BOTH, expand=True)
            self.draw_topology_map()
        else:
            self.canvas.pack_forget()
            self.grid_frame.pack(fill=tk.BOTH, expand=True)
            self.draw_grid_view()

    def _world_to_screen(self, wx, wy):
        return wx * self.zoom + self.pan_x, wy * self.zoom + self.pan_y

    def _screen_to_world(self, sx, sy):
        return (sx - self.pan_x) / self.zoom, (sy - self.pan_y) / self.zoom

    def toggle_intra_links(self):
        cur = self.bg_config.get("show_intra_links", True)
        self.bg_config["show_intra_links"] = not cur
        if hasattr(self, "btn_intra_links"):
            self.btn_intra_links.config(text="配線: 全て" if self.bg_config["show_intra_links"] else "配線: WANのみ")
        self._save_settings()
        self.draw_view()

    def toggle_vlan_badges(self):
        cur = self.bg_config.get("show_vlan_badges", True)
        self.bg_config["show_vlan_badges"] = not cur
        if hasattr(self, "btn_vlan_badges"):
            self.btn_vlan_badges.config(text="VLAN表示: ON" if self.bg_config["show_vlan_badges"] else "VLAN表示: OFF")
        self._save_settings()
        self.draw_view()

    def _shorten_port_name(self, port_str):
        s = str(port_str or "").strip()
        if not s:
            return ""
        s = re.sub(r"(?i)tengigabitethernet\s*", "Te", s)
        s = re.sub(r"(?i)gigabitethernet\s*", "Gi", s)
        s = re.sub(r"(?i)fastethernet\s*", "Fa", s)
        return s

    def _node_edge_point(self, cx, cy, w, h, tx, ty, is_cloud=False):
        """カード矩形（または雲楕円）の中心(cx,cy)から相手(tx,ty)へ向かう直線と外周の交点を返す。"""
        dx = tx - cx
        dy = ty - cy
        if abs(dx) < 1e-6 and abs(dy) < 1e-6:
            return cx, cy
        hw = max(1.0, w / 2.0)
        hh = max(1.0, h / 2.0)
        if is_cloud:
            denom = math.hypot(dx / hw, dy / hh)
            if denom < 1e-6:
                return cx, cy
            return cx + dx / denom, cy + dy / denom
        scale = min(hw / abs(dx) if abs(dx) > 1e-6 else 1e9,
                    hh / abs(dy) if abs(dy) > 1e-6 else 1e9)
        return cx + dx * scale, cy + dy * scale

    def _draw_cloud_shape(self, sx, sy, w, h, fill_col, outline_col, tags):
        rx = w / 2.0
        ry = h / 2.0
        puffs = [
            (sx - rx * 0.55, sy + ry * 0.05, rx * 0.42, ry * 0.52),
            (sx - rx * 0.25, sy - ry * 0.28, rx * 0.46, ry * 0.56),
            (sx + rx * 0.22, sy - ry * 0.28, rx * 0.46, ry * 0.56),
            (sx + rx * 0.55, sy + ry * 0.05, rx * 0.42, ry * 0.52),
            (sx,             sy + ry * 0.20, rx * 0.65, ry * 0.45),
        ]
        for cx, cy, prx, pry in puffs:
            self.canvas.create_oval(cx - prx, cy - pry, cx + prx, cy + pry,
                                    fill=fill_col, outline=outline_col, width=2, tags=tags)
        for cx, cy, prx, pry in puffs:
            self.canvas.create_oval(cx - prx + 2, cy - pry + 2, cx + prx - 2, cy + pry - 2,
                                    fill=fill_col, outline="", tags=tags)

    def _calc_text_units(self, text):
        units = 0.0
        for ch in str(text or ""):
            units += 1.85 if ord(ch) > 127 else 1.0
        return units

    def _clip_text_to_px(self, text, max_px, font_pt, is_bold=False):
        """指定ピクセル幅(max_px)に収まるように文字列を安全にトリミングし、カード枠からのはみ出しを防ぐ。"""
        s = str(text or "")
        if not s or max_px <= 14.0:
            return ""
        px_per_unit = font_pt * (0.84 if is_bold else 0.76)
        max_units = max_px / max(1.0, px_per_unit)
        if self._calc_text_units(s) <= max_units:
            return s
        out = []
        acc = 0.0
        limit = max(0.0, max_units - 1.5)
        for ch in s:
            u = 1.85 if ord(ch) > 127 else 1.0
            if acc + u > limit:
                break
            out.append(ch)
            acc += u
        return ("".join(out) + "…") if out else ""

    def _calc_node_card_size(self, node):
        nid = node.get("id", "")
        role = node.get("role", "END_PC")
        if nid == "WWW_CLOUD" or role == "WWW":
            return float(self.bg_config.get("cloud_w", 280.0)), float(self.bg_config.get("cloud_h", 125.0))

        role_short = {
            "CORE_PC": "CORE", "ROUTER": "RT/FW", "L3_SW": "L3-SW",
            "L2_SW": "L2-SW", "DUMB_HUB": "バカHUB", "END_PC": "PC"
        }.get(role, "DEV")
        title_txt = f"[{role_short}] {node.get('label', nid)}"
        ip_txt = node.get("ip") or "IP未取得"
        foot_txt = (node.get("memo") or node.get("dns") or node.get("vlan") or "")[:36]

        title_w = self._calc_text_units(title_txt) * 7.6 + 26.0
        sub_w = max(self._calc_text_units(ip_txt), self._calc_text_units(foot_txt), 24.0) * 6.4 + 24.0
        card_w = max(206.0, min(460.0, max(title_w, sub_w)))
        card_h = 100.0 if node.get("env_info") else 86.0
        return card_w, card_h

    def is_perf_mode(self):
        vis_cnt = sum(1 for n in self.nodes.values() if not n.get("hidden", False))
        return vis_cnt >= self.perf_threshold

    def draw_topology_map(self):
        self.canvas.delete("all")
        bg_col_main = self.bg_config.get("bg_color", "#0F172A")
        try:
            self.canvas.configure(bg=bg_col_main)
        except Exception:
            pass

        w = self.canvas.winfo_width() or 1420
        h = self.canvas.winfo_height() or 750

        visible_nodes = {nid: n for nid, n in self.nodes.items() if not n.get("hidden", False)}
        vis_cnt = len(visible_nodes)
        perf_mode = vis_cnt >= self.perf_threshold
        is_dragging = bool(self.drag_mode)

        # 1パスでサイズ・エリア方角を事前キャッシュ（O(A*N) -> O(N) 高速化）
        size_cache = {nid: self._calc_node_card_size(nd) for nid, nd in visible_nodes.items()}

        if hasattr(self, "lbl_perf_mode"):
            if self.is_save_mode():
                self.lbl_perf_mode.config(text="セーブモード", fg="#88C0D0")
            elif perf_mode:
                self.lbl_perf_mode.config(text=f"軽量モード ({vis_cnt}台)", fg="#F1C40F")
            else:
                self.lbl_perf_mode.config(text=f"表示台数: {vis_cnt}台", fg="#9AA5B4")

        # --- LAYER 0: 背景グリッド ＆ カスタム背景画像 ---
        if self.bg_config.get("show_grid", True) and self.get_quality_spec()["show_grid"] and (not perf_mode) and (not is_dragging) and self.zoom >= 0.45:
            step = max(36, int(55 * self.zoom))
            ox = int(self.pan_x % step)
            oy = int(self.pan_y % step)
            for x in range(ox, w, step):
                self.canvas.create_line(x, 0, x, h, fill="#1F2229", tags=("LAYER_BG",))
            for y in range(oy, h, step):
                self.canvas.create_line(0, y, w, y, fill="#1F2229", tags=("LAYER_BG",))

        if self.bg_config.get("show_image", True) and self._bg_photo_ref is not None:
            ix, iy = self._world_to_screen(0, 0)
            self.canvas.create_image(ix, iy, image=self._bg_photo_ref, anchor="nw", tags=("LAYER_BG", "WORLD"))

        # --- LAYER 1: 2段構えエリア枠（親エリア①：拠点枠 → 子エリア②：部屋/フロア内枠） ---
        subarea_title_obstacles = []
        if self.bg_config.get("show_areas", True):
            area_map = {}
            subarea_map = {}
            for nid, node in visible_nodes.items():
                if nid == "WWW_CLOUD":
                    continue
                aname = self.infer_area_for_node(node)
                if aname:
                    area_map.setdefault(aname, []).append(node)
                    self.ensure_area_defined(aname)
                    a2 = (node.get("area2") or "").strip()
                    if a2:
                        subarea_map.setdefault((aname, a2), []).append(node)

            for ad in self.area_defs:
                if ad["name"] not in area_map and ad.get("x1") is not None:
                    area_map[ad["name"]] = []

            area_style_lookup = {a["name"]: a for a in self.area_defs}
            for aname, anodelist in area_map.items():
                rect = self.compute_area_rect(aname, visible_nodes, precomputed_nodes=anodelist, size_cache=size_cache)
                if not rect:
                    continue
                wx1, wy1, wx2, wy2 = rect
                ax1, ay1 = self._world_to_screen(wx1, wy1)
                ax2, ay2 = self._world_to_screen(wx2, wy2)
                astyle = area_style_lookup.get(aname, {"fill": "#1D2430", "outline": "#5DADE2", "locked": False})
                is_locked = bool(astyle.get("locked", False))
                fill_c = astyle.get("fill", "#1D2430")
                out_c = astyle.get("outline", "#5DADE2")

                self._create_rounded_rect(
                    ax1, ay1, ax2, ay2,
                    radius=max(8.0, 16.0 * self.zoom),
                    fill=fill_c, outline=out_c,
                    width=2.2 if is_locked else 1.8,
                    dash=() if is_locked else (6, 4),
                    tags=("LAYER_AREAS", f"AREA_BOX_{aname}", "WORLD")
                )

                hdr_h = max(16.0, 26.0 * self.zoom)
                self.canvas.create_rectangle(
                    ax1, ay1, ax2, ay1 + hdr_h,
                    fill=fill_c, outline="",
                    tags=("LAYER_AREAS", f"AREA_MOVE_{aname}", f"AREA_BOX_{aname}", "WORLD")
                )
                if self.zoom >= 0.20:
                    f_area = max(7, int(9.5 * self.zoom))
                    lock_icon = "🔒 " if is_locked else "✥ "
                    self.canvas.create_text(
                        ax1 + 10 * self.zoom, ay1 + hdr_h / 2.0,
                        text=f"{lock_icon}{aname} ({len(anodelist)}台)",
                        anchor="w", fill=out_c,
                        font=("Yu Gothic UI", f_area, "bold"),
                        tags=("LAYER_AREAS", f"AREA_MOVE_{aname}", f"AREA_BOX_{aname}", "WORLD")
                    )

                if not is_locked:
                    hs = max(7.0, 11.0 * self.zoom)
                    self.canvas.create_rectangle(
                        ax2 - hs, ay2 - hs, ax2, ay2,
                        fill=out_c, outline="#FFFFFF", width=1,
                        tags=("LAYER_AREAS", f"AREA_RESIZE_{aname}", f"AREA_BOX_{aname}", "WORLD")
                    )

            # エリア①（親エリア）を最背面に固定
            try:
                self.canvas.tag_lower("LAYER_AREAS")
            except Exception:
                pass

            # --- LAYER 1.5: 子エリア②（部屋/フロア内枠）をエリア①の前面に描画 ---
            drawn_sub_boxes = []
            for (a1, a2), subnodes in subarea_map.items():
                xs1, ys1, xs2, ys2 = [], [], [], []
                for nd in subnodes:
                    bw, bh = size_cache[nd["id"]]
                    xs1.append(nd["x"] - bw / 2.0)
                    xs2.append(nd["x"] + bw / 2.0)
                    ys1.append(nd["y"] - bh / 2.0)
                    ys2.append(nd["y"] + bh / 2.0)
                sx1, sy1 = self._world_to_screen(min(xs1) - 18.0, min(ys1) - 30.0)
                sx2, sy2 = self._world_to_screen(max(xs2) + 18.0, max(ys2) + 16.0)
                # 他の子エリア②枠と重なる場合は枠表示位置を自動でずらす（ドラッグ中以外）
                if not is_dragging:
                    gap_px = max(6.0, 12.0 * self.zoom)
                    for _ in range(12):
                        hit_other = False
                        for ox1, oy1, ox2, oy2 in drawn_sub_boxes:
                            if not (sx2 + gap_px <= ox1 or ox2 + gap_px <= sx1 or sy2 + gap_px <= oy1 or oy2 + gap_px <= sy1):
                                ov_x = min(sx2 + gap_px, ox2 + gap_px) - max(sx1 - gap_px, ox1 - gap_px)
                                ov_y = min(sy2 + gap_px, oy2 + gap_px) - max(sy1 - gap_px, oy1 - gap_px)
                                if ov_x < ov_y:
                                    shift = ov_x + 4.0
                                    if (sx1 + sx2) / 2.0 <= (ox1 + ox2) / 2.0:
                                        sx1 -= shift; sx2 -= shift
                                    else:
                                        sx1 += shift; sx2 += shift
                                else:
                                    shift = ov_y + 4.0
                                    if (sy1 + sy2) / 2.0 <= (oy1 + oy2) / 2.0:
                                        sy1 -= shift; sy2 -= shift
                                    else:
                                        sy1 += shift; sy2 += shift
                                hit_other = True
                                break
                        if not hit_other:
                            break
                drawn_sub_boxes.append((sx1, sy1, sx2, sy2))
                astyle = area_style_lookup.get(a1, {"fill": "#1D2430", "outline": "#5DADE2"})
                out_c = astyle.get("outline", "#5DADE2")
                sub_key = f"{a1}||{a2}"
                self._create_rounded_rect(
                    sx1, sy1, sx2, sy2,
                    radius=max(6.0, 12.0 * self.zoom),
                    fill="#0F172A", outline=out_c, width=1.4, dash=(4, 3),
                    tags=("LAYER_SUBAREAS", f"SUBAREA_MOVE_{sub_key}", "WORLD")
                )
                if self.zoom >= 0.25:
                    f_sub_a = max(6, int(8.2 * self.zoom))
                    sub_lbl = f"└ {a2} ({len(subnodes)}台)"
                    self.canvas.create_text(
                        sx1 + 8 * self.zoom, sy1 + 11 * self.zoom,
                        text=sub_lbl,
                        anchor="w", fill="#ECEFF4",
                        font=("Yu Gothic UI", f_sub_a, "bold"),
                        tags=("LAYER_SUBAREAS", f"SUBAREA_MOVE_{sub_key}", "WORLD")
                    )
                    sub_tw = max(80.0 * self.zoom, self._calc_text_units(sub_lbl) * f_sub_a * 0.72)
                    subarea_title_obstacles.append((sx1, sy1 - 2.0, sx1 + sub_tw + 14.0 * self.zoom, sy1 + 22.0 * self.zoom))
                # 子エリア②の点線枠の辺も障害物として登録し、VLANバッジが枠線に被らないようにする
                b_th = 6.0 * self.zoom
                subarea_title_obstacles.append((sx1, sy1 - b_th, sx2, sy1 + b_th))
                subarea_title_obstacles.append((sx1, sy2 - b_th, sx2, sy2 + b_th))

        # --- LAYER 2: 接続線（シンプルな直線：カード外周から相手へまっすぐ結線） ---
        badge_draw_queue = []
        show_intra = self.bg_config.get("show_intra_links", True)
        for nid, node in visible_nodes.items():
            pid = node.get("parent", "")
            if pid and pid in visible_nodes:
                is_wan_link = (nid == "WWW_CLOUD" or pid == "WWW_CLOUD")
                if (not show_intra) and (not is_wan_link):
                    continue
                pnode = visible_nodes[pid]
                px_w, py_w = pnode["x"], pnode["y"]
                cx_w, cy_w = node["x"], node["y"]
                pw_b, ph_b = size_cache[pid]
                cw_b, ch_b = size_cache[nid]

                is_up = (node.get("status") != "OFFLINE") and (pnode.get("status") != "OFFLINE")
                spd = node.get("speed_mbps", 0.0)
                if not is_up:
                    line_col = "#C0392B"
                elif is_wan_link:
                    line_col = "#3498DB"
                elif spd >= 100.0:
                    line_col = "#2ECC71"
                elif spd >= 10.0:
                    line_col = "#D97B29"
                else:
                    line_col = "#F1C40F"

                # カード外周（雲は楕円外周）から相手へ向かう正確な発着点を算出して直線描画
                sx_w, sy_w = self._node_edge_point(px_w, py_w, pw_b, ph_b, cx_w, cy_w, is_cloud=(pid == "WWW_CLOUD"))
                ex_w, ey_w = self._node_edge_point(cx_w, cy_w, cw_b, ch_b, px_w, py_w, is_cloud=(nid == "WWW_CLOUD"))

                x1, y1 = self._world_to_screen(sx_w, sy_w)
                x2, y2 = self._world_to_screen(ex_w, ey_w)

                line_w = max(1, int((3.0 if spd >= 100.0 else 2.0) * self.zoom))
                dash_pat = (6, 3) if is_wan_link else (None if is_up else (5, 4))
                self.canvas.create_line(x1, y1, x2, y2, fill=line_col, width=line_w, dash=dash_pat, tags=("LAYER_LINES", "WORLD"))

                if self.bg_config.get("show_vlan_badges", True) and (not is_dragging) and ((not perf_mode) or (self.zoom >= 0.55) or (nid == self.selected_node_id)):
                    vlan_txt = node.get("vlan") or "VLAN 00"
                    port_txt = self._shorten_port_name(node.get("port") or "")
                    badge = f"{vlan_txt}" + (f" [{port_txt}]" if port_txt and port_txt not in ("LOCAL", "WAN") else "")
                    badge_draw_queue.append((x1, y1, x2, y2, badge, line_col))

        # --- LAYER 3: アニメーション玉（線の上・表示板の下） ---
        if self.anim_active:
            self._draw_anim_particles(raise_overlays=False)

        # --- LAYER 4: VLAN表示板（バッジ：カード・子エリア②タイトル・他バッジとの重なり自動回避） ---
        if self.zoom >= 0.35 and badge_draw_queue:
            fsize = max(6, int(7.5 * self.zoom))
            bh = 10.5 * self.zoom

            # 障害物リスト（全ノードカード ＋ 子エリア②タイトル帯 ＋ 配置済みバッジ）
            obstacles = list(subarea_title_obstacles)
            for _nid, _nd in visible_nodes.items():
                _sx, _sy = self._world_to_screen(_nd["x"], _nd["y"])
                _bw, _bh = size_cache[_nid]
                _cw, _ch = _bw * self.zoom / 2.0 + 4.0, _bh * self.zoom / 2.0 + 4.0
                obstacles.append((_sx - _cw, _sy - _ch, _sx + _cw, _sy + _ch))

            def _rect_hits_any(rx1, ry1, rx2, ry2, obs_list):
                for ox1, oy1, ox2, oy2 in obs_list:
                    if not (rx2 <= ox1 or ox2 <= rx1 or ry2 <= oy1 or oy2 <= ry1):
                        return True
                return False

            for x1, y1, x2, y2, badge, line_col in badge_draw_queue:
                bw = max(50.0 * self.zoom, (self._calc_text_units(badge) * 3.8 + 10.0) * self.zoom)
                dx_l, dy_l = x2 - x1, y2 - y1
                seg_len = max(1.0, math.hypot(dx_l, dy_l))
                nx_p, ny_p = -dy_l / seg_len, dx_l / seg_len  # 線の法線ベクトル

                best_mx, best_my = x1 + dx_l * 0.50, y1 + dy_l * 0.50
                found_free = False
                # 1) 線上で 50% -> 38% / 62% -> 28% / 72% -> 法線オフセット の順に空き場所を探索
                for t_frac in (0.50, 0.38, 0.62, 0.28, 0.72, 0.20, 0.80):
                    cx0 = x1 + dx_l * t_frac
                    cy0 = y1 + dy_l * t_frac
                    for perp_off in (0.0, 22.0 * self.zoom, -22.0 * self.zoom, 42.0 * self.zoom, -42.0 * self.zoom):
                        tx = cx0 + nx_p * perp_off
                        ty = cy0 + ny_p * perp_off
                        if not _rect_hits_any(tx - bw - 3.0, ty - bh - 3.0, tx + bw + 3.0, ty + bh + 3.0, obstacles):
                            best_mx, best_my = tx, ty
                            found_free = True
                            break
                    if found_free:
                        break
                if not found_free:
                    # 万一すべて混み合う場合も上下へずらして最低限他バッジと被らない位置へ
                    for dy_try in (24.0 * self.zoom, -24.0 * self.zoom, 48.0 * self.zoom, -48.0 * self.zoom):
                        tx, ty = best_mx, best_my + dy_try
                        if not _rect_hits_any(tx - bw - 2.0, ty - bh - 2.0, tx + bw + 2.0, ty + bh + 2.0, obstacles):
                            best_mx, best_my = tx, ty
                            break

                obstacles.append((best_mx - bw - 3.0, best_my - bh - 3.0, best_mx + bw + 3.0, best_my + bh + 3.0))
                self._create_rounded_rect(best_mx - bw, best_my - bh, best_mx + bw, best_my + bh, radius=max(5.0, 9.0 * self.zoom), fill="#0F172A", outline=line_col, width=1.2, tags=("LAYER_BADGES", "WORLD"))
                self.canvas.create_text(best_mx, best_my, text=badge, fill="#F5B041", font=("Yu Gothic UI", fsize, "bold"), tags=("LAYER_BADGES", "WORLD"))

        # エリア①（最背面） -> エリア②（その前面） -> 配線・バッジ・カードの階層順を厳密固定
        try:
            self.canvas.tag_lower("LAYER_AREAS")
            self.canvas.tag_raise("LAYER_SUBAREAS", "LAYER_AREAS")
            self.canvas.tag_raise("LAYER_LINES", "LAYER_SUBAREAS")
            self.canvas.tag_raise("LAYER_BADGES", "LAYER_LINES")
        except Exception:
            pass

        # --- LAYER 5: 機器カード（最前面） ---
        f_title = max(6, int(8.5 * self.zoom))
        f_sub = max(5, int(7.2 * self.zoom))
        pad_x = 8 * self.zoom
        role_map_short = {"CORE_PC": "CORE", "ROUTER": "RT/FW", "L3_SW": "L3-SW", "L2_SW": "L2-SW", "DUMB_HUB": "バカHUB", "END_PC": "PC"}

        for nid, node in visible_nodes.items():
            sx, sy = self._world_to_screen(node["x"], node["y"])
            base_w, base_h = size_cache[nid]
            cw = base_w * self.zoom
            ch = base_h * self.zoom

            # ビューポート外カリング（50台以上時に画面外ノード描画をスキップして高速化）
            if sx + cw < -60 or sx - cw > w + 60 or sy + ch < -60 or sy - ch > h + 60:
                continue

            status = node.get("status", "UNKNOWN")
            role = node.get("role", "END_PC")
            tag = f"NODE_{nid}"
            node_tags = (tag, "NODE", "LAYER_NODES", "WORLD")

            if nid == "WWW_CLOUD" or role == "WWW":
                bd_col = "#F1C40F" if nid == self.selected_node_id else "#5DADE2"
                self._draw_cloud_shape(sx, sy, cw, ch, "#1B3A57", bd_col, node_tags)
                if self.zoom >= 0.10:
                    f_cl_t = max(7, int(min(30, min(cw / 19.0, ch / 4.2))))
                    f_cl_s = max(6, int(min(18, f_cl_t * 0.68)))
                    gap_y = max(f_cl_t * 0.95, ch * 0.14)
                    self.canvas.create_text(sx, sy - gap_y * 0.72, text="☁ WWW / WAN クラウド", fill="#FFFFFF",
                                            font=("Yu Gothic UI", f_cl_t, "bold"), tags=node_tags)
                    self.canvas.create_text(sx, sy + gap_y * 0.88, text="拠点間WAN / 外部ネットワーク", fill="#AED6F1",
                                            font=("Yu Gothic UI", f_cl_s), tags=node_tags)
                chs = max(7.0, 10.5 * self.zoom)
                hx, hy = sx + cw * 0.42, sy + ch * 0.34
                self.canvas.create_rectangle(
                    hx - chs/2, hy - chs/2, hx + chs/2, hy + chs/2,
                    fill="#5DADE2", outline="#FFFFFF", width=1.5,
                    tags=("CLOUD_RESIZE", "LAYER_NODES", "WORLD")
                )
                continue

            if nid == "CORE_PC":
                bg_col, bd_col = "#0F2E2B", "#10B981"
            elif status == "ONLINE":
                bg_col, bd_col = "#0D332B", "#10B981"
            elif status == "OFFLINE":
                bg_col, bd_col = "#3B151E", "#F43F5E"
            else:
                bg_col, bd_col = "#1E293B", "#38BDF8"

            if nid == self.selected_node_id:
                bd_col = "#FBBF24"

            card_r = max(5.0, 11.0 * self.zoom)
            if not is_dragging and not perf_mode and self.get_quality_spec()["show_shadows"]:
                sh_off = max(2.0, 3.5 * self.zoom)
                self._create_rounded_rect(
                    sx - cw/2 + sh_off, sy - ch/2 + sh_off, sx + cw/2 + sh_off, sy + ch/2 + sh_off,
                    radius=card_r, fill="#020617", outline="", tags=node_tags
                )
            self._create_rounded_rect(
                sx - cw/2, sy - ch/2, sx + cw/2, sy + ch/2,
                radius=card_r, fill=bg_col, outline=bd_col,
                width=2.4 if nid == self.selected_node_id else 1.8, tags=node_tags
            )

            if self.zoom >= 0.34:
                avail_px = max(0.0, cw - pad_x * 2.0)
                role_short = role_map_short.get(role, "DEV")
                full_title = self._clip_text_to_px(f"[{role_short}] {node.get('label', nid)}", avail_px, f_title, is_bold=True)
                if full_title:
                    self.canvas.create_text(sx - cw/2 + pad_x, sy - ch/2 + 13 * self.zoom,
                                            text=full_title, anchor="w", fill="#FFFFFF",
                                            font=("Yu Gothic UI", f_title, "bold"), tags=node_tags)

                if self.zoom >= 0.42:
                    ip_str = self._clip_text_to_px(node.get("ip") or "IP未取得", avail_px, f_sub, is_bold=False)
                    if ip_str:
                        self.canvas.create_text(sx - cw/2 + pad_x, sy - ch/2 + 30 * self.zoom,
                                                text=ip_str, anchor="w", fill="#D5F5E3" if status == "ONLINE" else "#FADBD8",
                                                font=("Consolas", f_sub), tags=node_tags)

                    if status == "ONLINE":
                        rtt = node.get("rtt_ms", 1)
                        spd = node.get("speed_mbps", 100.0)
                        loss = node.get("loss_pct", 0)
                        st_line = f"ONLINE ({rtt}ms L:{loss}%) {spd:.1f}Mbps"
                        st_col = "#A9DFBF" if spd >= 1.0 else "#FF6B6B"
                    elif status == "OFFLINE":
                        st_line = "OFFLINE | 通信不可"
                        st_col = "#F5B7B1"
                    else:
                        st_line = f"MAC: {node.get('mac') or '待機中'}"
                        st_col = "#AED6F1"
                    st_line_c = self._clip_text_to_px(st_line, avail_px, f_sub, is_bold=True)
                    if st_line_c:
                        self.canvas.create_text(sx - cw/2 + pad_x, sy - ch/2 + 46 * self.zoom,
                                                text=st_line_c, anchor="w", fill=st_col,
                                                font=("Consolas", f_sub, "bold"), tags=node_tags)

                if self.zoom >= 0.52 and (not perf_mode or self.zoom >= 0.58):
                    a2 = (node.get("area2") or "").strip()
                    base_foot = node.get("memo") or node.get("dns") or node.get("vlan") or ""
                    foot_txt = self._clip_text_to_px(f"[{a2}] {base_foot}".strip() if a2 else base_foot, avail_px, f_sub, is_bold=False)
                    if foot_txt:
                        self.canvas.create_text(sx - cw/2 + pad_x, sy - ch/2 + 64 * self.zoom,
                                                text=foot_txt, anchor="w", fill="#F9E79F",
                                                font=("Yu Gothic UI", f_sub), tags=node_tags)

                env_txt = (node.get("env_info") or "").strip()
                if env_txt and self.zoom >= 0.52:
                    env_col = "#FF6B6B" if ("異常" in env_txt or "失敗" in env_txt) else "#80DEEA"
                    env_c = self._clip_text_to_px(env_txt, avail_px, f_sub, is_bold=True)
                    if env_c:
                        self.canvas.create_text(sx - cw/2 + pad_x, sy - ch/2 + 81 * self.zoom,
                                                text=env_c, anchor="w", fill=env_col,
                                                font=("Consolas", f_sub, "bold"), tags=node_tags)

    def draw_grid_view(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()

        if not hasattr(self, "_grid_sort_mode"):
            self._grid_sort_mode = "area"

        sort_bar = tk.Frame(self.grid_frame, bg="#1E293B", pady=5, padx=10)
        sort_bar.pack(fill=tk.X, padx=12, pady=(8, 0))
        tk.Label(sort_bar, text="並び順:", font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B").pack(side=tk.LEFT, padx=(0, 6))

        def _set_grid_sort(mode_name):
            self._grid_sort_mode = mode_name
            self.draw_grid_view()

        sort_buttons = [
            ("area", "エリア①順", "#2563EB"),
            ("role", "種類・階層順", "#0D9488"),
            ("name", "ホスト名順", "#4F46E5"),
            ("status", "状態順", "#D97706"),
        ]
        for m_key, m_lbl, m_col in sort_buttons:
            active = (self._grid_sort_mode == m_key)
            tk.Button(
                sort_bar,
                text=("✔ " if active else "") + m_lbl,
                command=lambda mk=m_key: _set_grid_sort(mk),
                bg=m_col if active else "#334155",
                fg="#FFFFFF",
                font=("Yu Gothic UI", 8, "bold"),
                relief=tk.FLAT,
                padx=10,
                pady=3,
                cursor="hand2",
            ).pack(side=tk.LEFT, padx=3)

        canvas_g = tk.Canvas(self.grid_frame, bg="#0F172A", highlightthickness=0)
        sb = ttk.Scrollbar(self.grid_frame, orient="vertical", command=canvas_g.yview)
        inner = tk.Frame(canvas_g, bg="#0F172A")
        inner.bind("<Configure>", lambda e: canvas_g.configure(scrollregion=canvas_g.bbox("all")))
        canvas_g.create_window((0, 0), window=inner, anchor="nw")
        canvas_g.configure(yscrollcommand=sb.set)
        canvas_g.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=12, pady=8)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        def _on_grid_wheel(event):
            if event.delta:
                steps = int(-1 * (event.delta / 120))
                if steps == 0:
                    steps = -1 if event.delta > 0 else 1
                canvas_g.yview_scroll(steps * 4, "units")
            elif getattr(event, "num", 0) == 4:
                canvas_g.yview_scroll(-4, "units")
            elif getattr(event, "num", 0) == 5:
                canvas_g.yview_scroll(4, "units")
            return "break"

        def _bind_wheel_recursive(widget):
            widget.bind("<MouseWheel>", _on_grid_wheel, add="+")
            widget.bind("<Button-4>", _on_grid_wheel, add="+")
            widget.bind("<Button-5>", _on_grid_wheel, add="+")
            for ch in widget.winfo_children():
                _bind_wheel_recursive(ch)

        visible_nodes = [(nid, n) for nid, n in self.nodes.items() if not n.get("hidden", False)]
        sort_m = getattr(self, "_grid_sort_mode", "area")
        if sort_m == "role":
            visible_nodes.sort(key=lambda kv: (
                ROLE_HIERARCHY.get(kv[1].get("role", "END_PC"), {"rank": 6})["rank"],
                self.infer_area_for_node(kv[1]) or "zzz",
                kv[1].get("label", kv[0]).lower()
            ))
        elif sort_m == "name":
            visible_nodes.sort(key=lambda kv: (
                kv[1].get("label", kv[0]).lower(),
                kv[1].get("ip", "")
            ))
        elif sort_m == "status":
            st_ord = {"OFFLINE": 0, "ONLINE": 1, "UNKNOWN": 2}
            visible_nodes.sort(key=lambda kv: (
                st_ord.get(kv[1].get("status", "UNKNOWN"), 9),
                self.infer_area_for_node(kv[1]) or "zzz",
                kv[1].get("label", kv[0]).lower()
            ))
        else:
            visible_nodes.sort(key=lambda kv: (
                0 if kv[0] == "WWW_CLOUD" else (1 if kv[0] == "CORE_PC" else 2),
                self.infer_area_for_node(kv[1]) or "zzz",
                (kv[1].get("area2") or "zzz").lower(),
                ROLE_HIERARCHY.get(kv[1].get("role", "END_PC"), {"rank": 6})["rank"],
                kv[1].get("label", kv[0]).lower()
            ))

        cols = 5
        for idx, (nid, node) in enumerate(visible_nodes):
            r, c = idx // cols, idx % cols
            st = node.get("status", "UNKNOWN")
            a1_name = self.infer_area_for_node(node)
            a2_name = (node.get("area2") or "").strip()
            adef = self.get_area_def_by_name(a1_name)
            base_hex = (adef.get("outline") or adef.get("fill")) if adef else "#2E7D5B"
            raw_h = str(base_hex or "#2E7D5B").strip().lstrip("#")
            if len(raw_h) == 6:
                try:
                    r_c, g_c, b_c = (int(raw_h[i:i+2], 16) for i in (0, 2, 4))
                except ValueError:
                    r_c, g_c, b_c = 46, 125, 91
            else:
                r_c, g_c, b_c = 46, 125, 91
            if a2_name:
                tone_fac = (0.76, 0.88, 1.00, 1.15, 1.30)[sum((i + 1) * ord(ch) for i, ch in enumerate(a2_name)) % 5]
            else:
                tone_fac = 1.0
            tone_hex = f"#{max(0,min(255,int(r_c*tone_fac))):02x}{max(0,min(255,int(g_c*tone_fac))):02x}{max(0,min(255,int(b_c*tone_fac))):02x}"
            bg = "#1B3A57" if nid == "WWW_CLOUD" else tone_hex
            card = tk.Frame(inner, bg=bg, bd=2, relief=tk.RIDGE, width=245, height=118, padx=8, pady=6)
            card.grid(row=r, column=c, padx=8, pady=8)
            card.pack_propagate(False)

            a1_lbl = self.infer_area_for_node(node) or "-"
            tk.Label(card, text=f"[{a1_lbl}] {node.get('label', nid)}"[:24], font=("Yu Gothic UI", 9, "bold"), fg="white", bg=bg, anchor="w").pack(fill=tk.X)
            tk.Label(card, text=f"IP: {node.get('ip') or '-'}", font=("Consolas", 8), fg="#D5F5E3", bg=bg, anchor="w").pack(fill=tk.X)
            spd_txt = f"{st} ({node.get('rtt_ms', '-')}ms) {node.get('speed_mbps', 0):.1f}Mbps" if st == "ONLINE" else st
            tk.Label(card, text=spd_txt, font=("Consolas", 8, "bold"), fg="#F9E79F", bg=bg, anchor="w").pack(fill=tk.X)
            tk.Label(card, text=f"階層: {ROLE_HIERARCHY.get(node.get('role', 'END_PC'), {}).get('label', '')}", font=("Yu Gothic UI", 7), fg="#ECEFF4", bg=bg, anchor="w").pack(fill=tk.X)

            if node.get("role") in ("L3_SW", "L2_SW"):
                tk.Button(card, text="⚙ ポートマネージャー", command=lambda target_id=nid: self.open_port_manager_window(initial_sw_id=target_id),
                          bg="#B85D3B", fg="white", font=("Yu Gothic UI", 7, "bold"), relief=tk.FLAT, pady=1).pack(fill=tk.X, pady=(3, 0))
            else:
                tk.Label(card, text=f"メモ: {node.get('memo') or node.get('dns') or '-'}", font=("Yu Gothic UI", 7), fg="#FAD7A0", bg=bg, anchor="w").pack(fill=tk.X)

            card.bind("<Double-Button-1>", lambda e, target_id=nid: self.open_single_node_editor(target_id))

        _bind_wheel_recursive(self.grid_frame)

    # =========================================================================
    # 自動整列
    # =========================================================================
    def _build_site_tree_structure(self, nids, visible_nodes):
        """
        拠点内のノード群から、拠点トップ機器をルートとする木構造 (top_id, children_map) を生成する。
        """
        if not nids:
            return "", {}
        top_id = self._pick_site_top_node(nids, visible_nodes)
        nid_set = set(nids)
        children_map = {nid: [] for nid in nids}
        for nid in nids:
            if nid == top_id:
                continue
            pid = visible_nodes[nid].get("parent", "")
            if pid in nid_set and pid != nid:
                children_map[pid].append(nid)
            else:
                children_map[top_id].append(nid)

        for k in children_map:
            children_map[k].sort(key=lambda i: (
                (visible_nodes[i].get("area2") or "").lower(),
                ROLE_HIERARCHY.get(visible_nodes[i].get("role", "END_PC"), {"rank": 6})["rank"],
                visible_nodes[i].get("label", i).lower()
            ))

        # サイクル・孤立防止のBFS再構築
        clean_children = {nid: [] for nid in nids}
        visited = {top_id}
        queue = [top_id]
        while queue:
            cur = queue.pop(0)
            for ch in children_map.get(cur, []):
                if ch not in visited:
                    visited.add(ch)
                    clean_children[cur].append(ch)
                    queue.append(ch)
        for nid in nids:
            if nid not in visited:
                visited.add(nid)
                clean_children[top_id].append(nid)
        return top_id, clean_children

    def _segments_intersect(self, p1, p2, p3, p4):
        """2次元線分 (p1-p2) と (p3-p4) が端点を除いて交差するか判定する。"""
        ax, ay = p1
        bx, by = p2
        cx, cy = p3
        dx, dy = p4
        if max(ax, bx) < min(cx, dx) or max(cx, dx) < min(ax, bx):
            return False
        if max(ay, by) < min(cy, dy) or max(cy, dy) < min(ay, by):
            return False

        def _ccw(u, v, w):
            return (w[1] - u[1]) * (v[0] - u[0]) > (v[1] - u[1]) * (w[0] - u[0])

        if (p1 == p3 or p1 == p4 or p2 == p3 or p2 == p4):
            return False
        return (_ccw(p1, p3, p4) != _ccw(p2, p3, p4)) and (_ccw(p1, p2, p3) != _ccw(p1, p2, p4))

    def _optimize_tree_route_crossings(self, top_id, children_map, raw_pos, sz):
        """
        各親ノード配下の兄弟ノードの並び順・角度を最適化し、親-子エッジ同士の交差を減らす。
        """
        def _count_crossings(edges):
            cnt = 0
            n_e = len(edges)
            for i in range(n_e):
                u1, v1 = edges[i]
                for j in range(i + 1, n_e):
                    u2, v2 = edges[j]
                    if self._segments_intersect(raw_pos[u1], raw_pos[v1], raw_pos[u2], raw_pos[v2]):
                        cnt += 1
            return cnt

        # 親ごとに兄弟子ノードを親との方位角順に並べ、必要ならスワップして交差数を最小化
        for parent_id, chs in children_map.items():
            if len(chs) < 2 or parent_id not in raw_pos:
                continue
            px, py = raw_pos[parent_id]
            chs.sort(key=lambda c: math.atan2(raw_pos[c][1] - py, raw_pos[c][0] - px))
            coords = [raw_pos[c] for c in chs]
            for idx_c, c in enumerate(chs):
                raw_pos[c] = coords[idx_c]

        edges = []
        for p_id, chs in children_map.items():
            if p_id in raw_pos:
                for c_id in chs:
                    if c_id in raw_pos:
                        edges.append((p_id, c_id))

        best_cross = _count_crossings(edges)
        if best_cross == 0:
            return

        for _ in range(3):
            improved = False
            for p_id, chs in children_map.items():
                if len(chs) < 2:
                    continue
                for i in range(len(chs)):
                    for j in range(i + 1, len(chs)):
                        a, b = chs[i], chs[j]
                        if a not in raw_pos or b not in raw_pos:
                            continue
                        raw_pos[a], raw_pos[b] = raw_pos[b], raw_pos[a]
                        new_cross = _count_crossings(edges)
                        if new_cross < best_cross:
                            best_cross = new_cross
                            chs[i], chs[j] = b, a
                            improved = True
                        else:
                            raw_pos[a], raw_pos[b] = raw_pos[b], raw_pos[a]
            if not improved or best_cross == 0:
                break

    def _dist_point_to_segment(self, px, py, ax, ay, bx, by):
        """点 (px, py) と線分 (ax, ay)-(bx, by) の最短距離を返す。"""
        vx, vy = bx - ax, by - ay
        wx, wy = px - ax, py - ay
        len_sq = vx * vx + vy * vy
        if len_sq < 1e-9:
            return math.hypot(px - ax, py - ay)
        t = max(0.0, min(1.0, (wx * vx + wy * vy) / len_sq))
        proj_x = ax + t * vx
        proj_y = ay + t * vy
        return math.hypot(px - proj_x, py - proj_y)

    def _separate_nodes_from_segments(self, top_id, children_map, raw_pos, sz):
        """
        各ノードカードが、自分に接続する線分以外のエッジ線分と重なる場合に、
        線分の法線方向へカード位置を押し出して重なりを減らし、機器増加時の密集を緩和する。
        """
        edges = []
        for p_id, chs in children_map.items():
            if p_id in raw_pos:
                for c_id in chs:
                    if c_id in raw_pos:
                        edges.append((p_id, c_id))

        if not edges:
            return

        n_total = max(1, len(raw_pos))
        scale_factor = 1.0 + min(0.65, max(0.0, (n_total - 12) * 0.015))
        for _ in range(40):
            moved = False
            for nid, (nx, ny) in list(raw_pos.items()):
                if nid == top_id:
                    continue
                nw, nh = sz.get(nid, (220.0, 90.0))
                clear_r = (max(nw, nh) * 0.48 + 34.0) * scale_factor
                for u, v in edges:
                    if nid in (u, v):
                        continue
                    ax, ay = raw_pos[u]
                    bx, by = raw_pos[v]
                    d = self._dist_point_to_segment(nx, ny, ax, ay, bx, by)
                    if d < clear_r:
                        sx, sy = bx - ax, by - ay
                        slen = math.hypot(sx, sy)
                        if slen > 1e-6:
                            perp_x, perp_y = -sy / slen, sx / slen
                            cross_z = sx * (ny - ay) - sy * (nx - ax)
                            sgn = 1.0 if cross_z >= 0 else -1.0
                            push = min(64.0, (clear_r - d) * 0.72 + 8.0)
                            raw_pos[nid] = (nx + perp_x * push * sgn, ny + perp_y * push * sgn)
                            nx, ny = raw_pos[nid]
                            moved = True
            if not moved:
                break

    def _layout_site_radial_fan(self, nids, visible_nodes, quadrant="NE"):
        """
        【高精度・放射状エリア拡張レイアウト（多台数ハブ分散＋線分非貫通＋エリア自動拡張）】
        ・多台数（8台以上）の配下機器は同心円／扇形リング（2重リング）へ分散配置し、
          画像(image_2f9edc.png)のような密集スターによる線分貫通やカード重なりを抑える
        ・エリア①・子エリア②の余白をノード数と階層深度に応じて広く自動確保する
        """
        top_id, children_map = self._build_site_tree_structure(nids, visible_nodes)
        if not top_id:
            return {}, 380.0, 260.0

        sz = {nid: self._calc_node_card_size(visible_nodes[nid]) for nid in nids}

        base_angle_map = {
            "NE": -math.radians(32.0),
            "NW": -math.radians(148.0),
            "SE":  math.radians(32.0),
            "SW":  math.radians(148.0),
            "N":  -math.radians(90.0),
            "S":   math.radians(90.0),
            "E":   0.0,
            "W":   math.pi,
        }
        main_ang = base_angle_map.get(quadrant, math.radians(32.0))

        leaf_cnt = {}
        def _count_leaves(u):
            chs = children_map.get(u, [])
            if not chs:
                leaf_cnt[u] = 1
            else:
                leaf_cnt[u] = sum(_count_leaves(c) for c in chs)
            return leaf_cnt[u]
        _count_leaves(top_id)

        raw_pos = {top_id: (0.0, 0.0)}

        def _place_children(u, incoming_ang, depth):
            chs = children_map.get(u, [])
            if not chs:
                return
            ux, uy = raw_pos[u]
            uw, uh = sz[u]
            n_ch = len(chs)
            avg_cw = sum(sz[c][0] for c in chs) / max(1, n_ch)
            avg_ch = sum(sz[c][1] for c in chs) / max(1, n_ch)

            if n_ch == 1:
                c = chs[0]
                cw, ch = sz[c]
                step_r = max(430.0, math.hypot((uw + cw) * 0.78, (uh + ch) * 1.15) + 165.0)
                raw_pos[c] = (ux + step_r * math.cos(incoming_ang), uy + step_r * math.sin(incoming_ang))
                _place_children(c, incoming_ang, depth + 1)
                return

            # 子エリア②（部屋/フロア）が複数あるグループは、サブエリアごとに扇形/ブロックを広く分離
            by_sub = {}
            sub_order = []
            for c in chs:
                a2_k = (visible_nodes[c].get("area2") or "").strip() or f"__SINGLE_{c}__"
                if a2_k not in by_sub:
                    by_sub[a2_k] = []
                    sub_order.append(a2_k)
                by_sub[a2_k].append(c)

            if len(sub_order) >= 2 and n_ch >= 6:
                n_groups = len(sub_order)
                grp_cols = min(3, n_groups)
                grp_pitch_x = max(680.0, avg_cw * 2.8 + 210.0)
                grp_pitch_y = max(560.0, avg_ch * 5.2 + 210.0)
                dir_y = 1.0 if math.sin(incoming_ang) >= 0 else -1.0
                start_y = uy + dir_y * (uh / 2.0 + avg_ch / 2.0 + 210.0)

                for g_idx, g_key in enumerate(sub_order):
                    g_members = by_sub[g_key]
                    gr_i = g_idx // grp_cols
                    gc_i = g_idx % grp_cols
                    row_g_cnt = min(grp_cols, n_groups - gr_i * grp_cols)
                    gx_center = ux + (gc_i - (row_g_cnt - 1) / 2.0) * grp_pitch_x
                    gy_base = start_y + dir_y * (gr_i * grp_pitch_y)

                    m_cnt = len(g_members)
                    m_cols = min(3, max(1, m_cnt))
                    m_col_p = max(320.0, avg_cw + 96.0)
                    m_row_p = max(190.0, avg_ch + 92.0)
                    for m_i, c in enumerate(g_members):
                        mr = m_i // m_cols
                        mc = m_i % m_cols
                        mc_row = min(m_cols, m_cnt - mr * m_cols)
                        cx = gx_center + (mc - (mc_row - 1) / 2.0) * m_col_p
                        cy = gy_base + dir_y * (mr * m_row_p)
                        raw_pos[c] = (cx, cy)
                        _place_children(c, incoming_ang, depth + 1)
                return

            # 多台数ハブ（8台以上）は親ノード周囲に広角扇形＋2重同心円リングへ分散配置し、線分貫通を防止
            if n_ch >= 8:
                fan_span = min(math.radians(235.0), math.radians(135.0 + n_ch * 3.5))
                inner_cnt = max(4, int(round(n_ch * 0.45)))
                outer_cnt = n_ch - inner_cnt
                ring1_r = max(560.0, avg_cw * (n_ch * 0.14) + 380.0)
                ring2_r = ring1_r + max(250.0, avg_ch * 2.4 + 90.0)

                for idx_c, c in enumerate(chs):
                    if idx_c < inner_cnt:
                        denom = max(1, inner_cnt - 1)
                        frac = (idx_c / denom) - 0.5
                        ang_c = incoming_ang + frac * fan_span
                        r_c = ring1_r + ((idx_c % 2) * 48.0)
                    else:
                        o_i = idx_c - inner_cnt
                        denom_o = max(1, outer_cnt - 1)
                        frac_o = (o_i / denom_o) - 0.5
                        ang_c = incoming_ang + frac_o * (fan_span * 1.06)
                        r_c = ring2_r + ((o_i % 2) * 52.0)
                    raw_pos[c] = (ux + r_c * math.cos(ang_c), uy + r_c * math.sin(ang_c))
                    _place_children(c, ang_c, depth + 1)
                return

            if depth <= 2:
                spread = min(math.radians(245.0), math.radians(88.0 * (n_ch - 1)))
            else:
                spread = min(math.radians(185.0), math.radians(66.0 * (n_ch - 1)))

            min_arc_step = max(avg_cw * 1.55, avg_ch * 2.8) + 170.0
            rad_by_arc = (min_arc_step * max(1, n_ch - 1)) / max(0.65, spread)
            base_r = max(560.0, (uw + avg_cw) * 1.15 + 210.0, rad_by_arc)

            total_w = sum(leaf_cnt[c] for c in chs)
            cur_a = incoming_ang - spread / 2.0
            for idx_c, c in enumerate(chs):
                share = spread * (leaf_cnt[c] / max(1, total_w))
                c_ang = cur_a + share / 2.0
                cur_a += share
                stagger = (base_r * (0.35 if idx_c % 2 == 1 else 0.0)) + ((base_r * 0.18) if (n_ch >= 4 and idx_c % 3 == 2) else 0.0)
                r_use = base_r + stagger
                raw_pos[c] = (ux + r_use * math.cos(c_ang), uy + r_use * math.sin(c_ang))
                _place_children(c, c_ang, depth + 1)

        _place_children(top_id, main_ang, 0)
        self._optimize_tree_route_crossings(top_id, children_map, raw_pos, sz)
        self._separate_nodes_from_segments(top_id, children_map, raw_pos, sz)

        # ノードカード同士の重なり完全除去（反発押し出し）
        node_list = list(raw_pos.keys())
        for _ in range(72):
            moved = False
            for i in range(len(node_list)):
                for j in range(i + 1, len(node_list)):
                    u, v = node_list[i], node_list[j]
                    ux, uy = raw_pos[u]
                    vx, vy = raw_pos[v]
                    a2_u = (visible_nodes[u].get("area2") or "").strip()
                    a2_v = (visible_nodes[v].get("area2") or "").strip()
                    same_a2 = bool(a2_u) and (a2_u == a2_v)
                    diff_a2 = bool(a2_u or a2_v) and (not same_a2)
                    pad_x_uv = 92.0 if same_a2 else (235.0 if diff_a2 else 175.0)
                    pad_y_uv = 84.0 if same_a2 else (210.0 if diff_a2 else 158.0)
                    min_dx = (sz[u][0] + sz[v][0]) / 2.0 + pad_x_uv
                    min_dy = (sz[u][1] + sz[v][1]) / 2.0 + pad_y_uv
                    dx = vx - ux
                    dy = vy - uy
                    if abs(dx) < min_dx and abs(dy) < min_dy:
                        ov_x = min_dx - abs(dx)
                        ov_y = min_dy - abs(dy)
                        if ov_x < ov_y:
                            push = (ov_x / 2.0 + 5.0) * (1.0 if dx >= 0 else -1.0)
                            if u != top_id:
                                raw_pos[u] = (ux - push, uy)
                                raw_pos[v] = (vx + push, vy)
                            else:
                                raw_pos[v] = (vx + push * 2.0, vy)
                        else:
                            push = (ov_y / 2.0 + 5.0) * (1.0 if dy >= 0 else -1.0)
                            if u != top_id:
                                raw_pos[u] = (ux, uy - push)
                                raw_pos[v] = (vx, vy + push)
                            else:
                                raw_pos[v] = (vx, vy + push * 2.0)
                        moved = True
            if not moved:
                break

        # 押し出し後にもう一度線分非接触と交差最適化を適用し、配置の安定性を高める
        self._separate_nodes_from_segments(top_id, children_map, raw_pos, sz)

        # エリアサイズを自動判別で広めに確保（ノード数・子エリア数に応じて拡幅）
        n_area_nodes = len(node_list)
        n_sub_rooms = len({(visible_nodes[i].get("area2") or "").strip() for i in node_list if (visible_nodes[i].get("area2") or "").strip()})
        auto_wide = min(520.0, max(0.0, (n_area_nodes - 4) * 10.0 + n_sub_rooms * 65.0))
        pad_x = 135.0 + auto_wide * 0.55
        pad_top = 140.0 + auto_wide * 0.50
        pad_bot = 120.0 + auto_wide * 0.50

        min_x = min(raw_pos[nid][0] - sz[nid][0] / 2.0 for nid in node_list)
        max_x = max(raw_pos[nid][0] + sz[nid][0] / 2.0 for nid in node_list)
        min_y = min(raw_pos[nid][1] - sz[nid][1] / 2.0 for nid in node_list)
        max_y = max(raw_pos[nid][1] + sz[nid][1] / 2.0 for nid in node_list)

        block_w = max(380.0, (max_x - min_x) + pad_x * 2.0)
        block_h = max(260.0, (max_y - min_y) + pad_top + pad_bot)

        # 同一エリア①内の子エリア②（部屋/フロア枠）同士が重ならないようグループ単位で分離調整
        sub_groups = {}
        for nid in node_list:
            a2_k = (visible_nodes[nid].get("area2") or "").strip()
            if a2_k:
                sub_groups.setdefault(a2_k, []).append(nid)

        if len(sub_groups) >= 2:
            sub_keys = list(sub_groups.keys())
            sub_rects = []
            for sk in sub_keys:
                members = sub_groups[sk]
                sx1 = min(raw_pos[m][0] - sz[m][0] / 2.0 - 20.0 for m in members)
                sy1 = min(raw_pos[m][1] - sz[m][1] / 2.0 - 34.0 for m in members)
                sx2 = max(raw_pos[m][0] + sz[m][0] / 2.0 + 20.0 for m in members)
                sy2 = max(raw_pos[m][1] + sz[m][1] / 2.0 + 18.0 for m in members)
                sub_rects.append((sx1, sy1, sx2, sy2))

            adj_sub_rects = self._separate_area_rects(sub_rects, min_gap=54.0)
            for idx_s, sk in enumerate(sub_keys):
                ox1, oy1, _, _ = sub_rects[idx_s]
                nx1, ny1, _, _ = adj_sub_rects[idx_s]
                sdx, sdy = nx1 - ox1, ny1 - oy1
                if abs(sdx) > 0.1 or abs(sdy) > 0.1:
                    for m in sub_groups[sk]:
                        rx_o, ry_o = raw_pos[m]
                        raw_pos[m] = (rx_o + sdx, ry_o + sdy)

            # 子エリア②を動かした分も含めて、エリア①の外枠サイズを再計算
            min_x = min(raw_pos[nid][0] - sz[nid][0] / 2.0 - 24.0 for nid in node_list)
            max_x = max(raw_pos[nid][0] + sz[nid][0] / 2.0 + 24.0 for nid in node_list)
            min_y = min(raw_pos[nid][1] - sz[nid][1] / 2.0 - 36.0 for nid in node_list)
            max_y = max(raw_pos[nid][1] + sz[nid][1] / 2.0 + 22.0 for nid in node_list)
            block_w = max(380.0, (max_x - min_x) + pad_x * 2.0)
            block_h = max(260.0, (max_y - min_y) + pad_top + pad_bot)

        rel_pos = {}
        for nid in node_list:
            rx = (raw_pos[nid][0] - min_x) + pad_x
            ry = (raw_pos[nid][1] - min_y) + pad_top
            rel_pos[nid] = (rx, ry)

        return rel_pos, block_w, block_h

    def _infer_area_quadrant_from_cloud(self, area_cx, area_cy):
        """WWW_CLOUD の現在位置から見て、対象エリアがどの象限(NW/NE/SW/SE)にあるかを判定する。"""
        cloud = self.nodes.get("WWW_CLOUD")
        if not cloud:
            return "SE"
        dx = area_cx - cloud["x"]
        dy = area_cy - cloud["y"]
        if dy < 0:
            return "NW" if dx < 0 else "NE"
        return "SW" if dx < 0 else "SE"

    def auto_layout(self):
        """
        【自動整列（動的コーナー反転 ＋ 斜め内向き→放射状展開 ＋ エリア枠自動フィット）】
        1. エリアやWWWクラウドが現在どこにあっても、WWWとの位置関係から象限(NW/NE/SW/SE)を毎回再判定
        2. トップ機器をWWWに一番近い角へ移動し、中央方向へ斜め→放射状に綺麗に展開
        3. 全ノードがエリア枠から絶対にはみ出さないよう、エリア枠を自動でフィット
        """
        visible_nodes = {nid: n for nid, n in self.nodes.items() if not n.get("hidden", False)}
        if not visible_nodes:
            return

        self._enforce_site_star_tree_parents(visible_nodes, force_rebuild=False)
        self.validate_topology_structure()

        has_any_area_box = any(ad.get("x1") is not None for ad in self.area_defs)
        if not has_any_area_box:
            self.reset_topology_layout()
            return

        area_groups = {}
        for nid, n in visible_nodes.items():
            if nid == "WWW_CLOUD":
                continue
            aname = self.infer_area_for_node(n) if self.bg_config.get("show_areas", True) else ""
            group_key = aname if aname else "__UNASSIGNED__"
            area_groups.setdefault(group_key, []).append(nid)

        for gkey, nids in area_groups.items():
            if gkey == "__UNASSIGNED__":
                continue
            adef = self.get_area_def_by_name(gkey)
            rect = self.compute_area_rect(gkey, visible_nodes)
            if not rect:
                continue
            wx1, wy1, wx2, wy2 = rect
            cur_w = max(240.0, wx2 - wx1)
            cur_h = max(160.0, wy2 - wy1)
            acx, acy = (wx1 + wx2) / 2.0, (wy1 + wy2) / 2.0
            quad = self._infer_area_quadrant_from_cloud(acx, acy)

            rel_pos, req_w, req_h = self._layout_site_radial_fan(nids, visible_nodes, quadrant=quad)

            # ノード数・広がりに合わせてエリア枠を自動拡幅（既存枠より広い要件が出たらそのまま拡幅）
            final_w = max(cur_w * 0.92, req_w)
            final_h = max(cur_h * 0.92, req_h)
            if quad == "NW":
                new_x1, new_y1 = wx2 - final_w, wy2 - final_h
            elif quad == "NE":
                new_x1, new_y1 = wx1, wy2 - final_h
            elif quad == "SW":
                new_x1, new_y1 = wx2 - final_w, wy1
            else:  # "SE"
                new_x1, new_y1 = wx1, wy1

            if adef and not adef.get("locked", False):
                adef["x1"], adef["y1"], adef["x2"], adef["y2"] = new_x1, new_y1, new_x1 + final_w, new_y1 + final_h

            off_x = new_x1 + (final_w - req_w) / 2.0
            off_y = new_y1 + (final_h - req_h) / 2.0
            for nid, (rx, ry) in rel_pos.items():
                self.nodes[nid]["x"] = off_x + rx
                self.nodes[nid]["y"] = off_y + ry

        unassigned = area_groups.get("__UNASSIGNED__", [])
        if unassigned:
            rel_pos, req_w, req_h = self._layout_site_radial_fan(unassigned, visible_nodes, quadrant="SE")
            cloud = self.nodes.get("WWW_CLOUD")
            cx_base = (cloud["x"] - req_w / 2.0) if cloud else 400.0
            base_y = max((n["y"] for nid, n in visible_nodes.items() if nid not in unassigned), default=400.0) + 180.0
            for nid, (rx, ry) in rel_pos.items():
                self.nodes[nid]["x"] = cx_base + rx
                self.nodes[nid]["y"] = base_y + ry

        area_rects_idx = []
        area_rects_list = []
        for idx_a, adef in enumerate(self.area_defs):
            if adef.get("x1") is not None and adef.get("x2") is not None:
                area_rects_idx.append(idx_a)
                area_rects_list.append((float(adef["x1"]), float(adef["y1"]), float(adef["x2"]), float(adef["y2"])))
        if len(area_rects_list) >= 2:
            fixed_set = {i for i, a_i in enumerate(area_rects_idx) if self.area_defs[a_i].get("locked", False)}
            adj_rects = self._separate_area_rects(area_rects_list, min_gap=85.0, fixed_indices=fixed_set)
            for k_i, a_i in enumerate(area_rects_idx):
                ox1, oy1, _, _ = area_rects_list[k_i]
                nx1, ny1, nx2, ny2 = adj_rects[k_i]
                dx_a, dy_a = nx1 - ox1, ny1 - oy1
                adef = self.area_defs[a_i]
                adef["x1"], adef["y1"], adef["x2"], adef["y2"] = nx1, ny1, nx2, ny2
                if abs(dx_a) > 0.1 or abs(dy_a) > 0.1:
                    for nid, n in self.nodes.items():
                        if nid != "WWW_CLOUD" and not n.get("hidden") and self.infer_area_for_node(n) == adef["name"]:
                            n["x"] += dx_a
                            n["y"] += dy_a

        self._save_settings()
        self.draw_topology_map()

    def reset_topology_layout_confirm(self):
        self.reset_topology_layout()

    def reset_topology_layout(self):
        """
        【トポロジー初期化（中央WWW ＋ 均等コンパクト距離・放射状展開）】
        ・1〜4拠点: 4隅（NW/NE/SW/SE）に、小エリアも大エリアもWWW外周から同じコンパクト距離で配置
        ・5拠点以上: WWW周囲に重ならない最短距離で放射配置（小エリアが遠くへ飛ばないようエリアサイズ別に近接探索）
        """
        visible_nodes = {nid: n for nid, n in self.nodes.items() if not n.get("hidden", False)}
        if not visible_nodes:
            return

        for ad in self.area_defs:
            if not ad.get("locked", False):
                ad["x1"] = ad["y1"] = ad["x2"] = ad["y2"] = None

        self._enforce_site_star_tree_parents(visible_nodes, force_rebuild=True)
        self.validate_topology_structure()

        area_groups = {}
        for nid, n in visible_nodes.items():
            if nid == "WWW_CLOUD":
                continue
            aname = self.infer_area_for_node(n) if self.bg_config.get("show_areas", True) else ""
            group_key = aname if aname else "__UNASSIGNED__"
            area_groups.setdefault(group_key, []).append(nid)

        ordered_area_names = [a["name"] for a in self.area_defs if a["name"] in area_groups]
        for k in sorted(area_groups.keys()):
            if k not in ordered_area_names and k != "__UNASSIGNED__":
                ordered_area_names.append(k)
        if "__UNASSIGNED__" in area_groups:
            ordered_area_names.append("__UNASSIGNED__")

        n_blocks = len(ordered_area_names)
        if n_blocks == 0:
            return

        if n_blocks == 1:
            quad_seq = ["NE"]
        elif n_blocks == 2:
            quad_seq = ["NW", "NE"]
        elif n_blocks == 3:
            quad_seq = ["NW", "NE", "SE"]
        elif n_blocks == 4:
            quad_seq = ["NW", "NE", "SW", "SE"]
        else:
            quad_seq = []
            for i in range(n_blocks):
                ang = -3.0 * math.pi / 4.0 + (2.0 * math.pi * i) / n_blocks
                ca, sa = math.cos(ang), math.sin(ang)
                if sa < 0:
                    quad_seq.append("NW" if ca < 0 else "NE")
                else:
                    quad_seq.append("SW" if ca < 0 else "SE")

        block_layouts = []
        for idx_b, gkey in enumerate(ordered_area_names):
            q = quad_seq[idx_b]
            rel_pos, bw, bh = self._layout_site_radial_fan(area_groups[gkey], visible_nodes, quadrant=q)
            block_layouts.append({"key": gkey, "quad": q, "bw": bw, "bh": bh, "rel_pos": rel_pos})

        center_x, center_y = 2200.0, 1500.0
        if "WWW_CLOUD" in self.nodes:
            self.nodes["WWW_CLOUD"]["x"] = center_x
            self.nodes["WWW_CLOUD"]["y"] = center_y
        cloud_w, cloud_h = self._calc_node_card_size(self.nodes["WWW_CLOUD"]) if "WWW_CLOUD" in self.nodes else (280.0, 125.0)

        # エリアトップ（RT/FW/上位SW）が中央WWWに近づき、配下が放射状へ展開する配置
        cloud_rect = (
            center_x - cloud_w / 2.0 - 45.0,
            center_y - cloud_h / 2.0 - 45.0,
            center_x + cloud_w / 2.0 + 45.0,
            center_y + cloud_h / 2.0 + 45.0,
        )
        placed_rects = [cloud_rect]

        def _overlaps(r1, r2, margin=95.0):
            return not (r1[2] + margin <= r2[0] or r2[2] + margin <= r1[0] or r1[3] + margin <= r2[1] or r2[3] + margin <= r1[1])

        for idx_b, blk in enumerate(block_layouts):
            gkey = blk["key"]
            adef = self.get_area_def_by_name(gkey)
            if adef and adef.get("locked", False):
                continue

            bw, bh, q = blk["bw"], blk["bh"], blk["quad"]
            ang = -3.0 * math.pi / 4.0 + (2.0 * math.pi * idx_b) / max(1, n_blocks)
            ca, sa = math.cos(ang), math.sin(ang)
            dist = max(cloud_w, cloud_h) * 0.52 + 120.0
            bx = center_x + dist * ca - bw / 2.0
            by = center_y + dist * sa - bh / 2.0
            for _ in range(120):
                cand_r = (center_x + dist * ca - bw / 2.0, center_y + dist * sa - bh / 2.0,
                          center_x + dist * ca + bw / 2.0, center_y + dist * sa + bh / 2.0)
                if not any(_overlaps(cand_r, pr, margin=95.0) for pr in placed_rects):
                    bx, by = cand_r[0], cand_r[1]
                    break
                dist += 55.0

            placed_rects.append((bx, by, bx + bw, by + bh))
            for nid, (rx, ry) in blk["rel_pos"].items():
                self.nodes[nid]["x"] = bx + rx
                self.nodes[nid]["y"] = by + ry

            # 拠点トップ機器を中央WWW寄りの辺へ引き寄せ、配下ノードも連動移動
            g_nids = area_groups.get(gkey, [])
            if g_nids:
                non_core_g = [n_i for n_i in g_nids if n_i != "CORE_PC"]
                top_g = self._pick_site_top_node(non_core_g or g_nids, visible_nodes)
                if top_g in self.nodes:
                    t_dx = (center_x - self.nodes[top_g]["x"]) * 0.28
                    t_dy = (center_y - self.nodes[top_g]["y"]) * 0.28
                    for n_i in g_nids:
                        self.nodes[n_i]["x"] += t_dx
                        self.nodes[n_i]["y"] += t_dy

            if adef:
                g_xs1 = [self.nodes[n_i]["x"] - self._calc_node_card_size(self.nodes[n_i])[0] / 2.0 - 45.0 for n_i in g_nids]
                g_xs2 = [self.nodes[n_i]["x"] + self._calc_node_card_size(self.nodes[n_i])[0] / 2.0 + 45.0 for n_i in g_nids]
                g_ys1 = [self.nodes[n_i]["y"] - self._calc_node_card_size(self.nodes[n_i])[1] / 2.0 - 55.0 for n_i in g_nids]
                g_ys2 = [self.nodes[n_i]["y"] + self._calc_node_card_size(self.nodes[n_i])[1] / 2.0 + 35.0 for n_i in g_nids]
                if g_xs1:
                    adef["x1"], adef["y1"], adef["x2"], adef["y2"] = min(g_xs1), min(g_ys1), max(g_xs2), max(g_ys2)
                else:
                    adef["x1"], adef["y1"], adef["x2"], adef["y2"] = bx, by, bx + bw, by + bh

        area_rects_idx = []
        area_rects_list = []
        for idx_a, adef in enumerate(self.area_defs):
            if adef.get("x1") is not None and adef.get("x2") is not None:
                area_rects_idx.append(idx_a)
                area_rects_list.append((float(adef["x1"]), float(adef["y1"]), float(adef["x2"]), float(adef["y2"])))
        if len(area_rects_list) >= 2:
            fixed_set = {i for i, a_i in enumerate(area_rects_idx) if self.area_defs[a_i].get("locked", False)}
            adj_rects = self._separate_area_rects(area_rects_list, min_gap=80.0, fixed_indices=fixed_set)
            for k_i, a_i in enumerate(area_rects_idx):
                ox1, oy1, _, _ = area_rects_list[k_i]
                nx1, ny1, nx2, ny2 = adj_rects[k_i]
                dx_a, dy_a = nx1 - ox1, ny1 - oy1
                adef = self.area_defs[a_i]
                adef["x1"], adef["y1"], adef["x2"], adef["y2"] = nx1, ny1, nx2, ny2
                if abs(dx_a) > 0.1 or abs(dy_a) > 0.1:
                    for nid, n in self.nodes.items():
                        if nid != "WWW_CLOUD" and not n.get("hidden") and self.infer_area_for_node(n) == adef["name"]:
                            n["x"] += dx_a
                            n["y"] += dy_a

        self._save_settings()
        self.fit_to_screen()

    # =========================================================================
    # 60fps 速度連動・通信量可視化アニメーション
    # =========================================================================
    def toggle_route_animation(self):
        if self.view_mode != "Map":
            self.view_mode = "Map"
            self._rebuild_toolbar_buttons()
            self.draw_view()

        self.anim_active = not self.anim_active
        self._rebuild_toolbar_buttons()
        if self.anim_active:
            self.anim_last_time = time.perf_counter()
            self._build_route_particles(target_nid=self.selected_node_id)
            self._step_route_animation()
        else:
            self.anim_particles.clear()
            self.canvas.delete("ANIM_LAYER")

    def start_route_animation_for_node(self, nid):
        self.selected_node_id = nid
        self.view_mode = "Map"
        self.anim_active = True
        self.anim_last_time = time.perf_counter()
        self._rebuild_toolbar_buttons()
        self._build_route_particles(target_nid=nid)
        self._step_route_animation()

    def _get_path_from_root(self, target_nid):
        chain = []
        visited = set()
        cur = target_nid
        while cur and cur in self.nodes and not self.nodes[cur].get("hidden") and cur not in visited:
            visited.add(cur)
            chain.append(cur)
            cur = self.nodes[cur].get("parent", "")
        chain.reverse()
        return chain

    def _build_route_particles(self, target_nid=None):
        self.anim_particles.clear()
        visible_ids = [nid for nid, n in self.nodes.items() if not n.get("hidden")]
        targets = [target_nid] if (target_nid and target_nid in visible_ids) else visible_ids
        for idx, tid in enumerate(targets):
            path = self._get_path_from_root(tid)
            if len(path) < 2:
                continue
            blocked_seg = -1
            for s_idx in range(len(path) - 1):
                n_to = self.nodes[path[s_idx + 1]]
                if n_to.get("status") == "OFFLINE":
                    blocked_seg = s_idx
                    break

            end_node = self.nodes.get(tid, {})
            spd = end_node.get("speed_mbps", 0.0)
            if target_nid:
                stream_cnt = 4 if spd >= 100.0 else (3 if spd >= 10.0 else 2)
            elif len(visible_ids) >= self.perf_threshold:
                stream_cnt = 1
            else:
                stream_cnt = 3 if spd >= 100.0 else (2 if spd >= 10.0 else 1)

            for stream_i in range(stream_cnt):
                self.anim_particles.append({
                    "path": path,
                    "blocked_seg": blocked_seg,
                    "progress": ((idx * 0.13) + (stream_i / max(1, stream_cnt))) % 1.0,
                    "target": tid,
                    "pulse_phase": stream_i * 2.0
                })

    def _step_route_animation(self):
        if not self.anim_active:
            return
        now = time.perf_counter()
        dt = min(0.05, max(0.005, now - self.anim_last_time))
        self.anim_last_time = now

        for p in self.anim_particles:
            tid = p["target"]
            spd = self.nodes.get(tid, {}).get("speed_mbps", 0.0)
            if spd >= 100.0:
                vel = 0.68
            elif spd >= 20.0:
                vel = 0.44
            elif spd >= 1.0:
                vel = 0.24
            else:
                vel = 0.12

            p["progress"] = (p["progress"] + vel * dt) % 1.0
            p["pulse_phase"] = (p["pulse_phase"] + 5.5 * dt) % (2 * math.pi)

        if self.is_save_mode():
            self.root.after(400, self._step_route_animation)
            return
        if not self.drag_mode:
            self._draw_anim_particles(raise_overlays=True)
        delay_ms = max(16, self.get_quality_spec()["anim_delay_ms"] if self.is_perf_mode() else min(24, self.get_quality_spec()["anim_delay_ms"]))
        self.root.after(delay_ms, self._step_route_animation)

    def _eval_path_point(self, path, progress_val, blocked_seg):
        total_segs = len(path) - 1
        raw_pos = progress_val * total_segs
        seg_idx = min(total_segs - 1, int(raw_pos))
        raw_t = raw_pos - seg_idx
        smooth_t = 0.5 - 0.5 * math.cos(raw_t * math.pi)

        is_blocked = (blocked_seg != -1 and seg_idx >= blocked_seg)
        if is_blocked:
            seg_idx = blocked_seg
            smooth_t = 0.86

        n1 = self.nodes.get(path[seg_idx])
        n2 = self.nodes.get(path[seg_idx + 1])
        if not n1 or not n2 or n1.get("hidden") or n2.get("hidden"):
            return None, None, False
        x1, y1 = self._world_to_screen(n1["x"], n1["y"])
        x2, y2 = self._world_to_screen(n2["x"], n2["y"])
        return x1 + (x2 - x1) * smooth_t, y1 + (y2 - y1) * smooth_t, is_blocked

    def _draw_anim_particles(self, raise_overlays=True):
        self.canvas.delete("ANIM_LAYER")
        if self.view_mode != "Map":
            return

        for p in self.anim_particles:
            path = p["path"]
            if len(path) < 2:
                continue
            blocked_seg = p["blocked_seg"]
            px, py, is_blocked = self._eval_path_point(path, p["progress"], blocked_seg)
            if px is None:
                continue

            tid = p["target"]
            end_node = self.nodes.get(tid, {})
            spd = end_node.get("speed_mbps", 0.0)

            if spd >= 100.0:
                base_r = max(5.2, 7.5 * self.zoom)
                trail_cols = ["#004D40", "#00897B", "#00E676", "#1DE9B6"]
                head_col = "#00FFA3"
            elif spd >= 10.0:
                base_r = max(4.2, 6.0 * self.zoom)
                trail_cols = ["#1B5E20", "#2E7D32", "#43A047", "#69F0AE"]
                head_col = "#00E676"
            elif spd >= 1.0:
                base_r = max(3.6, 5.0 * self.zoom)
                trail_cols = ["#7F6000", "#B7950B", "#F1C40F", "#F7DC6F"]
                head_col = "#FFD54F"
            else:
                base_r = max(3.0, 4.2 * self.zoom)
                trail_cols = ["#78281F", "#B03A2E", "#E67E22", "#F39C12"]
                head_col = "#FF7043"

            if is_blocked:
                pulse_r = base_r * (1.4 + 0.55 * math.sin(p["pulse_phase"]))
                self.canvas.create_oval(px - pulse_r, py - pulse_r, px + pulse_r, py + pulse_r,
                                        outline="#FF5252", width=2, tags="ANIM_LAYER")
                self.canvas.create_oval(px - base_r*1.2, py - base_r*1.2, px + base_r*1.2, py + base_r*1.2,
                                        fill="#E74C3C", outline="#FFFFFF", width=1.5, tags="ANIM_LAYER")
                self.canvas.create_text(px, py - base_r*2.5, text="✕ 通信遮断", fill="#FF6B6B",
                                        font=("Yu Gothic UI", max(7, int(8 * self.zoom)), "bold"), tags="ANIM_LAYER")
            else:
                for t_idx, col in enumerate(trail_cols):
                    lag = (3 - t_idx) * 0.024
                    tp = (p["progress"] - lag) % 1.0
                    tx, ty, tb = self._eval_path_point(path, tp, blocked_seg)
                    if tx is not None and not tb:
                        tr = base_r * (0.45 + 0.16 * t_idx)
                        self.canvas.create_oval(tx - tr, ty - tr, tx + tr, ty + tr,
                                                fill=col, outline="", tags="ANIM_LAYER")

                self.canvas.create_oval(px - base_r*1.25, py - base_r*1.25, px + base_r*1.25, py + base_r*1.25,
                                        fill=head_col, outline="#FFFFFF", width=1.5, tags="ANIM_LAYER")

                if tid == self.selected_node_id and self.zoom >= 0.45:
                    self.canvas.create_text(px, py - base_r*2.2, text=f"{spd:.1f}Mbps", fill=head_col,
                                            font=("Consolas", max(7, int(8 * self.zoom)), "bold"), tags=("ANIM_LAYER", "WORLD"))

        # レイヤー順を厳守: 線(LAYER_LINES) -> 玉(ANIM_LAYER) -> VLAN表示板(LAYER_BADGES) -> 機器カード(LAYER_NODES)
        if raise_overlays:
            try:
                self.canvas.tag_raise("ANIM_LAYER", "LAYER_LINES")
                self.canvas.tag_raise("LAYER_BADGES")
                self.canvas.tag_raise("LAYER_NODES")
            except Exception:
                pass

    # =========================================================================
    # マウス操作
    # =========================================================================
    def _find_node_at(self, sx, sy):
        items = self.canvas.find_overlapping(sx - 2, sy - 2, sx + 2, sy + 2)
        for item in reversed(items):
            for t in self.canvas.gettags(item):
                if t.startswith("NODE_"):
                    return t[5:]
        return None

    def _find_area_action_at(self, sx, sy):
        items = self.canvas.find_overlapping(sx - 3, sy - 3, sx + 3, sy + 3)
        for item in reversed(items):
            for t in self.canvas.gettags(item):
                if t.startswith("SUBAREA_MOVE_"):
                    return ("SUBAREA_MOVE", t[13:])
        for item in reversed(items):
            for t in self.canvas.gettags(item):
                if t.startswith("AREA_RESIZE_"):
                    return ("RESIZE", t[12:])
        for item in reversed(items):
            for t in self.canvas.gettags(item):
                if t.startswith("AREA_MOVE_"):
                    return ("MOVE", t[10:])
        for item in reversed(items):
            for t in self.canvas.gettags(item):
                if t.startswith("AREA_BOX_"):
                    return ("BOX", t[9:])
        return (None, None)

    def _is_cloud_resize_at(self, sx, sy):
        items = self.canvas.find_overlapping(sx - 4, sy - 4, sx + 4, sy + 4)
        for item in reversed(items):
            if "CLOUD_RESIZE" in self.canvas.gettags(item):
                return True
        return False

    def on_canvas_lpress(self, event):
        self.drag_start_x = event.x
        self.drag_start_y = event.y
        self.drag_area_name = None

        if self._is_cloud_resize_at(event.x, event.y):
            self.selected_node_id = "WWW_CLOUD"
            self.drag_mode = "CLOUD_RESIZE"
            self.drag_node_id = "WWW_CLOUD"
            self.canvas.config(cursor="bottom_right_corner")
            self.draw_topology_map()
            return

        nid = self._find_node_at(event.x, event.y)
        if nid and nid in self.nodes:
            self.selected_node_id = nid
            self.drag_mode = "NODE"
            self.drag_node_id = nid
        else:
            a_act, a_name = self._find_area_action_at(event.x, event.y)
            adef = self.get_area_def_by_name(a_name) if (a_name and a_act != "SUBAREA_MOVE") else None
            if a_act == "SUBAREA_MOVE" and a_name:
                self.selected_node_id = None
                self.drag_mode = "SUBAREA_MOVE"
                self.drag_subarea_key = a_name
                self.drag_node_id = None
                self.canvas.config(cursor="fleur")
            elif a_act in ("RESIZE", "MOVE", "BOX") and adef and not adef.get("locked", False):
                visible_nodes = {k: v for k, v in self.nodes.items() if not v.get("hidden", False)}
                rect = self.compute_area_rect(a_name, visible_nodes)
                if rect:
                    adef["x1"], adef["y1"], adef["x2"], adef["y2"] = rect
                self.selected_node_id = None
                self.drag_mode = "AREA_RESIZE" if a_act == "RESIZE" else "AREA_MOVE"
                self.drag_area_name = a_name
                self.drag_node_id = None
                self.canvas.config(cursor="bottom_right_corner" if a_act == "RESIZE" else "fleur")
            else:
                self.selected_node_id = None
                self.drag_mode = "PAN"
                self.drag_node_id = None

        if self.anim_active:
            self._build_route_particles(target_nid=self.selected_node_id)
        self.draw_topology_map()

    def on_canvas_mpress(self, event):
        self.drag_start_x = event.x
        self.drag_start_y = event.y
        self.drag_mode = "PAN"
        self.drag_node_id = None
        self._pan_dirty = False
        self.canvas.config(cursor="fleur")

    def on_canvas_mdrag(self, event):
        dx = event.x - self.drag_start_x
        dy = event.y - self.drag_start_y
        self.drag_start_x = event.x
        self.drag_start_y = event.y
        self.pan_x += dx
        self.pan_y += dy
        self._pan_dirty = True
        self.canvas.move("WORLD", dx, dy)
        self.canvas.move("ANIM_LAYER", dx, dy)

    def _schedule_drag_redraw(self):
        if self._drag_redraw_pending:
            return
        self._drag_redraw_pending = True
        delay = 35 if self.is_perf_mode() else 16

        def _do():
            self._drag_redraw_pending = False
            if self.view_mode == "Map":
                self.draw_topology_map()

        self.root.after(delay, _do)

    def on_canvas_drag(self, event):
        dx = event.x - self.drag_start_x
        dy = event.y - self.drag_start_y
        self.drag_start_x = event.x
        self.drag_start_y = event.y

        if self.drag_mode == "CLOUD_RESIZE":
            wdx, wdy = dx / self.zoom, dy / self.zoom
            self.bg_config["cloud_w"] = max(180.0, min(2200.0, float(self.bg_config.get("cloud_w", 280.0)) + wdx * 2.0))
            self.bg_config["cloud_h"] = max(90.0, min(600.0, float(self.bg_config.get("cloud_h", 125.0)) + wdy * 2.0))
            self._schedule_drag_redraw()
        elif self.drag_mode == "NODE" and self.drag_node_id in self.nodes:
            self.nodes[self.drag_node_id]["x"] += dx / self.zoom
            self.nodes[self.drag_node_id]["y"] += dy / self.zoom
            self._schedule_drag_redraw()
        elif self.drag_mode == "SUBAREA_MOVE" and self.drag_subarea_key:
            a1, a2 = self.drag_subarea_key.split("||", 1)
            wdx, wdy = dx / self.zoom, dy / self.zoom
            for nid, n in self.nodes.items():
                if nid != "WWW_CLOUD" and not n.get("hidden") and self.infer_area_for_node(n) == a1 and (n.get("area2") or "").strip() == a2:
                    n["x"] += wdx
                    n["y"] += wdy
            self._schedule_drag_redraw()
        elif self.drag_mode == "AREA_MOVE" and self.drag_area_name:
            adef = self.get_area_def_by_name(self.drag_area_name)
            if adef and adef.get("x1") is not None:
                wdx, wdy = dx / self.zoom, dy / self.zoom
                adef["x1"] += wdx; adef["x2"] += wdx
                adef["y1"] += wdy; adef["y2"] += wdy
                # リンクしている中の機器も一緒に移動
                for nid, n in self.nodes.items():
                    if nid != "WWW_CLOUD" and not n.get("hidden") and self.infer_area_for_node(n) == self.drag_area_name:
                        n["x"] += wdx
                        n["y"] += wdy
                self._schedule_drag_redraw()
        elif self.drag_mode == "AREA_RESIZE" and self.drag_area_name:
            adef = self.get_area_def_by_name(self.drag_area_name)
            if adef and adef.get("x1") is not None:
                wdx, wdy = dx / self.zoom, dy / self.zoom
                adef["x2"] = max(adef["x1"] + 160.0, adef["x2"] + wdx)
                adef["y2"] = max(adef["y1"] + 110.0, adef["y2"] + wdy)
                self._schedule_drag_redraw()
        elif self.drag_mode == "PAN":
            self.pan_x += dx
            self.pan_y += dy
            self._pan_dirty = True
            self.canvas.move("WORLD", dx, dy)
            self.canvas.move("ANIM_LAYER", dx, dy)

    def on_canvas_release(self, event):
        self.canvas.config(cursor="")
        was_mode = self.drag_mode
        was_pan_dirty = self._pan_dirty
        self.drag_mode = None
        self.drag_node_id = None
        self.drag_area_name = None
        self._pan_dirty = False
        if was_mode in ("NODE", "AREA_MOVE", "AREA_RESIZE", "CLOUD_RESIZE", "SUBAREA_MOVE"):
            self._save_settings()
            self.draw_topology_map()
        elif was_mode == "PAN" and was_pan_dirty:
            self.draw_topology_map()

    def on_canvas_wheel(self, event):
        old_zoom = self.zoom
        factor = 1.12 if event.delta > 0 else 0.88
        new_zoom = max(0.10, min(2.50, old_zoom * factor))
        wx, wy = self._screen_to_world(event.x, event.y)
        self.zoom = new_zoom
        self.pan_x = event.x - wx * self.zoom
        self.pan_y = event.y - wy * self.zoom
        self.lbl_zoom.config(text=f"Zoom: {int(self.zoom * 100)}% (Wheel / Drag)")
        if not self._wheel_redraw_pending:
            self._wheel_redraw_pending = True
            def _do_w():
                self._wheel_redraw_pending = False
                if self.view_mode == "Map":
                    self.draw_topology_map()
            self.root.after(20 if self.is_perf_mode() else 10, _do_w)

    def on_canvas_dclick(self, event):
        nid = self._find_node_at(event.x, event.y)
        if not nid:
            return
        if self.is_manageable_switch(nid):
            self.open_port_manager_window(initial_sw_id=nid)
        else:
            self.open_single_node_editor(nid)

    def on_canvas_rclick(self, event):
        nid = self._find_node_at(event.x, event.y)
        if nid and nid in self.nodes:
            self.selected_node_id = nid
            self.draw_topology_map()
            node = self.nodes[nid]

            menu = tk.Menu(self.root, tearoff=0, bg="#252A34", fg="white", font=("Yu Gothic UI", 9))
            if self.is_manageable_switch(nid):
                menu.add_command(
                    label=f"⚙ ポートマネージャー ({node['label']} のポート/VLAN設定)",
                    command=lambda: self.open_port_manager_window(initial_sw_id=nid)
                )
                menu.add_command(
                    label="🌡 ファン・温度を取得してカード表示（単発・安全）",
                    command=lambda: self.fetch_sw_env_async(nid)
                )
                menu.add_separator()

            if nid == "WWW_CLOUD":
                def set_cloud_sz(cw_v, ch_v):
                    self.bg_config["cloud_w"] = float(cw_v)
                    self.bg_config["cloud_h"] = float(ch_v)
                    self._save_settings()
                    self.draw_topology_map()
                menu.add_command(label="☁ 雲サイズ: 標準 (280×125)", command=lambda: set_cloud_sz(280, 125))
                menu.add_command(label="☁ 雲サイズ: 大 (640×170)", command=lambda: set_cloud_sz(640, 170))
                menu.add_command(label="☁ 雲サイズ: 特大・200台用 (1200×220)", command=lambda: set_cloud_sz(1200, 220))
                menu.add_separator()
            menu.add_command(label="▶ この機器への通信ルートをアニメ検証", command=lambda: self.start_route_animation_for_node(nid))
            menu.add_command(label="✎ 機器情報・認証・階層・結線を編集", command=lambda: self.open_single_node_editor(nid))
            if nid not in ("CORE_PC", "WWW_CLOUD"):
                menu.add_separator()
                menu.add_command(label="👁 この機器を非表示にする", command=lambda: self._hide_nodes([nid]))
                menu.add_command(label="✕ この機器を削除する", command=lambda: self._delete_nodes([nid]))
            menu.tk_popup(event.x_root, event.y_root)
            return

        # ノード以外でエリア枠を右クリックした場合
        _, a_name = self._find_area_action_at(event.x, event.y)
        if a_name:
            adef = self.get_area_def_by_name(a_name)
            if adef:
                is_locked = bool(adef.get("locked", False))
                amenu = tk.Menu(self.root, tearoff=0, bg="#252A34", fg="white", font=("Yu Gothic UI", 9))

                def toggle_area_lock():
                    if not is_locked and adef.get("x1") is None:
                        vis = {k: v for k, v in self.nodes.items() if not v.get("hidden", False)}
                        r = self.compute_area_rect(a_name, vis)
                        if r:
                            adef["x1"], adef["y1"], adef["x2"], adef["y2"] = r
                    adef["locked"] = not is_locked
                    self._save_settings()
                    self.draw_topology_map()

                def reset_area_size():
                    adef["x1"] = adef["y1"] = adef["x2"] = adef["y2"] = None
                    adef["locked"] = False
                    self._save_settings()
                    self.draw_topology_map()

                lbl_lock = f"🔓 エリア「{a_name}」の固定(ロック)を解除" if is_locked else f"🔒 エリア「{a_name}」の位置・大きさを固定(ロック)"
                amenu.add_command(label=lbl_lock, command=toggle_area_lock)
                amenu.add_command(label=f"↻ エリア「{a_name}」の枠サイズを機器に合わせて自動リセット", command=reset_area_size)
                amenu.add_separator()
                amenu.add_command(label="🗺 背景/エリア設定を開く", command=self.open_bg_area_settings_window)
                amenu.tk_popup(event.x_root, event.y_root)

    def _hide_nodes(self, nids):
        for nid in nids:
            if nid in self.nodes and nid not in ("CORE_PC", "WWW_CLOUD"):
                self.nodes[nid]["hidden"] = True
        self.validate_topology_structure()
        self._save_settings()
        self.draw_view()

    def _delete_nodes(self, nids):
        for nid in nids:
            if nid in self.nodes and nid not in ("CORE_PC", "WWW_CLOUD"):
                del self.nodes[nid]
        self.validate_topology_structure()
        self._save_settings()
        self.draw_view()

    def fit_to_screen(self):
        visible = [n for n in self.nodes.values() if not n.get("hidden", False)]
        if not visible:
            return
        min_x = min(n["x"] - self._calc_node_card_size(n)[0] / 2.0 - 40.0 for n in visible)
        max_x = max(n["x"] + self._calc_node_card_size(n)[0] / 2.0 + 40.0 for n in visible)
        min_y = min(n["y"] - self._calc_node_card_size(n)[1] / 2.0 - 40.0 for n in visible)
        max_y = max(n["y"] + self._calc_node_card_size(n)[1] / 2.0 + 40.0 for n in visible)
        cw = self.canvas.winfo_width() or 1320
        ch = self.canvas.winfo_height() or 740
        zx = cw / max(1, (max_x - min_x))
        zy = ch / max(1, (max_y - min_y))
        self.zoom = max(0.10, min(1.15, min(zx, zy)))
        self.pan_x = (cw - (max_x + min_x) * self.zoom) / 2
        self.pan_y = (ch - (max_y + min_y) * self.zoom) / 2
        self.lbl_zoom.config(text=f"Zoom: {int(self.zoom * 100)}% (Wheel / Drag)")
        self.draw_topology_map()

    def toggle_view_mode(self):
        self.view_mode = "Grid" if self.view_mode == "Map" else "Map"
        self._rebuild_toolbar_buttons()
        self.draw_view()

    # =========================================================================
    # 安定化速度計算エンジン（EMA指数移動平均 ＋ 外れ値カット）
    # =========================================================================
    def toggle_monitoring(self):
        self.monitoring = not self.monitoring
        self._rebuild_toolbar_buttons()
        if self.monitoring:
            threading.Thread(target=self._monitor_loop, daemon=True).start()

    def _monitor_loop(self):
        while self.monitoring:
            if not self.is_ping_paused_by_save_mode():
                self._ping_all_sync()
            vis_cnt = sum(1 for n in self.nodes.values() if not n.get("hidden", False))
            wait_sec = 25 if vis_cnt >= 80 else (15 if vis_cnt >= self.perf_threshold else 10)
            for _ in range(wait_sec):
                if not self.monitoring:
                    break
                time.sleep(1)

    def _evaluate_monitoring_alerts(self, now_str):
        """重要機器の連続ダウン検知・再送抑止・復旧通知を評価する。"""
        import smtplib
        from email.message import EmailMessage
        cfg = getattr(self, "alert_mail_config", None)
        if not isinstance(cfg, dict):
            cfg = {
                "enabled": False, "smtp_host": "", "smtp_port": 587, "use_tls": True,
                "smtp_user": "", "smtp_pass": "", "mail_from": "", "mail_to": "",
                "fail_duration_sec": 180, "resend_interval_min": 30, "notify_recovery": True,
            }
            self.alert_mail_config = cfg
        fail_since = getattr(self, "_crit_fail_since", {})
        last_alerted = getattr(self, "_last_alerted", {})
        now_ts = time.time()
        alert_log = os.path.join(self.log_dir, "alert_events.log")

        def _record_alert(kind, node):
            line = f"{now_str} [{kind}] {node.get('label')} ({node.get('ip')}) area={self.infer_area_for_node(node)}\n"
            try:
                with open(alert_log, "a", encoding="utf-8") as f:
                    f.write(line)
            except Exception:
                pass
            if cfg.get("enabled") and cfg.get("smtp_host") and cfg.get("mail_to"):
                try:
                    msg = EmailMessage()
                    msg["Subject"] = f"[MiNet {kind}] {node.get('label')}"
                    msg["From"] = cfg.get("mail_from") or cfg.get("smtp_user") or "minet@localhost"
                    msg["To"] = cfg.get("mail_to")
                    msg.set_content(line)
                    with smtplib.SMTP(cfg["smtp_host"], int(cfg.get("smtp_port", 587)), timeout=10) as s:
                        if cfg.get("use_tls", True):
                            s.starttls()
                        if cfg.get("smtp_user"):
                            s.login(cfg["smtp_user"], cfg.get("smtp_pass", ""))
                        s.send_message(msg)
                except Exception:
                    pass

        for nid, node in self.nodes.items():
            if nid in ("WWW_CLOUD", "CORE_PC") or node.get("hidden"):
                continue
            is_crit = bool(node.get("critical") or ("重要" in str(node.get("memo", ""))))
            if not is_crit:
                continue
            is_down = (node.get("status") == "OFFLINE") or (int(node.get("loss_pct") or 0) >= 50)
            if is_down:
                s_ts = fail_since.setdefault(nid, now_ts)
                if now_ts - s_ts >= int(cfg.get("fail_duration_sec", 180)):
                    prev_ts = float(last_alerted.get(nid, 0.0))
                    if now_ts - prev_ts >= int(cfg.get("resend_interval_min", 30)) * 60:
                        last_alerted[nid] = now_ts
                        _record_alert("ALERT", node)
            else:
                if nid in fail_since:
                    fail_since.pop(nid, None)
                    if cfg.get("notify_recovery", True):
                        _record_alert("RECOVERY", node)
        self._crit_fail_since = fail_since
        self._last_alerted = last_alerted

    def ping_all_async(self):
        # === MINET_V7233_PING_HOOK_1 ===
        try:
            _p_target = getattr(self, 'ping_ip', None) or (self.ping_entry.get() if hasattr(self, 'ping_entry') and hasattr(self.ping_entry, 'get') else None)
            if _p_target:
                _m7233_record_ping_ip(_p_target)
        except Exception:
            pass
        threading.Thread(target=self._ping_all_sync, daemon=True).start()

    def _ping_all_sync(self):
        # === MINET_V7233_PING_HOOK_2 ===
        try:
            _p_target = getattr(self, 'ping_ip', None) or (self.ping_entry.get() if hasattr(self, 'ping_entry') and hasattr(self.ping_entry, 'get') else None)
            if _p_target:
                _m7233_record_ping_ip(_p_target)
        except Exception:
            pass
        if self.ping_running:
            return
        self.ping_running = True
        try:
            now_str = time.strftime("%H:%M:%S")
            today_str = time.strftime("%Y-%m-%d")
            log_file = os.path.join(self.log_dir, f"ping_log_{today_str}.csv")
            write_header = not os.path.exists(log_file)

            targets = []
            for nid, node in list(self.nodes.items()):
                if node.get("hidden", False) or nid == "WWW_CLOUD":
                    continue
                ip = node.get("ip", "").strip()
                if not ip or ip == "0.0.0.0":
                    node["status"] = "OFFLINE"
                    node["rtt_ms"] = 0
                    node["loss_pct"] = 100
                    node["speed_mbps"] = 0.0
                else:
                    targets.append((nid, node, ip))

            results_map = {}
            if targets:
                light_probe = len(targets) >= 20
                max_workers = min(12, len(targets))
                with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as ex:
                    fut_map = {ex.submit(self._measure_link_quality, ip, light_probe): nid for nid, _, ip in targets}
                    for fut in concurrent.futures.as_completed(fut_map):
                        nid = fut_map[fut]
                        try:
                            results_map[nid] = fut.result()
                        except Exception:
                            results_map[nid] = (False, 0, 100, 0.0)

            log_rows = []
            for nid, node, ip in targets:
                ok, avg_rtt, loss_pct, raw_mbps = results_map.get(nid, (False, 0, 100, 0.0))
                if ok:
                    prev_spd = node.get("speed_mbps", 0.0)
                    prev_st = node.get("status", "UNKNOWN")
                    if prev_st == "ONLINE" and prev_spd > 0.0:
                        smoothed_mbps = round(prev_spd * 0.72 + raw_mbps * 0.28, 1)
                    else:
                        smoothed_mbps = raw_mbps

                    node["status"] = "ONLINE"
                    node["rtt_ms"] = avg_rtt
                    node["loss_pct"] = loss_pct
                    node["speed_mbps"] = smoothed_mbps
                else:
                    node["status"] = "OFFLINE"
                    node["rtt_ms"] = 0
                    node["loss_pct"] = 100
                    node["speed_mbps"] = 0.0

                hist = node.setdefault("history", [])
                hist.append((now_str, node["speed_mbps"], time.time()))
                if len(hist) > 360:
                    hist.pop(0)

                log_rows.append([today_str, now_str, node["label"], ip, node["status"], node["rtt_ms"], loss_pct, node["speed_mbps"]])

            try:
                with open(log_file, mode="a", encoding="utf-8-sig", newline="") as f:
                    w = csv.writer(f)
                    if write_header:
                        w.writerow(["Date", "Time", "Host", "IP", "Status", "RTT_ms", "Loss_pct", "Est_Mbps"])
                    w.writerows(log_rows)
            except Exception:
                pass

            self._evaluate_monitoring_alerts(now_str)
            if self.anim_active and not self.is_save_mode():
                self.root.after(0, lambda: self._build_route_particles(target_nid=self.selected_node_id))
            self.root.after(0, lambda: self.lbl_updated.config(text=f"最終更新: {now_str}"))
            self.root.after(0, lambda: self.draw_view() if (not self.drag_mode and not self.is_save_mode()) else None)
        finally:
            self.ping_running = False

    def _iqr_filtered_median(self, values):
        if not values:
            return 0.0, []
        sv = sorted(values)
        n = len(sv)
        if n >= 4:
            q1 = sv[n // 4]
            q3 = sv[(3 * n) // 4]
            iqr = max(0.5, q3 - q1)
            lo = q1 - 1.5 * iqr
            hi = q3 + 1.5 * iqr
            filtered = [v for v in sv if lo <= v <= hi]
            if not filtered:
                filtered = sv
        else:
            filtered = sv
        m = len(filtered)
        med = filtered[m // 2] if (m % 2 == 1) else (filtered[m // 2 - 1] + filtered[m // 2]) / 2.0
        return med, filtered

    def _measure_link_quality(self, ip, light_mode=False):
        """
        超軽量・高精度リンク計測：
        ・20台以上(light_mode): 1ノードにつき ping.exe を1回だけ起動 (ping -n 2 -l 512 -w 450)
          → 49台時のOSプロセス生成負荷を 87.5% 削減しフリーズを完全防止
        ・20台未満: 64B×2 + 1024B×2 の2回起動で帯域分散も加味
        """
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW

        def run_ping_batch(count, size_bytes, timeout_ms):
            try:
                res = subprocess.run(
                    ["ping", "-n", str(count), "-l", str(size_bytes), "-w", str(timeout_ms), ip],
                    capture_output=True, timeout=max(2.0, (count * timeout_ms) / 1000.0 + 1.2), startupinfo=si
                )
            except Exception:
                return [], count
            out_txt = res.stdout.decode("cp932", errors="ignore")
            rtts = []
            for m in re.finditer(r"([=<])(\d+)\s*ms", out_txt, re.IGNORECASE):
                val = float(m.group(2))
                rtts.append(0.5 if (m.group(1) == "<" and val <= 1.0) else max(0.5, val))
            return rtts, count

        if light_mode:
            rtts, total_p = run_ping_batch(2, 512, 450)
            if not rtts:
                return False, 0, 100, 0.0
            loss_pct = int(round(((total_p - len(rtts)) / total_p) * 100))
            med_all, filtered_all = self._iqr_filtered_median(rtts)
            mean_f = sum(filtered_all) / max(1, len(filtered_all))
            jitter = math.sqrt(sum((x - mean_f) ** 2 for x in filtered_all) / max(1, len(filtered_all)))
            base_mbps = min(self.local_link_mbps, 800.0 / max(0.8, med_all))
            if med_all <= 2.0:
                base_mbps = min(self.local_link_mbps, max(base_mbps, 500.0))
            stability_factor = 1.0 / (1.0 + (jitter / max(2.0, med_all)))
            loss_factor = max(0.05, (100 - loss_pct) / 100.0)
            est_mbps = round(min(self.local_link_mbps, max(0.5, base_mbps * stability_factor * loss_factor)), 1)
            return True, int(round(med_all)), loss_pct, est_mbps

        small_rtts, c1 = run_ping_batch(2, 64, 550)
        large_rtts, c2 = run_ping_batch(2, 1024, 550)
        total_probes = c1 + c2
        ok_probes = len(small_rtts) + len(large_rtts)
        if ok_probes == 0:
            return False, 0, 100, 0.0

        loss_pct = int(round(((total_probes - ok_probes) / total_probes) * 100))
        med_all, filtered_all = self._iqr_filtered_median(small_rtts + large_rtts)
        med_s, _ = self._iqr_filtered_median(small_rtts) if small_rtts else (med_all, [])
        med_l, _ = self._iqr_filtered_median(large_rtts) if large_rtts else (med_s, [])

        payload_diff_bits = (1024 - 64) * 8.0 * 2.0
        raw_delta = max(0.0, med_l - med_s)
        damped_delta = 0.18 + (raw_delta * 0.45)
        dispersion_mbps = (payload_diff_bits / (damped_delta * 1000.0))

        if med_all <= 2.0:
            rtt_cap = self.local_link_mbps
        elif med_all <= 15.0:
            rtt_cap = min(self.local_link_mbps, 250.0)
        else:
            rtt_cap = min(self.local_link_mbps, 100.0)

        mean_f = sum(filtered_all) / max(1, len(filtered_all))
        jitter = math.sqrt(sum((x - mean_f) ** 2 for x in filtered_all) / max(1, len(filtered_all)))
        stability_factor = 1.0 / (1.0 + (jitter / max(2.0, med_all)))
        loss_factor = max(0.05, (100 - loss_pct) / 100.0)

        est_mbps = min(dispersion_mbps, rtt_cap) * stability_factor * loss_factor
        est_mbps = round(min(self.local_link_mbps, max(0.5, est_mbps)), 1)
        return True, int(round(med_all)), loss_pct, est_mbps

    # =========================================================================
    # Netmiko 機種名自動正規化 ＆ 認証自動フォールバック接続
    # =========================================================================
    def _get_vendor_key(self, device_type):
        dt = (device_type or "").lower()
        if "apresia_light" in dt or "dlink" in dt or "aplfm" in dt:
            return "apresia_light"
        if "cisco" in dt:
            return "cisco"
        if "apresia" in dt:
            return "apresia"
        if "forti" in dt:
            return "fortinet"
        return "alaxala"

    def _format_device_type_label(self, raw_dtype):
        """表示用に _SSH / _telnet を明記した形式へ揃える（既存データ互換）。"""
        dt = (raw_dtype or "").strip()
        if not dt:
            return "alaxala_ax36s_telnet"
        low = dt.lower()
        if low.endswith("_telnet"):
            return low
        if low.endswith("_ssh"):
            return low[:-4] + "_SSH"
        return low + "_SSH"

    def _normalize_netmiko_device_type(self, raw_dtype):
        dt = (raw_dtype or "").strip().lower()
        is_telnet = dt.endswith("_telnet")
        if dt.endswith("_ssh"):
            dt = dt[:-4]

        if "apresia_light" in dt or "dlink" in dt:
            return "generic_termserver_telnet" if is_telnet else "generic"
        if "alaxala" in dt:
            # apresia_aeos_telnet は接続直後に勝手に 'enable' パターン待ちして固まるため、
            # Tera Term と同じく素直にプロンプトへ入れる generic_termserver_telnet / generic を使用する
            return "generic_termserver_telnet" if is_telnet else "generic"
        if "apresia" in dt:
            return "apresia_aeos_telnet" if is_telnet else "apresia_aeos"
        if "cisco" in dt:
            return "cisco_ios_telnet" if is_telnet else "cisco_ios"
        if "forti" in dt:
            return "fortinet"
        return dt if dt else "apresia_aeos_telnet"

    def _telnet_interactive_login(self, conn, uid, pwd, timeout_sec=8.0):
        """
        Tera Term と同じ手順で login: / Password: を直接やり取りし、
        プロンプト（> または #）が出るまで確認する。
        """
        deadline = time.perf_counter() + timeout_sec
        buf = ""
        sent_uid = False
        sent_pwd = False

        # 接続直後のバナー・login: プロンプトを引き出す
        time.sleep(0.25)
        try:
            buf += conn.read_channel()
        except Exception:
            pass
        if not buf.strip():
            conn.write_channel("\r\n")

        while time.perf_counter() < deadline:
            time.sleep(0.15)
            try:
                chunk = conn.read_channel()
            except Exception:
                chunk = ""
            if chunk:
                buf += chunk

            tail = buf[-300:]
            tail_low = tail.lower()

            if any(k in tail_low for k in ("login incorrect", "authentication failed", "access denied", "refused on this terminal")):
                raise RuntimeError("ログイン失敗（IDまたはパスワードが間違っています）")

            if (not sent_uid) and any(k in tail_low for k in ("login:", "username:", "user name:", "user:")):
                conn.write_channel(uid + "\r\n")
                sent_uid = True
                buf = ""
                continue

            if sent_uid and (not sent_pwd) and ("password:" in tail_low or "passwd:" in tail_low):
                conn.write_channel(pwd + "\r\n")
                sent_pwd = True
                buf = ""
                continue

            # パスワード送信後（または既にログイン済み）にプロンプト > / # を検知
            lines = [ln.strip() for ln in tail.splitlines() if ln.strip()]
            if lines:
                last_ln = lines[-1]
                if (sent_pwd or (not sent_uid and not any(k in tail_low for k in ("login:", "password:")))) and re.search(r"[>#]\s*$", last_ln):
                    try:
                        conn.set_base_prompt()
                    except Exception:
                        pass
                    return True

        raise RuntimeError("ログインタイムアウト（ID・パスワード、または接続方式を確認してください）")

    def _connect_node_with_fallback(self, node, log_fn=None):
        """
        入力された ID / パスワード と選択された _SSH / _telnet の1パターンのみで接続する。
        Telnet（generic_termserver_telnet）時は Tera Term 同様に login: / Password: を直接処理する。
        """
        raw_dtype = node.get("device_type") or self.infer_default_device_type(node.get("label", ""), node.get("memo", ""))
        dt = self._normalize_netmiko_device_type(raw_dtype)
        uid = (node.get("username") or "").strip()
        pwd = (node.get("password") or "").strip()

        if not uid or not pwd:
            raise ValueError("ログインIDまたはパスワードが未入力です。STEP 1 で入力してください。")

        device = {
            'device_type': dt,
            'host': node['ip'],
            'username': uid,
            'password': pwd,
            'secret': node.get('secret') or pwd,
            'timeout': 10,
            'conn_timeout': 6,
            'auth_timeout': 8,
            'banner_timeout': 8,
            'blocking_timeout': 10,
        }
        try:
            conn = ConnectHandler(**device)
            if dt == "generic_termserver_telnet":
                try:
                    self._telnet_interactive_login(conn, uid, pwd, timeout_sec=8.0)
                except Exception:
                    try:
                        conn.disconnect()
                    except Exception:
                        pass
                    raise
            if isinstance(node, dict):
                node["device_type"] = raw_dtype
                node["username"] = uid
                node["password"] = pwd
                node["secret"] = pwd
                key_id = node.get("id") or node.get("ip") or ""
                if key_id:
                    self.last_success_auth[key_id] = {
                        "device_type": raw_dtype,
                        "username": uid,
                        "password": pwd,
                    }
                try:
                    self._save_settings()
                except Exception:
                    pass
            return conn
        except Exception as err:
            err_s = str(err)
            if "ログイン失敗" in err_s or "ログインタイムアウト" in err_s:
                raise
            err_low = err_s.lower()
            if any(k in err_low for k in ("authentication", "login incorrect", "refused on this terminal", "auth", "password", "pattern not detected", "timed out", "timeout")):
                raise RuntimeError(
                    f"ログイン失敗（ID・パスワード、または _SSH / _telnet を確認してください）\n詳細: {err_s}"
                ) from err
            raise

    def _send_cmd_handle_paging(self, conn, cmd, max_wait=15.0):
        """
        Tera Term と同じ直接読み取り方式：
        ・コマンドを送信し、文字が届き次第バッファへ蓄積
        ・ページ停止（byte ... / --More-- / More:）を検知したら待機せず即座にスペースを送信
        ・末尾にプロンプト（> または #）が戻ったら即座に読み取り完了
        """
        try:
            conn.clear_buffer()
        except Exception:
            pass

        conn.write_channel(cmd + "\r\n")
        buf = ""
        deadline = time.perf_counter() + max_wait
        last_rx = time.perf_counter()
        pages = 0

        while time.perf_counter() < deadline:
            time.sleep(0.08)
            try:
                chunk = conn.read_channel()
            except Exception:
                chunk = ""

            if chunk:
                buf += chunk
                last_rx = time.perf_counter()
                tail = buf[-140:]
                tail_low = tail.lower()

                # ページ停止プロンプト検知 -> 即スペース送信
                if any(k in tail_low for k in ("--more--", "more:", "press any key")) or re.search(r"byte\s+\d+", tail_low):
                    if pages < 40:
                        conn.write_channel(" ")
                        pages += 1
                        # 同じページ停止文字を再検知しないよう末尾に改行を挟む
                        buf += "\n"
                    continue

                # 出力末尾に通常プロンプト（> または #）が戻っていれば終了判定
                lines = [ln.strip() for ln in tail.splitlines() if ln.strip()]
                if lines:
                    last_ln = lines[-1]
                    if re.search(r"[^\s][>#]\s*$", last_ln) and (len(buf) > len(cmd) + 3):
                        # 念のため少しだけ追加データがないか確認して即返却
                        time.sleep(0.12)
                        try:
                            extra = conn.read_channel()
                            if extra:
                                buf += extra
                        except Exception:
                            pass
                        break
            else:
                # データが来ていて、1.2秒間無通信＋プロンプトらしき行があれば完了
                if buf and (time.perf_counter() - last_rx) >= 1.2:
                    lines = [ln.strip() for ln in buf[-160:].splitlines() if ln.strip()]
                    if lines and re.search(r"[>#]\s*$", lines[-1]):
                        break
                # 2.5秒間まったく追加データが来なければ打ち切り
                if buf and (time.perf_counter() - last_rx) >= 2.5:
                    break

        return buf

    def _normalize_mac(self, raw):
        hx = re.sub(r"[^0-9a-fA-F]", "", raw).lower()
        return ":".join(hx[i:i+2] for i in range(0, 12, 2)) if len(hx) == 12 else raw.lower()

    def _parse_arp(self, text):
        arp = {}
        ip_p = re.compile(r"(\d+\.\d+\.\d+\.\d+)")
        mac_p = re.compile(r"([0-9a-fA-F]{4}\.[0-9a-fA-F]{4}\.[0-9a-fA-F]{4}|(?:[0-9a-fA-F]{2}[:-]){5}[0-9a-fA-F]{2})")
        for line in text.splitlines():
            mi, mm = ip_p.search(line), mac_p.search(line)
            if mi and mm:
                arp[self._normalize_mac(mm.group(1))] = mi.group(1)
        return arp

    def _parse_mac(self, text):
        res = []
        mac_p = re.compile(r"([0-9a-fA-F]{4}\.[0-9a-fA-F]{4}\.[0-9a-fA-F]{4}|(?:[0-9a-fA-F]{2}[:-]){5}[0-9a-fA-F]{2})")
        port_p = re.compile(r"((?:Gi|Fa|Te|Twe|gigabitethernet|tengigabitethernet)?\s*\d+/\d+(?:/\d+)?)", re.IGNORECASE)
        vlan_p = re.compile(r"^\s*(\d+)\s+")
        for line in text.splitlines():
            mm, mp = mac_p.search(line), port_p.search(line)
            if mm and mp:
                mv = vlan_p.search(line)
                res.append((mv.group(1) if mv else "", self._normalize_mac(mm.group(1)), mp.group(1).strip()))
        return res

    def _resolve_dns(self, ip):
        if not ip:
            return ""
        try:
            return socket.gethostbyaddr(ip)[0]
        except Exception:
            return ""

    # =========================================================================
    # ノード編集モーダル
    # =========================================================================
    def open_single_node_editor(self, nid):
        if nid not in self.nodes:
            return

        def build(win):
            node = self.nodes[nid]
            win.title(f"機器情報編集 - {node.get('label', nid)}")
            win.geometry("490x650")
            win.configure(bg="#22252D")
            win.transient(self.root)

            role_choices = [f"{k} ({v['label']})" for k, v in ROLE_HIERARCHY.items()]
            cur_role = node.get("role", "END_PC")
            cur_role_disp = f"{cur_role} ({ROLE_HIERARCHY.get(cur_role, {}).get('label', '')})"
            dtypes = ["cisco_ios_SSH", "cisco_ios_telnet", "alaxala_ax36s_SSH", "alaxala_ax36s_telnet", "apresia_aeos_SSH", "apresia_aeos_telnet", "apresia_light_SSH", "apresia_light_telnet", "fortinet_SSH"]

            fields = [
                ("表示名 (ホスト名)", "label"),
                ("IPアドレス", "ip"),
                ("機器階層種別", "role"),
                ("接続方式 (SW用)", "device_type"),
                ("ログインID (SW用)", "username"),
                ("パスワード (SW用)", "password"),
                ("DNSホスト名", "dns"),
                ("MACアドレス", "mac"),
                ("接続ポート", "port"),
                ("VLAN表記", "vlan"),
                ("親機器 (結線先)", "parent"),
                ("エリア① (拠点: Site-A等)", "area"),
                ("エリア② (部屋名/フロア)", "area2"),
                ("備考・設置場所メモ", "memo"),
            ]
            vars_map = {}
            parent_choices = self.get_parent_display_choices(exclude_nid=nid)

            for idx, (lbl, key) in enumerate(fields):
                tk.Label(win, text=lbl, font=("Yu Gothic UI", 9), fg="#ECEFF4", bg="#22252D").grid(row=idx, column=0, sticky="w", padx=14, pady=4)
                init_val = cur_role_disp if key == "role" else (self.format_parent_display(node.get("parent", "")) if key == "parent" else (self._format_device_type_label(node.get(key, "")) if key == "device_type" and node.get(key) else str(node.get(key, ""))))
                v = tk.StringVar(value=init_val)
                if key == "parent":
                    cb = ttk.Combobox(win, textvariable=v, values=parent_choices, width=29)
                    cb.grid(row=idx, column=1, padx=10, pady=4)
                elif key == "role":
                    cb = ttk.Combobox(win, textvariable=v, values=role_choices, width=29, state="readonly")
                    cb.grid(row=idx, column=1, padx=10, pady=4)
                elif key == "device_type":
                    cb = ttk.Combobox(win, textvariable=v, values=dtypes, width=29)
                    cb.grid(row=idx, column=1, padx=10, pady=4)
                elif key == "area":
                    cb = ttk.Combobox(win, textvariable=v, values=[""] + self.get_area_choices(), width=29)
                    cb.grid(row=idx, column=1, padx=10, pady=4)
                elif key == "area2":
                    cb = ttk.Combobox(win, textvariable=v, values=[""] + self.get_area2_choices(), width=29)
                    cb.grid(row=idx, column=1, padx=10, pady=4)
                else:
                    tk.Entry(win, textvariable=v, width=32, bg="#323744", fg="white", insertbackground="white", relief=tk.FLAT).grid(row=idx, column=1, padx=10, pady=4, ipady=2)
                vars_map[key] = v

            def save_and_close():
                for k, v in vars_map.items():
                    val = v.get().strip()
                    if k == "role":
                        node["role"] = val.split(" ")[0]
                    elif k == "parent":
                        node["parent"] = self.parse_parent_display(val)
                    else:
                        node[k] = val
                if node.get("area"):
                    self.ensure_area_defined(node["area"])
                self.validate_topology_structure()
                self._save_settings()
                self.draw_view()
                self.open_windows.pop(f"EDIT_{nid}", None)
                win.destroy()

            def open_pm_here():
                save_and_close()
                if self.is_manageable_switch(nid):
                    self.open_port_manager_window(initial_sw_id=nid)

            def hide_node():
                if nid in ("CORE_PC", "WWW_CLOUD"):
                    messagebox.showinfo("情報", "CORE PC と WWWクラウド は非表示にできません。", parent=win)
                    return
                self._hide_nodes([nid])
                self.open_windows.pop(f"EDIT_{nid}", None)
                win.destroy()

            def delete_node():
                if nid in ("CORE_PC", "WWW_CLOUD"):
                    messagebox.showinfo("情報", "CORE PC と WWWクラウド は削除できません。", parent=win)
                    return
                self._delete_nodes([nid])
                self.open_windows.pop(f"EDIT_{nid}", None)
                win.destroy()

            bf = tk.Frame(win, bg="#22252D")
            bf.grid(row=len(fields), column=0, columnspan=2, pady=12)
            tk.Button(bf, text="保存して反映", command=save_and_close, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), padx=12, pady=5, relief=tk.FLAT).pack(side=tk.LEFT, padx=3)
            if self.is_manageable_switch(nid):
                tk.Button(bf, text="⚙ ポートマネージャー", command=open_pm_here, bg="#B85D3B", fg="white", font=("Yu Gothic UI", 9, "bold"), padx=10, pady=5, relief=tk.FLAT).pack(side=tk.LEFT, padx=3)
            tk.Button(bf, text="非表示", command=hide_node, bg="#5E81AC", fg="white", font=("Yu Gothic UI", 9), padx=8, pady=5, relief=tk.FLAT).pack(side=tk.LEFT, padx=3)
            tk.Button(bf, text="削除", command=delete_node, bg="#7E2222", fg="white", font=("Yu Gothic UI", 9), padx=10, pady=5, relief=tk.FLAT).pack(side=tk.LEFT, padx=3)

        self._open_singleton_window(f"EDIT_{nid}", build)

    def add_manual_node_dialog(self, parent_win=None, on_added_cb=None):
        dlg = tk.Toplevel(parent_win or self.root)
        dlg.title("機器の手動登録（トポロジー・エリア即時反映）")
        dlg.geometry("470x540")
        dlg.configure(bg="#22252D")
        self._bring_window_to_front(dlg, parent=parent_win or self.root)
        dlg.grab_set()

        role_choices = [f"{k} ({v['label']})" for k, v in ROLE_HIERARCHY.items() if k not in ("CORE_PC", "WWW")]
        dtypes = ["alaxala_ax36s_telnet", "alaxala_ax36s_SSH", "cisco_ios_telnet", "cisco_ios_SSH", "apresia_aeos_telnet", "apresia_aeos_SSH", "apresia_light_telnet", "apresia_light_SSH", "fortinet_SSH"]
        area_choices = [""] + self.get_area_choices()

        entries = {}
        specs = [
            ("ホスト名 (表示名) *", "label", "NEW-SW-001", "entry"),
            ("IPアドレス *", "ip", "", "entry"),
            ("機器階層種別", "role", "L2_SW (L2スイッチ (インテリジェントHUB))", "role"),
            ("エリア① (拠点: Site-A/Site-B/Site-C)", "area", "Site-A", "area"),
            ("エリア② (部屋名/フロア)", "area2", "", "area2"),
            ("接続方式 (SW用)", "device_type", "alaxala_ax36s_telnet", "dtype"),
            ("ログインID", "username", "MMPSDAdm", "entry"),
            ("パスワード", "password", "", "entry"),
            ("接続ポート", "port", "gigabitethernet 1/0/1", "entry"),
            ("備考・設置場所メモ", "memo", "", "entry"),
        ]
        for idx, (lbl, key, init_v, kind) in enumerate(specs):
            tk.Label(dlg, text=lbl, font=("Yu Gothic UI", 9), fg="#ECEFF4", bg="#22252D").grid(row=idx, column=0, sticky="w", padx=14, pady=5)
            var = tk.StringVar(value=init_v)
            if kind == "role":
                ttk.Combobox(dlg, textvariable=var, values=role_choices, width=30, state="readonly").grid(row=idx, column=1, padx=10, pady=5)
            elif kind == "area":
                ttk.Combobox(dlg, textvariable=var, values=area_choices, width=30).grid(row=idx, column=1, padx=10, pady=5)
            elif kind == "area2":
                ttk.Combobox(dlg, textvariable=var, values=[""] + self.get_area2_choices(), width=30).grid(row=idx, column=1, padx=10, pady=5)
            elif kind == "dtype":
                ttk.Combobox(dlg, textvariable=var, values=dtypes, width=30).grid(row=idx, column=1, padx=10, pady=5)
            else:
                tk.Entry(dlg, textvariable=var, width=33, bg="#323744", fg="white", insertbackground="white", relief=tk.FLAT).grid(row=idx, column=1, padx=10, pady=5, ipady=2)
            entries[key] = var

        def do_register():
            label = entries["label"].get().strip()
            ip = entries["ip"].get().strip()
            if not label or not ip:
                messagebox.showwarning("入力不足", "ホスト名とIPアドレスを入力してください。", parent=dlg)
                return
            for existing in self.nodes.values():
                if existing.get("ip", "").strip() == ip:
                    messagebox.showwarning("重複エラー", f"IPアドレス {ip} はすでに登録されています。", parent=dlg)
                    return

            role = entries["role"].get().split(" ")[0]
            area = entries["area"].get().strip()
            if area:
                self.ensure_area_defined(area)
            vid, vname, vlbl = self.resolve_vlan_by_ip(ip)
            nid = f"DEV_{ip}"
            if nid in self.nodes:
                nid = f"DEV_{int(time.time())}"

            self.nodes[nid] = {
                "id": nid, "label": label, "ip": ip,
                "dns": "", "mac": "", "port": entries["port"].get().strip(), "vlan": vlbl,
                "role": role, "hidden": False,
                "username": entries["username"].get().strip(),
                "password": entries["password"].get().strip(),
                "device_type": entries["device_type"].get().strip(),
                "vlan_id": vid, "vlan_name": vname,
                "parent": "", "area": area, "area2": entries["area2"].get().strip(), "env_info": "", "memo": entries["memo"].get().strip(),
                "x": 520.0, "y": 320.0,
                "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0, "speed_mbps": 0.0, "history": []
            }
            self.auto_assign_hierarchical_parent(nid)
            self.validate_topology_structure()
            self._save_settings()
            self.auto_layout()
            if on_added_cb:
                on_added_cb()
            dlg.destroy()

        bf = tk.Frame(dlg, bg="#22252D")
        bf.grid(row=len(specs), column=0, columnspan=2, pady=14)
        tk.Button(bf, text="✔ 登録してトポロジーへ反映", command=do_register, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=6).pack(side=tk.LEFT, padx=6)
        tk.Button(bf, text="キャンセル", command=dlg.destroy, bg="#7E2222", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.LEFT, padx=6)

    # =========================================================================
    # 機器一覧ウィンドウ
    # =========================================================================
    def _increment_smart_value(self, base_str, step):
        s = str(base_str or "").strip()
        if not s or step == 0:
            return s
        m_ip = re.match(r"^(\d+\.\d+\.\d+\.)(\d+)$", s)
        if m_ip:
            new_oct = min(254, max(1, int(m_ip.group(2)) + step))
            return f"{m_ip.group(1)}{new_oct}"
        m_pref = re.match(r"^(\d+\.\d+\.)(\d+)\.$", s)
        if m_pref:
            new_oct = min(254, max(0, int(m_pref.group(2)) + step))
            return f"{m_pref.group(1)}{new_oct}."
        m_num = re.search(r"(\d+)$", s)
        if m_num:
            num_s = m_num.group(1)
            new_val = max(0, int(num_s) + step)
            return s[:m_num.start()] + str(new_val).zfill(len(num_s))
        return s

    def open_device_list_window(self):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - 機器一覧")
            win.geometry("1220x740")
            win.minsize(920, 540)
            win.configure(bg="#111827")

            checked_ids = set()

            dl_pane = tk.PanedWindow(win, orient=tk.VERTICAL, bg="#334155", sashwidth=7, sashrelief=tk.RAISED, opaqueresize=False)
            dl_pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

            upper_frame = tk.Frame(dl_pane, bg="#111827")
            dl_pane.add(upper_frame, minsize=220, stretch="always")

            top_bar = tk.Frame(upper_frame, bg="#1E293B", pady=6, padx=8)
            top_bar.pack(fill=tk.X, pady=(0, 4))

            tk.Label(top_bar, text="エリア①:", fg="#88C0D0", bg="#1E293B", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT, padx=(0, 2))
            area_filter_var = tk.StringVar(value="すべて")
            area_filter_vals = ["すべて"] + self.get_area_choices()
            cb_area_filter = ttk.Combobox(top_bar, textvariable=area_filter_var, values=area_filter_vals, width=10, state="readonly")
            cb_area_filter.pack(side=tk.LEFT, padx=(0, 6))

            cols = ("chk", "vis", "role", "label", "ip", "area", "area2", "dtype", "vlan", "parent", "memo")
            headers = {
                "chk": "選択", "vis": "表示", "role": "機器階層", "label": "表示名(ホスト名)",
                "ip": "IPアドレス", "area": "エリア①(拠点)", "area2": "エリア②(部屋)",
                "dtype": "接続方式", "vlan": "VLAN", "parent": "親機器", "memo": "メモ"
            }
            widths = {
                "chk": 42, "vis": 52, "role": 108, "label": 170, "ip": 112,
                "area": 88, "area2": 92, "dtype": 126, "vlan": 86, "parent": 170, "memo": 140
            }

            tree_frame = tk.Frame(upper_frame, bg="#111827")
            tree_frame.pack(fill=tk.BOTH, expand=True, pady=2)

            tv = ttk.Treeview(tree_frame, columns=cols, show="headings")
            sb_tv = ttk.Scrollbar(tree_frame, orient="vertical", command=tv.yview)
            sb_tx = ttk.Scrollbar(tree_frame, orient="horizontal", command=tv.xview)
            tv.configure(yscrollcommand=sb_tv.set, xscrollcommand=sb_tx.set)
            tv.grid(row=0, column=0, sticky="nsew")
            sb_tv.grid(row=0, column=1, sticky="ns")
            sb_tx.grid(row=1, column=0, sticky="ew")
            tree_frame.rowconfigure(0, weight=1)
            tree_frame.columnconfigure(0, weight=1)

            for c in cols:
                tv.heading(c, text=headers[c])
                tv.column(c, width=widths[c], anchor="center" if c in ("chk", "vis") else "w")
            saved_cols = getattr(self, "_tv_col_orders", {}).get("device_list")
            if saved_cols and set(saved_cols) == set(cols):
                tv.configure(displaycolumns=list(saved_cols))
            self._attach_treeview_sort(tv, {
                "chk": "str", "vis": "str", "role": "str", "label": "str",
                "ip": "ip", "area": "str", "area2": "str", "dtype": "str",
                "vlan": "vlan", "parent": "str", "memo": "str"
            })
            self._attach_treeview_column_dnd(tv, order_save_key="device_list")
            self._attach_treeview_column_move_controls(top_bar, tv, headers, order_save_key="device_list")

            def get_filtered_node_items():
                sel_area = area_filter_var.get().strip()
                items = []
                for nid, n in self.nodes.items():
                    a_val = self.infer_area_for_node(n)
                    if sel_area and sel_area != "すべて" and a_val != sel_area:
                        continue
                    items.append((nid, n, a_val))
                items.sort(key=lambda kv: (
                    0 if kv[0] == "WWW_CLOUD" else (1 if kv[0] == "CORE_PC" else 2),
                    kv[2] or "zzz",
                    (kv[1].get("area2") or "zzz").lower(),
                    ROLE_HIERARCHY.get(kv[1].get("role", "END_PC"), {"rank": 6})["rank"],
                    kv[1].get("label", kv[0]).lower()
                ))
                return items

            def reload_list():
                cur_vals = ["すべて"] + self.get_area_choices()
                if list(cb_area_filter["values"]) != cur_vals:
                    cb_area_filter["values"] = cur_vals
                for item in tv.get_children():
                    tv.delete(item)
                for nid, n, a_val in get_filtered_node_items():
                    chk_mark = "☑" if nid in checked_ids else "☐"
                    vis_txt = "非表示" if n.get("hidden", False) else "表示"
                    role_lbl = ROLE_HIERARCHY.get(n.get("role", "END_PC"), {}).get("label", "")
                    dt_disp = self._format_device_type_label(n.get("device_type", "")) if n.get("device_type") else ""
                    tv.insert("", tk.END, iid=nid, values=(
                        chk_mark, vis_txt, role_lbl, n.get("label", ""), n.get("ip", ""),
                        a_val, n.get("area2", ""),
                        dt_disp, n.get("vlan", ""),
                        self.format_parent_display(n.get("parent", "")), n.get("memo", "")
                    ))

            cb_area_filter.bind("<<ComboboxSelected>>", lambda e: reload_list())

            def on_tv_click(event):
                col = tv.identify_column(event.x)
                row_id = tv.identify_row(event.y)
                if not row_id:
                    return
                if col == "#1":
                    if row_id in checked_ids:
                        checked_ids.remove(row_id)
                    else:
                        checked_ids.add(row_id)
                    reload_list()

            def on_tv_dclick(event):
                row_id = tv.identify_row(event.y)
                if row_id and row_id in self.nodes:
                    self.open_single_node_editor(row_id)

            tv.bind("<Button-1>", on_tv_click)
            tv.bind("<Double-Button-1>", on_tv_dclick)

            def export_csv_template():
                save_path = filedialog.asksaveasfilename(
                    parent=win,
                    initialdir=self.base_dir,
                    initialfile="minet_import_template.csv",
                    defaultextension=".csv",
                    filetypes=[("CSV files", "*.csv")],
                    title="インポート用標準CSVテンプレートを保存"
                )
                if not save_path:
                    return
                try:
                    with open(save_path, mode="w", encoding="utf-8-sig", newline="") as f:
                        w = csv.writer(f)
                        w.writerow(["エリア①", "エリア②", "機器タイプ", "機器型式", "ホスト名", "管理IPアドレス", "telnet/ssh", "ID", "Pass"])
                        w.writerow(["Site-A", "Core-SW-01", "Cisco", "C9300L-24T-4X", "MPSD-SITE_A-EDP-SW-001", "192.0.2.10", "〇", "admin", "C!scoAdm!nP@ssword"])
                except Exception as e:
                    messagebox.showerror("出力エラー", str(e), parent=win)

            def import_excel_or_csv():
                path = filedialog.askopenfilename(
                    parent=win,
                    initialdir=self.base_dir,
                    title="Excel (.xlsx) または CSV ファイルを選択",
                    filetypes=[("Excel / CSV files", "*.xlsx *.xls *.csv"), ("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv")]
                )
                if not path:
                    return
                if path.lower().endswith((".xlsx", ".xls")):
                    candidates = self._parse_excel_inventory(path, win)
                else:
                    candidates = self._parse_any_device_csv(path)
                if not candidates:
                    messagebox.showwarning("読込結果", "有効な機器データが見つかりませんでした。", parent=win)
                    return

                def on_selected_import(chosen_list):
                    if not chosen_list:
                        return
                    for d in chosen_list:
                        nid = f"DEV_{d['ip']}"
                        if nid not in self.nodes:
                            a1 = d.get("area", "")
                            auto_vid, auto_vname, v_lbl = self.resolve_vlan_by_ip(d["ip"], site_hint=a1)
                            role = self.infer_device_role(d["name"], d["ip"], d.get("memo", ""))
                            if a1:
                                self.ensure_area_defined(a1)
                            self.nodes[nid] = {
                                "id": nid, "label": d["name"], "ip": d["ip"],
                                "dns": "", "mac": "", "port": d.get("interface", "UPLINK"), "vlan": v_lbl,
                                "role": role, "hidden": False,
                                "username": d.get("username", ""), "password": d.get("password", ""),
                                "device_type": d.get("device_type", "alaxala_ax36s_telnet"),
                                "vlan_id": auto_vid, "vlan_name": auto_vname,
                                "parent": "", "area": a1, "area2": d.get("area2", ""), "maker": d.get("maker", ""), "model": d.get("model", ""), "proto_mode": d.get("proto_mode", ""), "env_info": "", "memo": d.get("memo", ""),
                                "x": 500.0, "y": 300.0,
                                "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0, "speed_mbps": 0.0, "history": []
                            }
                    for d in chosen_list:
                        self.auto_assign_hierarchical_parent(f"DEV_{d['ip']}")
                    self.validate_topology_structure()
                    self._save_settings()
                    reload_list()
                    messagebox.showinfo("インポート完了", f"{len(chosen_list)} 台の機器を追加しました。", parent=win)

                self._open_checkbox_import_dialog(win, candidates, on_selected_import)

            def open_pm_for_selected():
                sel = tv.selection()
                if not sel:
                    messagebox.showinfo("未選択", "一覧から L3 または L2 スイッチを1台選択してください。", parent=win)
                    return
                nid = sel[0]
                if not self.is_manageable_switch(nid):
                    messagebox.showwarning("対象外", "ポートマネージャーは「L3スイッチ」または「L2スイッチ」を選択した場合のみ開けます。", parent=win)
                    return
                self.open_port_manager_window(initial_sw_id=nid)

            def toggle_hide_selected():
                targets = [nid for nid in checked_ids if nid not in ("CORE_PC", "WWW_CLOUD")]
                if not targets:
                    messagebox.showinfo("未選択", "左端のチェックボックスで対象機器を選択してください。", parent=win)
                    return
                for nid in targets:
                    self.nodes[nid]["hidden"] = not self.nodes[nid].get("hidden", False)
                self.validate_topology_structure()
                self._save_settings()
                reload_list()

            def delete_selected():
                targets = [nid for nid in checked_ids if nid not in ("CORE_PC", "WWW_CLOUD")]
                if not targets:
                    messagebox.showinfo("未選択", "左端のチェックボックスで削除対象を選択してください。", parent=win)
                    return
                if not messagebox.askyesno("削除確認", f"選択された {len(targets)} 台の機器を削除しますか？", parent=win):
                    return
                self._delete_nodes(targets)
                checked_ids.difference_update(targets)
                reload_list()

            seg_box = tk.LabelFrame(
                dl_pane,
                text=" VLANセグメント対応表（ダブルクリックまたは「編集」からスプレッドシート編集） ",
                font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B", padx=8, pady=5
            )
            dl_pane.add(seg_box, minsize=140, stretch="always")

            seg_top = tk.Frame(seg_box, bg="#1E293B")
            seg_top.pack(fill=tk.X, pady=(0, 4))

            seg_list_frame = tk.Frame(seg_box, bg="#1E293B")
            seg_list_frame.pack(fill=tk.BOTH, expand=True)

            seg_cols = ("site", "prefix", "vlan_id", "vlan_name", "desc")
            tv_seg = ttk.Treeview(seg_list_frame, columns=seg_cols, show="headings", height=4)
            for sc, sh, sw in [
                ("site", "拠点", 90), ("prefix", "IPプレフィックス/範囲", 185),
                ("vlan_id", "VLAN ID", 80), ("vlan_name", "VLAN名", 115), ("desc", "用途メモ", 250)
            ]:
                tv_seg.heading(sc, text=sh)
                tv_seg.column(sc, width=sw, anchor="center" if sc in ("site", "vlan_id") else "w")
            self._attach_treeview_sort(tv_seg, {
                "site": "str", "prefix": "ip", "vlan_id": "vlan", "vlan_name": "str", "desc": "str"
            })
            self._attach_treeview_column_dnd(tv_seg, order_save_key="vlan_segments")
            self._attach_treeview_column_move_controls(seg_top, tv_seg, {"site": "拠点", "prefix": "IPプレフィックス/範囲", "vlan_id": "VLAN ID", "vlan_name": "VLAN名", "desc": "用途メモ"}, order_save_key="vlan_segments")
            sb_seg = ttk.Scrollbar(seg_list_frame, orient="vertical", command=tv_seg.yview)
            tv_seg.configure(yscrollcommand=sb_seg.set)
            tv_seg.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb_seg.pack(side=tk.RIGHT, fill=tk.Y)

            def reload_seg_tree():
                for item in tv_seg.get_children():
                    tv_seg.delete(item)
                for idx, seg in enumerate(self.vlan_segments):
                    p_disp = seg.get("ip_range") or seg.get("prefix", "")
                    tv_seg.insert("", tk.END, iid=str(idx), values=(
                        seg.get("site", ""), p_disp, seg.get("vlan_id", "00"),
                        seg.get("vlan_name", "VLAN00"), seg.get("desc", "")
                    ))

            def import_seg_and_refresh():
                self.import_vlan_segment_file(win)
                self.recalculate_all_nodes_vlan()
                reload_seg_tree()
                reload_list()

            def refresh_both():
                reload_seg_tree()
                reload_list()
            tk.Button(seg_top, text="編集", command=lambda: self.open_spreadsheet_editor_window(initial_tab=1, on_saved_cb=refresh_both),
                      bg="#1F618D", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=12, pady=2).pack(side=tk.RIGHT, padx=2)

            tk.Button(top_bar, text="編集", command=lambda: self.open_spreadsheet_editor_window(initial_tab=0, on_saved_cb=refresh_both),
                      bg="#1F618D", fg="#FFFFFF", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4).pack(side=tk.LEFT, padx=(0, 6))
            tk.Button(top_bar, text="機器一覧エクセルCSV読み込み", command=import_excel_or_csv, bg="#2E7D7B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=8, pady=4).pack(side=tk.LEFT, padx=2)
            tk.Button(top_bar, text="VLAN表エクセルCSV読み込み", command=import_seg_and_refresh, bg="#5E81AC", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=4).pack(side=tk.LEFT, padx=2)
            tk.Button(top_bar, text="トポロジー表示 ON/OFF", command=toggle_hide_selected, bg="#4C566A", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=4).pack(side=tk.LEFT, padx=2)
            tk.Button(top_bar, text="✕ 削除", command=delete_selected, bg="#C0392B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=8, pady=4).pack(side=tk.LEFT, padx=(8, 2))
            tk.Button(top_bar, text="CSV雛形", command=export_csv_template, bg="#34495E", fg="#EBCB8B", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=4).pack(side=tk.LEFT, padx=2)
            # === MINET_V7233_WIRE_3BTN_TOPBAR ===
            try:
                _tpl_cmd = globals().get('_m7233_export_xlsx_template')
                if not callable(_tpl_cmd):
                    _fb = delete_selected
                    _tpl_cmd = _fb if callable(_fb) else (lambda: None)
                if 'top_bar' in locals() and '_m7233_mount_3btn_toolbar' in globals():
                    # === MINET_V7233_HOOK_CBS ===
                    try:
                        _owner = self if 'self' in locals() else None
                        if _owner is not None:
                            if 'import_excel_or_csv' in locals() and callable(import_excel_or_csv):
                                _owner._m7233_device_import_cb = lambda _p=None: import_excel_or_csv()
                            if 'import_seg_and_refresh' in locals() and callable(import_seg_and_refresh):
                                _owner._m7233_vlan_import_cb = lambda _p=None: import_seg_and_refresh()
                            if 'refresh_both' in locals() and callable(refresh_both):
                                _owner._m7233_refresh_cb = refresh_both
                    except Exception:
                        pass
                    _m7233_mount_3btn_toolbar(self if 'self' in locals() else None, top_bar, template_cmd=_tpl_cmd)
            except Exception:
                pass
            # === MINET_V7233_WIRE_3BTN ===
            try:
                _bar = None
                if _bar is not None and '_m7233_mount_3btn_toolbar' in globals():
                    _m7233_mount_3btn_toolbar(self, _bar, template_cmd=globals().get('_m7233_export_xlsx_template'))
            except Exception:
                pass

            reload_seg_tree()
            reload_list()

        _w = self._open_singleton_window("DEVICE_LIST", build)
        self.root.after(50, lambda: _m61733_wire_device_list_events(self, _w))

    # =========================================================================
    # 専用別ウィンドウ：スプレッドシート一括編集（機器マスタ ＆ VLANセグメント）
    # =========================================================================
    def _resolve_device_type_from_excel_cols(self, maker_str, model_str, proto_str, fallback_dtype=""):
        """機器タイプ・機器型式・telnet/ssh列から Netmiko/内部 device_type を自動判別する。"""
        mk = (maker_str or "").strip().lower()
        md = (model_str or "").strip().lower()
        pr = (proto_str or "").strip().lower()
        text = f"{mk} {md}"

        is_telnet = ("telnet" in pr and "ssh" not in pr) or (pr == "a")
        if any(k in text for k in ("forti", "fw-", "rt0")):
            return "fortinet_SSH"
        if any(k in text for k in ("aplfm", "apresialight", "fm108", "fm116", "fm124", "d-link")):
            return "apresia_light_telnet" if is_telnet else "apresia_light_SSH"
        if "cisco" in text or "c9300" in text or "2960" in text:
            return "cisco_ios_telnet" if is_telnet else "cisco_ios_SSH"
        if "apresia" in text:
            return "apresia_aeos_telnet" if is_telnet else "apresia_aeos_SSH"
        if "alaxala" in text or "ax12" in text or "ax23" in text or "ax25" in text or "ax36" in text:
            return "alaxala_ax36s_telnet" if is_telnet else "alaxala_ax36s_SSH"
        if fallback_dtype:
            return self._format_device_type_label(fallback_dtype)
        return "alaxala_ax36s_telnet" if is_telnet else "alaxala_ax36s_SSH"

    def _infer_maker_from_node(self, node):
        if node.get("maker"):
            return node["maker"]
        dt = (node.get("device_type") or "").lower()
        if "forti" in dt:
            return "Fortigate"
        if "cisco" in dt:
            return "Cisco"
        if "apresia" in dt:
            return "Apresia"
        if "alaxala" in dt:
            return "Alaxala"
        return ""

    def _infer_proto_from_node(self, node):
        if node.get("proto_mode"):
            return node["proto_mode"]
        dt = (node.get("device_type") or "").lower()
        if "forti" in dt:
            return "sshのみ"
        if dt.endswith("_telnet"):
            return "telnetのみ"
        return "〇"

    def open_spreadsheet_editor_window(self, initial_tab=0, on_saved_cb=None):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - スプレッドシート編集")
            win.geometry("1420x820")
            win.minsize(1040, 600)
            win.configure(bg="#0F172A")

            nb = ttk.Notebook(win)
            nb.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

            tab_dev = tk.Frame(nb, bg="#111827")
            tab_vlan = tk.Frame(nb, bg="#111827")
            nb.add(tab_dev, text="  📊 機器マスタ（Excel台帳列順・スプレッドシート）  ")
            nb.add(tab_vlan, text="  🌐 VLANセグメント（スプレッドシート）  ")

            def col_letter(idx):
                return chr(ord("A") + idx) if idx < 26 else f"A{chr(ord('A') + idx - 26)}"

            def create_sheet_grid(parent, col_specs, initial_rows, sheet_name="sheet"):
                bar = tk.Frame(parent, bg="#1E293B", pady=5, padx=8)
                bar.pack(fill=tk.X)

                fx_bar = tk.Frame(parent, bg="#1B1F27", pady=4, padx=8)
                fx_bar.pack(fill=tk.X)
                lbl_coord = tk.Label(fx_bar, text="A1", width=6, bg="#2E3440", fg="#F1C40F", font=("Consolas", 9, "bold"), relief=tk.RIDGE, bd=1)
                lbl_coord.pack(side=tk.LEFT, padx=(0, 6))
                tk.Label(fx_bar, text="fx", fg="#88C0D0", bg="#1B1F27", font=("Segoe UI", 9, "italic bold")).pack(side=tk.LEFT, padx=(0, 4))
                fx_var = tk.StringVar()
                ent_fx = tk.Entry(fx_bar, textvariable=fx_var, bg="#252A34", fg="#FFFFFF", insertbackground="#F1C40F",
                                  font=("Consolas", 9), relief=tk.FLAT)
                ent_fx.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=2, padx=(0, 10))
                lbl_sel_info = tk.Label(fx_bar, text="行: 0  |  選択: 1セル (マウスドラッグ / Shift+クリックで複数選択)", fg="#9AA5B4", bg="#1B1F27", font=("Yu Gothic UI", 8))
                lbl_sel_info.pack(side=tk.RIGHT)

                find_bar = tk.Frame(parent, bg="#222733", pady=4, padx=8)
                tk.Label(find_bar, text="検索:", fg="#ECEFF4", bg="#222733", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
                ent_find = tk.Entry(find_bar, width=18, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
                ent_find.pack(side=tk.LEFT, padx=4, ipady=2)
                tk.Label(find_bar, text="置換:", fg="#ECEFF4", bg="#222733", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT, padx=(8, 0))
                ent_repl = tk.Entry(find_bar, width=18, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
                ent_repl.pack(side=tk.LEFT, padx=4, ipady=2)
                lbl_find_msg = tk.Label(find_bar, text="", fg="#A3BE8C", bg="#222733", font=("Yu Gothic UI", 8))
                lbl_find_msg.pack(side=tk.RIGHT, padx=6)

                wrap = tk.Frame(parent, bg="#0B1120")
                wrap.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

                cv = tk.Canvas(wrap, bg="#0B1120", highlightthickness=0)
                vbar = ttk.Scrollbar(wrap, orient="vertical", command=cv.yview)
                hbar = ttk.Scrollbar(wrap, orient="horizontal", command=cv.xview)
                inner = tk.Frame(cv, bg="#0B1120")

                inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
                cv.create_window((0, 0), window=inner, anchor="nw")
                cv.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)

                cv.grid(row=0, column=0, sticky="nsew")
                vbar.grid(row=0, column=1, sticky="ns")
                hbar.grid(row=1, column=0, sticky="ew")
                wrap.rowconfigure(0, weight=1)
                wrap.columnconfigure(0, weight=1)

                def on_mousewheel(e):
                    cv.yview_scroll(int(-1 * (e.delta / 120)), "units")
                cv.bind("<MouseWheel>", on_mousewheel)

                sheet_state = {
                    "rows": [],
                    "active": (0, 0),
                    "anchor": (0, 0),
                    "sel_range": (0, 0, 0, 0),
                    "dragging": False,
                    "widget_pos": {},  # Entry widget -> (r_i, c_i)
                    "undo_stack": [],
                    "sort_col": None,
                    "sort_rev": False,
                    "find_visible": False,
                    "syncing_fx": False,
                }

                def snapshot_undo():
                    snap = []
                    for robj in sheet_state["rows"]:
                        snap.append((robj["meta"], [e.get() for e in robj["entries"]]))
                    sheet_state["undo_stack"].append(snap)
                    if len(sheet_state["undo_stack"]) > 30:
                        sheet_state["undo_stack"].pop(0)

                def get_norm_range():
                    r1, c1, r2, c2 = sheet_state["sel_range"]
                    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)

                def refresh_selection_visuals():
                    n_rows = len(sheet_state["rows"])
                    r1, c1, r2, c2 = get_norm_range()
                    for r_i, robj in enumerate(sheet_state["rows"]):
                        base_bg = "#1B1F27" if (r_i % 2 == 0) else "#212630"
                        for c_i, ent in enumerate(robj["entries"]):
                            if r1 <= r_i <= r2 and c1 <= c_i <= c2:
                                ent.configure(bg="#27496D")
                            else:
                                ent.configure(bg=base_bg)
                    ar, ac = sheet_state["active"]
                    if 0 <= ar < n_rows and 0 <= ac < len(col_specs):
                        lbl_coord.config(text=f"{col_letter(ac)}{ar + 1}")
                        sheet_state["syncing_fx"] = True
                        fx_var.set(sheet_state["rows"][ar]["entries"][ac].get())
                        sheet_state["syncing_fx"] = False
                    cnt_r = max(0, r2 - r1 + 1)
                    cnt_c = max(0, c2 - c1 + 1)
                    lbl_sel_info.config(text=f"全 {n_rows} 行  |  選択: {cnt_r}行×{cnt_c}列 ({col_letter(c1)}{r1+1}:{col_letter(c2)}{r2+1})")

                def on_fx_change(*args):
                    if sheet_state["syncing_fx"]:
                        return
                    ar, ac = sheet_state["active"]
                    if 0 <= ar < len(sheet_state["rows"]) and 0 <= ac < len(col_specs):
                        ent = sheet_state["rows"][ar]["entries"][ac]
                        val = fx_var.get()
                        if ent.get() != val:
                            ent.delete(0, tk.END)
                            ent.insert(0, val)
                fx_var.trace_add("write", on_fx_change)

                def focus_cell(r_i, c_i, extend_sel=False):
                    if not (0 <= r_i < len(sheet_state["rows"]) and 0 <= c_i < len(col_specs)):
                        return
                    sheet_state["active"] = (r_i, c_i)
                    if extend_sel:
                        ar0, ac0 = sheet_state["anchor"]
                        sheet_state["sel_range"] = (ar0, ac0, r_i, c_i)
                    else:
                        sheet_state["anchor"] = (r_i, c_i)
                        sheet_state["sel_range"] = (r_i, c_i, r_i, c_i)
                    ent = sheet_state["rows"][r_i]["entries"][c_i]
                    ent.focus_set()
                    ent.select_range(0, tk.END)
                    refresh_selection_visuals()

                def regrid_all_rows():
                    sheet_state["widget_pos"].clear()
                    for idx_n, robj in enumerate(sheet_state["rows"]):
                        gr = idx_n + 1
                        robj["lbl"].config(text=str(gr))
                        robj["lbl"].grid(row=gr, column=0, sticky="nsew")
                        robj["lbl"].bind("<Button-1>", lambda ev, r=idx_n: select_entire_row(r))
                        for ci, ent in enumerate(robj["entries"]):
                            ent.grid(row=gr, column=ci + 1, sticky="nsew")
                            sheet_state["widget_pos"][ent] = (idx_n, ci)
                            bind_cell_events(ent, idx_n, ci)
                    refresh_selection_visuals()

                def select_entire_row(r_i):
                    if 0 <= r_i < len(sheet_state["rows"]):
                        sheet_state["active"] = (r_i, 0)
                        sheet_state["anchor"] = (r_i, 0)
                        sheet_state["sel_range"] = (r_i, 0, r_i, len(col_specs) - 1)
                        sheet_state["rows"][r_i]["entries"][0].focus_set()
                        refresh_selection_visuals()

                def select_entire_col(c_i):
                    if sheet_state["rows"]:
                        sheet_state["active"] = (0, c_i)
                        sheet_state["anchor"] = (0, c_i)
                        sheet_state["sel_range"] = (0, c_i, len(sheet_state["rows"]) - 1, c_i)
                        sheet_state["rows"][0]["entries"][c_i].focus_set()
                        refresh_selection_visuals()

                def sort_by_col(c_i):
                    if not sheet_state["rows"]:
                        return
                    snapshot_undo()
                    if sheet_state["sort_col"] == c_i:
                        sheet_state["sort_rev"] = not sheet_state["sort_rev"]
                    else:
                        sheet_state["sort_col"] = c_i
                        sheet_state["sort_rev"] = False
                    ckey = col_specs[c_i][0]
                    def _k(robj):
                        v = robj["entries"][c_i].get().strip()
                        if ckey in ("ip", "prefix"):
                            m = re.search(r"(\d+)\.(\d+)\.(\d+)(?:\.(\d+))?", v)
                            if m:
                                return (0, tuple(int(g or 0) for g in m.groups()), v.lower())
                        if ckey == "vlan_id":
                            m = re.search(r"(\d+)", v)
                            if m:
                                return (0, (int(m.group(1)),), v.lower())
                        return (1 if not v else 0, (), v.lower())
                    sheet_state["rows"].sort(key=_k, reverse=sheet_state["sort_rev"])
                    for idx_h, hbtn in enumerate(hdr_buttons):
                        arr = (" ▼" if sheet_state["sort_rev"] else " ▲") if idx_h == c_i else ""
                        hbtn.config(text=f"{col_letter(idx_h)}: {col_specs[idx_h][1]}{arr}")
                    regrid_all_rows()

                def copy_range_tsv(evt=None):
                    r1, c1, r2, c2 = get_norm_range()
                    lines = []
                    for r_i in range(r1, r2 + 1):
                        if 0 <= r_i < len(sheet_state["rows"]):
                            vals = [sheet_state["rows"][r_i]["entries"][c_i].get().strip() for c_i in range(c1, c2 + 1)]
                            lines.append("\t".join(vals))
                    if lines:
                        win.clipboard_clear()
                        win.clipboard_append("\n".join(lines))
                        win.update()
                    return "break"

                def copy_all_tsv():
                    out_lines = ["\t".join(t for _, t, _ in col_specs)]
                    for r_obj in sheet_state["rows"]:
                        out_lines.append("\t".join(e.get().strip() for e in r_obj["entries"]))
                    win.clipboard_clear()
                    win.clipboard_append("\n".join(out_lines))
                    win.update()
                    messagebox.showinfo("コピー完了", f"全 {len(sheet_state['rows'])} 行をコピーしました。そのままExcelへ貼付できます。", parent=win)

                def paste_tsv_at_active(evt=None):
                    try:
                        raw = win.clipboard_get()
                    except Exception:
                        return "break"
                    lines = [l for l in raw.splitlines() if l.strip()]
                    if not lines:
                        return "break"
                    snapshot_undo()
                    start_r, start_c = sheet_state["active"]
                    r_written = 0
                    for r_off, line in enumerate(lines):
                        vals = line.split("\t")
                        if r_off == 0 and vals and vals[0].strip() in ("エリア①", "エリア①(拠点)", "表示名(ホスト名)", "IPプレフィックス", "name", "prefix"):
                            continue
                        tr = start_r + r_written
                        while tr >= len(sheet_state["rows"]):
                            add_row()
                        for c_off, val in enumerate(vals):
                            tc = start_c + c_off
                            if tc < len(col_specs):
                                ent = sheet_state["rows"][tr]["entries"][tc]
                                ent.delete(0, tk.END)
                                ent.insert(0, val.strip())
                        r_written += 1
                    refresh_selection_visuals()
                    return "break"

                def autofill_down(increment=False, evt=None):
                    r1, c1, r2, c2 = get_norm_range()
                    if r1 == r2:
                        r2 = len(sheet_state["rows"]) - 1
                    if r1 >= r2:
                        messagebox.showinfo("オートフィル", "先頭セル（または2行以上の範囲）を選択してください。", parent=win)
                        return "break"
                    snapshot_undo()
                    for c_i in range(c1, c2 + 1):
                        base_val = sheet_state["rows"][r1]["entries"][c_i].get().strip()
                        for step_i, r_idx in enumerate(range(r1 + 1, r2 + 1), 1):
                            val = self._increment_smart_value(base_val, step_i) if increment else base_val
                            ent = sheet_state["rows"][r_idx]["entries"][c_i]
                            ent.delete(0, tk.END)
                            ent.insert(0, val)
                    refresh_selection_visuals()
                    return "break"

                def clear_selected_cells(evt=None):
                    r1, c1, r2, c2 = get_norm_range()
                    if r1 == r2 and c1 == c2:
                        return
                    snapshot_undo()
                    for r_i in range(r1, r2 + 1):
                        for c_i in range(c1, c2 + 1):
                            sheet_state["rows"][r_i]["entries"][c_i].delete(0, tk.END)
                    refresh_selection_visuals()
                    return "break"

                def do_undo(evt=None):
                    if not sheet_state["undo_stack"]:
                        return "break"
                    snap = sheet_state["undo_stack"].pop()
                    while len(sheet_state["rows"]) > len(snap):
                        robj = sheet_state["rows"].pop()
                        robj["lbl"].destroy()
                        for e in robj["entries"]:
                            e.destroy()
                    while len(sheet_state["rows"]) < len(snap):
                        add_row()
                    for r_i, (meta, vals) in enumerate(snap):
                        sheet_state["rows"][r_i]["meta"] = meta
                        for c_i, v in enumerate(vals):
                            ent = sheet_state["rows"][r_i]["entries"][c_i]
                            ent.delete(0, tk.END)
                            ent.insert(0, v)
                    regrid_all_rows()
                    return "break"

                def toggle_find_bar(evt=None):
                    if sheet_state["find_visible"]:
                        find_bar.pack_forget()
                        sheet_state["find_visible"] = False
                    else:
                        find_bar.pack(fill=tk.X, before=wrap)
                        sheet_state["find_visible"] = True
                        ent_find.focus_set()
                    return "break"

                def find_next():
                    kw = ent_find.get().strip().lower()
                    if not kw or not sheet_state["rows"]:
                        return
                    ar, ac = sheet_state["active"]
                    n_r, n_c = len(sheet_state["rows"]), len(col_specs)
                    start_flat = ar * n_c + ac + 1
                    total = n_r * n_c
                    for offset in range(total):
                        idx_f = (start_flat + offset) % total
                        rr, cc = divmod(idx_f, n_c)
                        if kw in sheet_state["rows"][rr]["entries"][cc].get().lower():
                            focus_cell(rr, cc)
                            lbl_find_msg.config(text=f"一致: {col_letter(cc)}{rr+1}", fg="#A3BE8C")
                            return
                    lbl_find_msg.config(text="一致なし", fg="#FF6B6B")

                def replace_all():
                    kw = ent_find.get()
                    rep = ent_repl.get()
                    if not kw:
                        return
                    snapshot_undo()
                    cnt = 0
                    for robj in sheet_state["rows"]:
                        for ent in robj["entries"]:
                            cur = ent.get()
                            if kw in cur:
                                ent.delete(0, tk.END)
                                ent.insert(0, cur.replace(kw, rep))
                                cnt += 1
                    lbl_find_msg.config(text=f"{cnt} 件を置換しました", fg="#F1C40F")
                    refresh_selection_visuals()

                tk.Button(find_bar, text="次を検索", command=find_next, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8).pack(side=tk.LEFT, padx=3)
                tk.Button(find_bar, text="すべて置換", command=replace_all, bg="#D97B29", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=8).pack(side=tk.LEFT, padx=3)
                tk.Button(find_bar, text="✕", command=toggle_find_bar, bg="#4B5262", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=6).pack(side=tk.RIGHT)

                def bind_cell_events(ent, r_i, c_i):
                    def on_click(ev, r=r_i, c=c_i):
                        if ev.state & 0x0001:  # Shift+Click 範囲選択
                            ar0, ac0 = sheet_state["anchor"]
                            sheet_state["active"] = (r, c)
                            sheet_state["sel_range"] = (ar0, ac0, r, c)
                            refresh_selection_visuals()
                            return "break"
                        sheet_state["dragging"] = True
                        sheet_state["active"] = (r, c)
                        sheet_state["anchor"] = (r, c)
                        sheet_state["sel_range"] = (r, c, r, c)
                        refresh_selection_visuals()

                    def on_drag(ev):
                        if not sheet_state["dragging"]:
                            return
                        target_w = win.winfo_containing(ev.x_root, ev.y_root)
                        pos = sheet_state["widget_pos"].get(target_w)
                        if pos is not None:
                            tr, tc = pos
                            ar0, ac0 = sheet_state["anchor"]
                            if sheet_state["sel_range"] != (ar0, ac0, tr, tc):
                                sheet_state["active"] = (tr, tc)
                                sheet_state["sel_range"] = (ar0, ac0, tr, tc)
                                refresh_selection_visuals()
                            if (tr, tc) != (ar0, ac0):
                                return "break"

                    def on_release(ev):
                        sheet_state["dragging"] = False

                    def on_key_sync(ev, r=r_i, c=c_i):
                        if sheet_state["active"] == (r, c):
                            sheet_state["syncing_fx"] = True
                            fx_var.set(ent.get())
                            sheet_state["syncing_fx"] = False

                    ent.bind("<Button-1>", on_click)
                    ent.bind("<B1-Motion>", on_drag)
                    ent.bind("<ButtonRelease-1>", on_release)
                    ent.bind("<KeyRelease>", on_key_sync)
                    ent.bind("<Down>", lambda ev, r=r_i, c=c_i: (focus_cell(r + 1, c, bool(ev.state & 0x0001)), "break")[1])
                    ent.bind("<Up>", lambda ev, r=r_i, c=c_i: (focus_cell(r - 1, c, bool(ev.state & 0x0001)), "break")[1])
                    ent.bind("<Return>", lambda ev, r=r_i, c=c_i: (focus_cell(r - 1 if (ev.state & 0x0001) else r + 1, c), "break")[1])
                    ent.bind("<Tab>", lambda ev, r=r_i, c=c_i: (focus_cell(r, c + 1), "break")[1])
                    ent.bind("<Shift-Tab>", lambda ev, r=r_i, c=c_i: (focus_cell(r, c - 1), "break")[1])
                    ent.bind("<Control-Right>", lambda ev, r=r_i, c=c_i: (focus_cell(r, c + 1, bool(ev.state & 0x0001)), "break")[1])
                    ent.bind("<Control-Left>", lambda ev, r=r_i, c=c_i: (focus_cell(r, c - 1, bool(ev.state & 0x0001)), "break")[1])
                    ent.bind("<Control-c>", copy_range_tsv)
                    ent.bind("<Control-v>", paste_tsv_at_active)
                    ent.bind("<Control-d>", lambda ev: autofill_down(False, ev))
                    ent.bind("<Control-z>", do_undo)
                    ent.bind("<Control-f>", toggle_find_bar)
                    ent.bind("<Delete>", clear_selected_cells)
                    ent.bind("<MouseWheel>", on_mousewheel)

                tk.Label(inner, text="#", width=4, bg="#2E3440", fg="#EBCB8B", font=("Consolas", 9, "bold"), relief=tk.RIDGE, bd=1).grid(row=0, column=0, sticky="nsew")
                hdr_buttons = []
                for c_idx, (_, title, w_ch) in enumerate(col_specs):
                    hb = tk.Button(
                        inner, text=f"{col_letter(c_idx)}: {title}", width=w_ch,
                        bg="#2E3440", fg="#ECEFF4", activebackground="#334155", activeforeground="#F1C40F",
                        font=("Yu Gothic UI", 8, "bold"), relief=tk.RIDGE, bd=1, pady=2,
                        command=lambda ci=c_idx: sort_by_col(ci)
                    )
                    hb.grid(row=0, column=c_idx + 1, sticky="nsew")
                    hb.bind("<Button-3>", lambda ev, ci=c_idx: select_entire_col(ci))
                    hdr_buttons.append(hb)

                def add_row(values_dict=None, meta=None, insert_at=None):
                    r_i = len(sheet_state["rows"]) if insert_at is None else insert_at
                    lbl_no = tk.Label(inner, text=str(r_i + 1), width=4, bg="#1E293B", fg="#9AA5B4", font=("Consolas", 8), relief=tk.RIDGE, bd=1, cursor="hand2")
                    ents = []
                    bg_r = "#1B1F27" if (r_i % 2 == 0) else "#212630"
                    for c_idx, (ckey, _, w_ch) in enumerate(col_specs):
                        e = tk.Entry(inner, width=w_ch, bg=bg_r, fg="#FFFFFF", insertbackground="#F1C40F",
                                     font=("Consolas", 9), relief=tk.SOLID, bd=1, highlightthickness=1, highlightcolor="#5DADE2")
                        if values_dict:
                            e.insert(0, str(values_dict.get(ckey, "")))
                        ents.append(e)
                    robj = {"meta": meta, "entries": ents, "lbl": lbl_no}
                    if insert_at is None:
                        sheet_state["rows"].append(robj)
                        gr = r_i + 1
                        lbl_no.grid(row=gr, column=0, sticky="nsew")
                        lbl_no.bind("<Button-1>", lambda ev, r=r_i: select_entire_row(r))
                        for ci, ent in enumerate(ents):
                            ent.grid(row=gr, column=ci + 1, sticky="nsew")
                            sheet_state["widget_pos"][ent] = (r_i, ci)
                            bind_cell_events(ent, r_i, ci)
                    else:
                        sheet_state["rows"].insert(insert_at, robj)
                        regrid_all_rows()

                for r_meta, r_vals in initial_rows:
                    add_row(r_vals, meta=r_meta)
                refresh_selection_visuals()

                def insert_row_above():
                    snapshot_undo()
                    r0, _ = sheet_state["active"]
                    add_row(insert_at=max(0, r0))
                    focus_cell(max(0, r0), 0)

                def duplicate_active_row():
                    r0, _ = sheet_state["active"]
                    if not (0 <= r0 < len(sheet_state["rows"])):
                        return
                    snapshot_undo()
                    vals_d = {col_specs[i][0]: sheet_state["rows"][r0]["entries"][i].get() for i in range(len(col_specs))}
                    add_row(values_dict=vals_d, meta=None, insert_at=r0 + 1)
                    focus_cell(r0 + 1, 0)

                def delete_selected_rows():
                    r1, _, r2, _ = get_norm_range()
                    if not sheet_state["rows"]:
                        return
                    snapshot_undo()
                    for idx_del in range(min(r2, len(sheet_state["rows"]) - 1), max(0, r1) - 1, -1):
                        r_obj = sheet_state["rows"].pop(idx_del)
                        r_obj["lbl"].destroy()
                        for e in r_obj["entries"]:
                            e.destroy()
                    regrid_all_rows()

                def export_sheet_csv():
                    save_path = filedialog.asksaveasfilename(
                        parent=win,
                        initialdir=self.base_dir,
                        initialfile=f"minet_{sheet_name}_{time.strftime('%Y%m%d_%H%M%S')}.csv",
                        defaultextension=".csv",
                        filetypes=[("CSV files", "*.csv")]
                    )
                    if not save_path:
                        return
                    with open(save_path, mode="w", encoding="utf-8-sig", newline="") as f:
                        w = csv.writer(f)
                        w.writerow([t for _, t, _ in col_specs])
                        for robj in sheet_state["rows"]:
                            w.writerow([e.get().strip() for e in robj["entries"]])
                    messagebox.showinfo("CSV出力完了", f"保存しました:\n{save_path}", parent=win)

                tk.Button(bar, text="＋ 空行追加", command=lambda: (snapshot_undo(), add_row(), focus_cell(len(sheet_state["rows"]) - 1, 0)),
                          bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="＋ 上に挿入", command=insert_row_above,
                          bg="#2E7D7B", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="⧉ 行複製", command=duplicate_active_row,
                          bg="#3B6998", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="✕ 行削除", command=delete_selected_rows,
                          bg="#C0392B", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="↶ 元に戻す(Ctrl+Z)", command=do_undo,
                          bg="#4B5262", fg="#EBCB8B", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=3)
                tk.Button(bar, text="🔍 検索/置換(Ctrl+F)", command=toggle_find_bar,
                          bg="#34495E", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="📋 全行コピー", command=copy_all_tsv,
                          bg="#4B5262", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="📥 貼付(Ctrl+V)", command=paste_tsv_at_active,
                          bg="#2874A6", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="⬇ 同値フィル(Ctrl+D)", command=lambda: autofill_down(False),
                          bg="#6C3483", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="⬇ 連番(+1)フィル", command=lambda: autofill_down(True),
                          bg="#8E44AD", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)
                tk.Button(bar, text="📄 CSV出力", command=export_sheet_csv,
                          bg="#2E4053", fg="#88C0D0", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=7, pady=3).pack(side=tk.LEFT, padx=2)

                return bar, sheet_state

            # --- タブ1: 機器マスタ スプレッドシート（Excel台帳と完全統一の列順） ---
            dev_specs = [
                ("area",       "エリア①",        10),
                ("area2",      "エリア②",        14),
                ("maker",      "機器タイプ",      11),
                ("model",      "機器型式",        18),
                ("label",      "ホスト名",        20),
                ("ip",         "管理IPアドレス",  15),
                ("proto_mode", "telnet/ssh",     11),
                ("username",   "ID",             11),
                ("password",   "Pass",           14),
                ("role",       "階層(自動)",      10),
                ("parent",     "親機器",          18),
                ("port",       "接続ポート",      15),
                ("memo",       "メモ",            16),
            ]
            dev_init = []
            for nid, n in self.nodes.items():
                if nid == "WWW_CLOUD":
                    continue
                dev_init.append((nid, {
                    "area":       self.infer_area_for_node(n),
                    "area2":      n.get("area2", ""),
                    "maker":      self._infer_maker_from_node(n),
                    "model":      n.get("model", ""),
                    "label":      n.get("label", ""),
                    "ip":         n.get("ip", ""),
                    "proto_mode": self._infer_proto_from_node(n),
                    "username":   n.get("username", ""),
                    "password":   n.get("password", ""),
                    "role":       n.get("role", "END_PC"),
                    "parent":     self.format_parent_display(n.get("parent", "")),
                    "port":       n.get("port", ""),
                    "memo":       n.get("memo", ""),
                }))

            dev_bar, dev_sheet = create_sheet_grid(tab_dev, dev_specs, dev_init, sheet_name="devices")

            def save_dev_sheet():
                new_nodes = {}
                if "WWW_CLOUD" in self.nodes:
                    new_nodes["WWW_CLOUD"] = self.nodes["WWW_CLOUD"]
                for r_obj in dev_sheet["rows"]:
                    vals = {spec[0]: r_obj["entries"][i].get().strip() for i, spec in enumerate(dev_specs)}
                    if not vals["label"] and not vals["ip"]:
                        continue
                    old_nid = r_obj["meta"]
                    if old_nid and old_nid in self.nodes:
                        nd = self.nodes[old_nid]
                        nid = old_nid
                    else:
                        nid = f"DEV_{vals['ip']}" if vals["ip"] else f"DEV_{int(time.time())}_{len(new_nodes)}"
                        nd = {
                            "id": nid, "dns": "", "mac": "", "hidden": False,
                            "env_info": "", "x": 500.0, "y": 320.0,
                            "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0, "speed_mbps": 0.0, "history": []
                        }
                    nd["area"] = vals["area"]
                    if vals["area"]:
                        self.ensure_area_defined(vals["area"])
                    nd["area2"] = vals["area2"]
                    nd["maker"] = vals["maker"]
                    nd["model"] = vals["model"]
                    nd["proto_mode"] = vals["proto_mode"]
                    nd["label"] = vals["label"] or vals["ip"]
                    nd["ip"] = vals["ip"]
                    nd["username"] = vals["username"]
                    nd["password"] = vals["password"]
                    nd["secret"] = vals["password"]
                    nd["port"] = vals["port"]
                    memo_val = vals["memo"]
                    if not memo_val and vals["model"]:
                        memo_val = f"{vals['area']} {vals['model']}".strip()
                    nd["memo"] = memo_val
                    nd["device_type"] = self._resolve_device_type_from_excel_cols(
                        vals["maker"], vals["model"], vals["proto_mode"], fallback_dtype=nd.get("device_type", "")
                    )
                    nd["role"] = vals["role"] if vals["role"] in ROLE_HIERARCHY else self.infer_device_role(nd["label"], nd["ip"], f"{vals['maker']} {vals['model']} {memo_val}")
                    vid, vname, vlbl = self.resolve_vlan_by_ip(nd["ip"])
                    nd["vlan_id"], nd["vlan_name"], nd["vlan"] = vid, vname, vlbl
                    nd["_raw_parent"] = vals["parent"]
                    new_nodes[nid] = nd

                self.nodes = new_nodes
                for nid, nd in self.nodes.items():
                    if nid in ("CORE_PC", "WWW_CLOUD"):
                        nd.pop("_raw_parent", None)
                        continue
                    rp = nd.pop("_raw_parent", "")
                    nd["parent"] = self.parse_parent_display(rp) if rp else ""
                self._enforce_site_star_tree_parents(force_rebuild=False)
                self.validate_topology_structure()
                self._save_settings()
                if on_saved_cb:
                    on_saved_cb()
                messagebox.showinfo("一括保存完了", f"機器マスタ（{len(self.nodes)}件）を一括保存しました。", parent=win)

            tk.Button(dev_bar, text="💾 一括保存・反映", command=save_dev_sheet,
                      bg="#D97B29", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=3).pack(side=tk.RIGHT, padx=4)

            # --- タブ2: VLANセグメント スプレッドシート ---
            vlan_specs = [
                ("site", "拠点", 12),
                ("prefix", "IPプレフィックス / 開始IP-終了IP", 28),
                ("vlan_id", "VLAN ID", 11),
                ("vlan_name", "VLAN名", 16),
                ("desc", "用途メモ", 32),
            ]
            vlan_init = [(idx, {**seg, "prefix": seg.get("ip_range") or seg.get("prefix", "")}) for idx, seg in enumerate(self.vlan_segments)]
            vlan_bar, vlan_sheet = create_sheet_grid(tab_vlan, vlan_specs, vlan_init, sheet_name="vlans")

            def save_vlan_sheet():
                new_segs = []
                for r_obj in vlan_sheet["rows"]:
                    vals = {spec[0]: r_obj["entries"][i].get().strip() for i, spec in enumerate(vlan_specs)}
                    site_v, raw_p, vid = vals.get("site", ""), vals["prefix"], vals["vlan_id"]
                    if not raw_p or not vid:
                        continue
                    kind, norm_p = self._parse_ip_range_or_prefix(raw_p)
                    pref_v = norm_p if kind == "prefix" else ""
                    rng_v = norm_p if kind == "range" else ""
                    oct3 = norm_p.rstrip(".").split(".")[2] if (kind == "prefix" and len(norm_p.rstrip(".").split(".")) >= 3) else ""
                    new_segs.append({
                        "site": site_v,
                        "prefix": pref_v,
                        "ip_range": rng_v,
                        "octet3": oct3,
                        "vlan_id": vid,
                        "vlan_name": vals["vlan_name"] or f"VLAN{vid}",
                        "desc": vals["desc"]
                    })
                self.vlan_segments = new_segs
                self.recalculate_all_nodes_vlan()
                if on_saved_cb:
                    on_saved_cb()
                messagebox.showinfo("一括保存完了", f"VLANセグメント（{len(new_segs)}件）を保存し、全機器のVLANを再判定しました。", parent=win)

            tk.Button(vlan_bar, text="💾 一括保存・全機器再判定", command=save_vlan_sheet,
                      bg="#D97B29", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=3).pack(side=tk.RIGHT, padx=4)

            nb.select(initial_tab)

        self._open_singleton_window("SPREADSHEET_EDITOR", build, parent=self.open_windows.get("DEVICE_LIST"))

    # =========================================================================
    # チェックボックス選択式 インポートダイアログ
    # =========================================================================
    def _open_checkbox_import_dialog(self, parent_win, candidates, on_confirm_callback):
        dlg = tk.Toplevel(parent_win)
        dlg.title("インポート機器の選択（チェックボックス選択・重複自動除外）")
        dlg.geometry("940x550")
        dlg.configure(bg="#111827")
        dlg.transient(parent_win)
        dlg.grab_set()

        existing_ips = {n.get("ip", "").strip() for n in self.nodes.values() if n.get("ip")}
        existing_names = {n.get("label", "").strip().lower() for n in self.nodes.values() if n.get("label")}

        items_state = []
        for cand in candidates:
            is_dup = (cand["ip"] in existing_ips) or (cand["name"].lower() in existing_names)
            items_state.append({
                "checked": (not is_dup),
                "is_dup": is_dup,
                "data": cand
            })

        top_bar = tk.Frame(dlg, bg="#1E293B", pady=8, padx=10)
        top_bar.pack(fill=tk.X, padx=10, pady=(10, 4))

        tk.Label(top_bar, text="絞り込み:", fg="white", bg="#1E293B", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT)
        filter_var = tk.StringVar()
        ent_filter = tk.Entry(top_bar, textvariable=filter_var, width=26, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        ent_filter.pack(side=tk.LEFT, padx=6, ipady=2)

        cols = ("chk", "status", "role", "name", "ip", "device_type", "vlan_id", "memo")
        tv = ttk.Treeview(dlg, columns=cols, show="headings", height=16)
        for c, h_txt, w_px in [
            ("chk", "選択", 50), ("status", "状態", 90), ("role", "自動階層判定", 130),
            ("name", "機器名(ホスト名)", 165), ("ip", "管理IPアドレス", 115),
            ("device_type", "接続方式", 135), ("vlan_id", "自動VLAN", 75), ("memo", "拠点・備考", 150)
        ]:
            tv.heading(c, text=h_txt)
            tv.column(c, width=w_px, anchor="center" if c in ("chk", "status", "vlan_id") else "w")
        tv.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        self._attach_treeview_sort(tv, {"chk": "str", "status": "str", "role": "str", "name": "str", "ip": "ip", "device_type": "str", "vlan_id": "vlan", "memo": "str"})

        def render_rows(*args):
            kw = filter_var.get().strip().lower()
            for item in tv.get_children():
                tv.delete(item)
            for idx, st in enumerate(items_state):
                d = st["data"]
                if kw and kw not in (d["name"] + d["ip"] + d["memo"]).lower():
                    continue
                chk_mark = "☑" if st["checked"] else "☐"
                st_txt = "重複(登録済)" if st["is_dup"] else "新規"
                r_key = self.infer_device_role(d["name"], d["ip"], d["memo"])
                r_lbl = ROLE_HIERARCHY[r_key]["label"]
                tv.insert("", tk.END, iid=str(idx), values=(
                    chk_mark, st_txt, r_lbl, d["name"], d["ip"], d["device_type"], d["vlan_id"], d["memo"]
                ))

        filter_var.trace_add("write", render_rows)

        def on_row_click(event):
            row_id = tv.identify_row(event.y)
            if not row_id:
                return
            idx = int(row_id)
            if items_state[idx]["is_dup"]:
                messagebox.showinfo("重複不可", f"{items_state[idx]['data']['name']} ({items_state[idx]['data']['ip']}) はすでに登録されているため選択できません。", parent=dlg)
                return
            items_state[idx]["checked"] = not items_state[idx]["checked"]
            render_rows()

        tv.bind("<Button-1>", on_row_click)

        def set_all(flag):
            kw = filter_var.get().strip().lower()
            for st in items_state:
                d = st["data"]
                if kw and kw not in (d["name"] + d["ip"] + d["memo"]).lower():
                    continue
                if not st["is_dup"]:
                    st["checked"] = flag
            render_rows()

        def confirm_import():
            selected_list = []
            seen_ips = set(existing_ips)
            seen_names = set(existing_names)
            for st in items_state:
                if st["checked"] and not st["is_dup"]:
                    d = st["data"]
                    if d["ip"] not in seen_ips and d["name"].lower() not in seen_names:
                        seen_ips.add(d["ip"])
                        seen_names.add(d["name"].lower())
                        selected_list.append(d)
            on_confirm_callback(selected_list)
            dlg.destroy()

        tk.Button(top_bar, text="☑ 表示中をすべて選択", command=lambda: set_all(True), bg="#3B6998", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3).pack(side=tk.LEFT, padx=4)
        tk.Button(top_bar, text="☐ すべて解除", command=lambda: set_all(False), bg="#4B5262", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3).pack(side=tk.LEFT, padx=4)

        bot = tk.Frame(dlg, bg="#111827", pady=8)
        bot.pack(fill=tk.X, padx=10)
        tk.Button(bot, text="✔ チェックした機器をインポート実行", command=confirm_import, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=18, pady=6).pack(side=tk.RIGHT, padx=4)
        tk.Button(bot, text="キャンセル", command=dlg.destroy, bg="#7E2222", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.RIGHT, padx=4)

        render_rows()

    def import_vlan_segment_file(self, parent_win):
        path = filedialog.askopenfilename(
            parent=parent_win,
            initialdir=self.base_dir,
            title="VLAN・IPセグメント対応表 (Excel / CSV) を選択",
            filetypes=[("Excel / CSV files", "*.xlsx *.xls *.csv"), ("Excel files", "*.xlsx *.xls"), ("CSV files", "*.csv")]
        )
        if not path:
            return

        new_segs = []
        if path.lower().endswith((".xlsx", ".xls")):
            if not HAS_OPENPYXL:
                messagebox.showerror("ライブラリ不足", "openpyxl が未インストールです。", parent=parent_win)
                return
            try:
                wb = openpyxl.load_workbook(path, data_only=True)
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    for r in range(1, ws.max_row + 1):
                        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(18, ws.max_column + 1))]
                        row_joined = " ".join(vals)
                        m_vlan = re.search(r"(?:VLAN\s*|vlan\s*|^|\s)(\d{1,4})(?:\s|$|/)", row_joined)
                        if not m_vlan:
                            continue
                        vid = m_vlan.group(1)
                        if vid in ("0", "24", "16", "8", "255"):
                            continue
                        site_hit = ""
                        for a_nm in self.get_area_choices():
                            if a_nm and a_nm in row_joined:
                                site_hit = a_nm
                                break
                        m_rng = re.search(r"(\d+\.\d+\.\d+\.\d+\s*[-~〜～]\s*\d+\.\d+\.\d+\.\d+)", row_joined)
                        if m_rng:
                            kind, norm_r = self._parse_ip_range_or_prefix(m_rng.group(1))
                            if kind == "range":
                                new_segs.append({
                                    "site": site_hit, "prefix": "", "ip_range": norm_r, "octet3": "",
                                    "vlan_id": vid, "vlan_name": f"VLAN{vid}", "desc": site_hit
                                })
                                continue
                        m_ip = re.search(r"(\d+\.\d+\.\d+\.)\d*", row_joined)
                        if m_ip:
                            pref = m_ip.group(1)
                            oct3 = pref.rstrip(".").split(".")[2]
                            desc = " ".join([v for v in vals if v and pref not in v and v != vid][:2])
                            new_segs.append({
                                "site": site_hit, "prefix": pref, "ip_range": "", "octet3": oct3,
                                "vlan_id": vid, "vlan_name": f"VLAN{vid}", "desc": desc[:20]
                            })
            except Exception as e:
                messagebox.showerror("Excel読込エラー", str(e), parent=parent_win)
                return
        else:
            for enc in ("utf-8-sig", "cp932", "utf-8"):
                try:
                    with open(path, mode="r", encoding=enc) as f:
                        for row in csv.reader(f):
                            row_joined = " ".join(row)
                            m_ip = re.search(r"(\d+\.\d+\.\d+\.)\d*", row_joined)
                            m_vlan = re.search(r"(?:VLAN\s*|vlan\s*|^|\s)(\d{1,4})(?:\s|$|/)", row_joined)
                            if m_ip and m_vlan:
                                pref = m_ip.group(1)
                                vid = m_vlan.group(1)
                                if vid in ("0", "24", "16", "8", "255"):
                                    continue
                                oct3 = pref.rstrip(".").split(".")[2]
                                desc = " ".join([v for v in row if v and pref not in v and v != vid][:2])
                                new_segs.append({
                                    "prefix": pref, "octet3": oct3,
                                    "vlan_id": vid, "vlan_name": f"VLAN{vid}", "desc": desc[:20]
                                })
                    if new_segs:
                        break
                except Exception:
                    continue

        if not new_segs:
            messagebox.showwarning("読込結果", "有効なIPセグメントとVLAN番号の組み合わせが見つかりませんでした。", parent=parent_win)
            return

        seg_by_pref = {s["prefix"]: s for s in self.vlan_segments}
        for s in new_segs:
            seg_by_pref[s["prefix"]] = s
        self.vlan_segments = list(seg_by_pref.values())
        self._save_settings()
        messagebox.showinfo("VLANセグメント読込完了", f"{len(new_segs)} 件のIPセグメント⇔VLAN対応を取り込みました。", parent=parent_win)

    # =========================================================================
    # ポートマネージャー（SW選択即ログイン → 全24ポート show vlan・帯域・DNS/IP一括表示）
    # =========================================================================
    def _load_port_cache(self):
        """前回ポートマネージャーで読み取ったポート情報（状態・帯域・VLAN・接続情報）を読み込む。"""
        import json
        if not hasattr(self, "port_cache_path") or not os.path.exists(self.port_cache_path):
            return {}
        try:
            with open(self.port_cache_path, mode="r", encoding="utf-8") as f:
                data = json.load(f)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _save_port_cache(self, cache_dict):
        """ポートマネージャーで取得したポート情報を永続保存する。"""
        import json
        if not hasattr(self, "port_cache_path"):
            return
        try:
            with open(self.port_cache_path, mode="w", encoding="utf-8") as f:
                json.dump(cache_dict, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _apply_ports_with_diff(self, sw_id, new_rows, state, tv_port, lbl_fetch_status, write_log):
        """
        前回保存されたポート情報と比較し、差異があれば更新して差分サマリーを返す。
        """
        prev_rows = state["sw_ports_cache"].get(sw_id) or self.saved_port_cache.get(sw_id) or []
        prev_map = {r.get("port", ""): r for r in prev_rows if r.get("port")}
        diff_msgs = []
        updated_rows = []
        for nr in new_rows:
            row_c = dict(nr)
            p_name = row_c.get("port", "")
            pr = prev_map.get(p_name)
            if pr:
                changes = []
                for fld, jlbl in (("status", "状態"), ("speed", "帯域"), ("vlan", "VLAN"), ("peer", "接続先")):
                    old_v = str(pr.get(fld, "") or "")
                    new_v = str(row_c.get(fld, "") or "")
                    # 初回の「取得待ち...」や「待機」「-」からの確定はノイズになりすぎるため、実データ同士または明確な変化を記録
                    if old_v != new_v and not (old_v in ("待機", "取得待ち...", "-") and new_v in ("-", "未所属 / Default", "")):
                        if old_v != new_v:
                            changes.append(f"{jlbl}: {old_v} → {new_v}")
                if changes:
                    diff_msgs.append(f"{p_name} ({', '.join(changes)})")
            updated_rows.append(row_c)

        state["sw_ports_cache"][sw_id] = updated_rows
        self.saved_port_cache[sw_id] = updated_rows
        self._save_port_cache(self.saved_port_cache)
        return updated_rows, diff_msgs

    def _load_arp_mac_cache(self):
        import json
        if not hasattr(self, "arp_mac_cache_path") or not os.path.exists(self.arp_mac_cache_path):
            return {}
        try:
            with open(self.arp_mac_cache_path, mode="r", encoding="utf-8") as f:
                data = json.load(f)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _save_arp_mac_cache(self, cache_dict):
        import json
        if not hasattr(self, "arp_mac_cache_path"):
            return
        try:
            with open(self.arp_mac_cache_path, mode="w", encoding="utf-8") as f:
                json.dump(cache_dict, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _build_mac_learning_records(self, sw, arp_raw, mac_raw):
        """ARPテーブルとMAC学習表を突き合わせ、DNS/IP台帳との名前整合性情報付きレコード一覧を作る。"""
        arp_map = self._parse_arp(arp_raw or "")  # mac -> ip
        ip_to_mac = {v: k for k, v in arp_map.items() if v}
        mac_entries = self._parse_mac(mac_raw or "")  # (vlan, mac, port)

        existing_by_ip = {}
        existing_by_mac = {}
        for nid, nd in self.nodes.items():
            if nid in ("CORE_PC", "WWW_CLOUD"):
                continue
            ip_k = (nd.get("ip") or "").strip()
            mac_k = self._normalize_mac(nd.get("mac") or "")
            if ip_k:
                existing_by_ip[ip_k] = nd
            if len(mac_k) == 17:
                existing_by_mac[mac_k] = nd

        records = []
        seen_keys = set()

        for vl, mc, pt in mac_entries:
            mc_n = self._normalize_mac(mc)
            ip_v = arp_map.get(mc_n, "")
            dedup_key = (mc_n, ip_v, pt)
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)

            ledger_nd = existing_by_mac.get(mc_n) or (existing_by_ip.get(ip_v) if ip_v else None)
            ledger_name = (ledger_nd.get("label") or "") if ledger_nd else ""
            dns_name = self._resolve_dns(ip_v) if ip_v else ""

            if ledger_name:
                rec_name = ledger_name
                name_src = "IP/機器台帳"
            elif dns_name and dns_name != ip_v:
                rec_name = dns_name
                name_src = "DNS逆引き"
            else:
                rec_name = ip_v or mc_n
                name_src = "未登録(IP/MAC)"

            is_gw = bool(ip_v and ip_v.endswith(".1"))
            is_reg = bool(ledger_nd is not None)
            records.append({
                "mac": mc_n,
                "ip": ip_v,
                "vlan": vl or "-",
                "port": pt or "-",
                "dns": dns_name,
                "ledger_name": ledger_name,
                "name": rec_name,
                "name_src": name_src,
                "is_gw": is_gw,
                "is_reg": is_reg,
                "checked": (not is_gw) and (not is_reg) and bool(ip_v),
            })

        # ARPにのみ存在するIPも補完
        for mc_n, ip_v in arp_map.items():
            if any(r["ip"] == ip_v for r in records if ip_v):
                continue
            ledger_nd = existing_by_ip.get(ip_v)
            ledger_name = (ledger_nd.get("label") or "") if ledger_nd else ""
            dns_name = self._resolve_dns(ip_v) if ip_v else ""
            rec_name = ledger_name or (dns_name if (dns_name and dns_name != ip_v) else ip_v)
            name_src = "IP/機器台帳" if ledger_name else ("DNS逆引き" if (dns_name and dns_name != ip_v) else "ARPのみ")
            is_gw = bool(ip_v and ip_v.endswith(".1"))
            is_reg = bool(ledger_nd is not None)
            records.append({
                "mac": mc_n,
                "ip": ip_v,
                "vlan": "-",
                "port": "ARP/上位",
                "dns": dns_name,
                "ledger_name": ledger_name,
                "name": rec_name,
                "name_src": name_src,
                "is_gw": is_gw,
                "is_reg": is_reg,
                "checked": (not is_gw) and (not is_reg) and bool(ip_v),
            })

        records.sort(key=lambda r: (
            tuple(int(p) for p in r["ip"].split(".") if p.isdigit()) if r["ip"] else (999, 999, 999, 999),
            r["port"],
            r["mac"]
        ))
        return records

    def _sync_arp_mac_and_prune_missing(self, sw, new_records, write_log):
        """
        ARP/MAC学習表を保存し、前回このSW配下でARP/MACから追加された機器のうち、
        今回の再取得で消えているものはトポロジーから削除する。
        """
        sw_id = sw["id"]
        prev_entry = self.saved_arp_mac_cache.get(sw_id) if isinstance(self.saved_arp_mac_cache, dict) else {}
        prev_records = prev_entry.get("records", []) if isinstance(prev_entry, dict) else []
        prev_ips = { (r.get("ip") or "").strip() for r in prev_records if (r.get("ip") or "").strip() }
        prev_macs = { self._normalize_mac(r.get("mac") or "") for r in prev_records if len(self._normalize_mac(r.get("mac") or "")) == 17 }

        cur_ips = { (r.get("ip") or "").strip() for r in new_records if (r.get("ip") or "").strip() }
        cur_macs = { self._normalize_mac(r.get("mac") or "") for r in new_records if len(self._normalize_mac(r.get("mac") or "")) == 17 }

        removed_count = 0
        if prev_records:
            for nid, nd in list(self.nodes.items()):
                if nid in ("CORE_PC", "WWW_CLOUD"):
                    continue
                if nd.get("parent") != sw_id:
                    continue
                memo_txt = nd.get("memo") or ""
                if "ARP発見" not in memo_txt and "MAC学習" not in memo_txt:
                    continue
                nd_ip = (nd.get("ip") or "").strip()
                nd_mac = self._normalize_mac(nd.get("mac") or "")
                ip_gone = bool(nd_ip and nd_ip in prev_ips and nd_ip not in cur_ips)
                mac_gone = bool(len(nd_mac) == 17 and nd_mac in prev_macs and nd_mac not in cur_macs)
                if ip_gone or (not nd_ip and mac_gone):
                    del self.nodes[nid]
                    removed_count += 1

        self.saved_arp_mac_cache[sw_id] = {
            "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "records": new_records,
        }
        self._save_arp_mac_cache(self.saved_arp_mac_cache)
        if removed_count > 0:
            self._save_settings()
            self.root.after(0, self.draw_view)
            write_log(f"[{sw['ip']}] 今回の学習表から消えた {removed_count} 台をトポロジーから削除しました。", sw_id=sw_id)
        return removed_count

    def _open_mac_learning_editor_dialog(self, parent_win, sw, records, write_log):
        """MACアドレス学習表の一覧表示・DNS/IP台帳照合による名前整合・編集確認ダイアログ。"""
        sw_id = sw["id"]
        dlg = tk.Toplevel(parent_win)
        dlg.title(f"MACアドレス学習表（一覧・名前整合・編集確認） - {sw['label']}")
        dlg.geometry("1080x580")
        dlg.configure(bg="#111827")
        self._bring_window_to_front(dlg, parent=parent_win)

        hdr_f = tk.Frame(dlg, bg="#1E293B", pady=8, padx=10)
        hdr_f.pack(fill=tk.X, padx=10, pady=(10, 4))
        tk.Label(
            hdr_f,
            text=f"対象SW: {sw['label']} ({sw['ip']})  |  行ダブルクリックで名前・IP・メモを編集、チェックでトポロジーへ追加できます。",
            font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B"
        ).pack(side=tk.LEFT)

        def sync_names_with_ledger():
            cnt_fix = 0
            existing_by_ip = {
                (nd.get("ip") or "").strip(): nd
                for nid, nd in self.nodes.items()
                if nid not in ("CORE_PC", "WWW_CLOUD") and (nd.get("ip") or "").strip()
            }
            existing_by_mac = {
                self._normalize_mac(nd.get("mac") or ""): nd
                for nid, nd in self.nodes.items()
                if nid not in ("CORE_PC", "WWW_CLOUD") and len(self._normalize_mac(nd.get("mac") or "")) == 17
            }
            for r in records:
                nd_m = existing_by_mac.get(r["mac"]) or (existing_by_ip.get(r["ip"]) if r["ip"] else None)
                if nd_m:
                    lbl_m = (nd_m.get("label") or "").strip()
                    if lbl_m and r["name"] != lbl_m:
                        r["name"] = lbl_m
                        r["ledger_name"] = lbl_m
                        r["name_src"] = "IP/機器台帳"
                        cnt_fix += 1
                    if r["mac"] and not (nd_m.get("mac") or "").strip():
                        nd_m["mac"] = r["mac"]
                elif r["ip"]:
                    dns_n = self._resolve_dns(r["ip"])
                    if dns_n and dns_n != r["ip"] and r["name"] != dns_n:
                        r["name"] = dns_n
                        r["dns"] = dns_n
                        r["name_src"] = "DNS逆引き"
                        cnt_fix += 1
            self.saved_arp_mac_cache[sw_id] = {
                "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                "records": records,
            }
            self._save_arp_mac_cache(self.saved_arp_mac_cache)
            self._save_settings()
            _render_recs()
            messagebox.showinfo("名前整合完了", f"DNSおよびIP/機器台帳と照合し、{cnt_fix} 件の名前を整合させました。", parent=dlg)

        tk.Button(
            hdr_f, text="🔗 DNS/IP台帳で名前整合", command=sync_names_with_ledger,
            bg="#2B7A8B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3
        ).pack(side=tk.RIGHT)

        cols_m = ("chk", "state", "name", "src", "ip", "mac", "vlan", "port", "dns")
        tv_m = ttk.Treeview(dlg, columns=cols_m, show="headings", height=16)
        col_defs = [
            ("chk", "追加", 52, "center"),
            ("state", "判定", 85, "center"),
            ("name", "整合後名称", 200, "w"),
            ("src", "名前根拠", 105, "center"),
            ("ip", "IPアドレス", 125, "w"),
            ("mac", "MACアドレス", 150, "w"),
            ("vlan", "VLAN", 68, "center"),
            ("port", "学習ポート", 145, "w"),
            ("dns", "DNS名", 165, "w"),
        ]
        for c_id, c_txt, c_w, c_anc in col_defs:
            tv_m.heading(c_id, text=c_txt)
            tv_m.column(c_id, width=c_w, anchor=c_anc)
        tv_m.pack(fill=tk.BOTH, expand=True, padx=10, pady=6)
        self._attach_treeview_sort(tv_m, {
            "chk": "str", "state": "str", "name": "str", "src": "str",
            "ip": "ip", "mac": "str", "vlan": "vlan", "port": "port", "dns": "str"
        })

        def _render_recs():
            for it in tv_m.get_children():
                tv_m.delete(it)
            for idx_r, rec in enumerate(records):
                st_lbl = "登録済" if rec.get("is_reg") else ("GW(.1)" if rec.get("is_gw") else "新規")
                tv_m.insert("", tk.END, iid=str(idx_r), values=(
                    "☑" if rec.get("checked") else "☐",
                    st_lbl,
                    rec.get("name", ""),
                    rec.get("name_src", ""),
                    rec.get("ip", "") or "-",
                    rec.get("mac", "") or "-",
                    rec.get("vlan", "-"),
                    rec.get("port", "-"),
                    rec.get("dns", "") or "-",
                ))

        def _on_click_m(ev):
            if tv_m.identify_column(ev.x) == "#1":
                rid = tv_m.identify_row(ev.y)
                if rid and rid.isdigit():
                    i = int(rid)
                    records[i]["checked"] = not records[i].get("checked", False)
                    _render_recs()

        def _on_dclick_m(ev):
            rid = tv_m.identify_row(ev.y)
            if not rid or not rid.isdigit():
                return
            i = int(rid)
            rec = records[i]
            ed = tk.Toplevel(dlg)
            ed.title(f"MAC学習レコード編集 - {rec.get('mac', '')}")
            ed.geometry("420x230")
            ed.configure(bg="#22252D")
            self._bring_window_to_front(ed, parent=dlg)

            tk.Label(ed, text="整合後名称:", fg="#ECEFF4", bg="#22252D", font=("Yu Gothic UI", 9)).grid(row=0, column=0, sticky="w", padx=12, pady=8)
            e_nm = tk.Entry(ed, width=28, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            e_nm.insert(0, rec.get("name", ""))
            e_nm.grid(row=0, column=1, padx=8, pady=8, ipady=2)

            tk.Label(ed, text="IPアドレス:", fg="#ECEFF4", bg="#22252D", font=("Yu Gothic UI", 9)).grid(row=1, column=0, sticky="w", padx=12, pady=8)
            e_ip = tk.Entry(ed, width=28, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            e_ip.insert(0, rec.get("ip", ""))
            e_ip.grid(row=1, column=1, padx=8, pady=8, ipady=2)

            tk.Label(ed, text="学習ポート:", fg="#ECEFF4", bg="#22252D", font=("Yu Gothic UI", 9)).grid(row=2, column=0, sticky="w", padx=12, pady=8)
            e_pt = tk.Entry(ed, width=28, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            e_pt.insert(0, rec.get("port", ""))
            e_pt.grid(row=2, column=1, padx=8, pady=8, ipady=2)

            def _save_rec():
                rec["name"] = e_nm.get().strip() or rec.get("ip") or rec.get("mac")
                rec["name_src"] = "手動編集"
                rec["ip"] = e_ip.get().strip()
                rec["port"] = e_pt.get().strip()
                self.saved_arp_mac_cache[sw_id] = {
                    "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "records": records,
                }
                self._save_arp_mac_cache(self.saved_arp_mac_cache)
                _render_recs()
                ed.destroy()

            tk.Button(ed, text="✔ 反映保存", command=_save_rec, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=5).grid(row=3, column=0, columnspan=2, pady=12)

        tv_m.bind("<Button-1>", _on_click_m)
        tv_m.bind("<Double-Button-1>", _on_dclick_m)
        _render_recs()

        def _add_checked_to_topo():
            added_cnt = 0
            a1 = self.infer_area_for_node(sw)
            a2 = (sw.get("area2") or "").strip()
            for rec in records:
                if not rec.get("checked"):
                    continue
                ip_v = (rec.get("ip") or "").strip()
                mac_v = (rec.get("mac") or "").strip()
                if not ip_v and not mac_v:
                    continue
                nid_new = f"DEV_{ip_v}" if ip_v else f"DEV_{mac_v.replace(':', '')}"
                if nid_new in self.nodes:
                    continue
                vid, vname, vlbl = self.resolve_vlan_by_ip(ip_v)
                self.nodes[nid_new] = {
                    "id": nid_new, "label": rec.get("name") or ip_v or mac_v, "ip": ip_v,
                    "dns": rec.get("dns", ""), "mac": mac_v,
                    "port": rec.get("port", ""), "vlan": vlbl,
                    "role": "END_PC", "hidden": False,
                    "username": "", "password": "", "device_type": "",
                    "vlan_id": vid, "vlan_name": vname,
                    "parent": sw_id, "area": a1, "area2": a2,
                    "env_info": "", "memo": f"MAC学習 ({sw['label']})",
                    "x": sw.get("x", 500.0) + 80.0,
                    "y": sw.get("y", 300.0) + 80.0,
                    "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0,
                    "speed_mbps": 0.0, "history": []
                }
                added_cnt += 1
            if added_cnt > 0:
                self._save_settings()
                self.auto_layout()
                write_log(f"[{sw['ip']}] {added_cnt} 台をMAC学習表からトポロジーへ追加しました。", sw_id=sw_id)
            dlg.destroy()

        bf_m = tk.Frame(dlg, bg="#111827", pady=8)
        bf_m.pack(fill=tk.X, padx=10)
        tk.Button(bf_m, text="✔ チェックした機器をトポロジーへ追加", command=_add_checked_to_topo,
                  bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT)
        tk.Button(bf_m, text="閉じる", command=dlg.destroy,
                  bg="#4B5262", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT)

    def _open_vlan_action_window(self, parent_win, sw, target_port, save_auth_cb, write_log):
        """コマンドボタンから開く別ウィンドウ：アクセスVLAN設定とトランク設定をまとめて操作する。"""
        sw_id = sw["id"]
        dlg = tk.Toplevel(parent_win)
        dlg.title(f"VLAN設定（アクセス / トランク） - {sw['label']}")
        dlg.geometry("620x320")
        dlg.configure(bg="#111827")
        self._bring_window_to_front(dlg, parent=parent_win)

        tk.Label(
            dlg,
            text=f"対象SW: {sw['label']} ({sw['ip']})  |  対象ポート: {target_port or '未指定'}",
            font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#111827"
        ).pack(anchor="w", padx=14, pady=(12, 8))

        acc_box = tk.LabelFrame(dlg, text=" アクセスポート VLAN設定 ＆ 実行 ", font=("Yu Gothic UI", 8, "bold"), fg="#A3BE8C", bg="#1E293B", padx=10, pady=8)
        acc_box.pack(fill=tk.X, padx=14, pady=4)

        r1 = tk.Frame(acc_box, bg="#1E293B")
        r1.pack(fill=tk.X, pady=2)
        tk.Label(r1, text="ポート:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        e_port = tk.Entry(r1, width=22, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        e_port.insert(0, target_port or "")
        e_port.pack(side=tk.LEFT, padx=(4, 10), ipady=2)

        tk.Label(r1, text="VLAN ID *:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        e_vid = tk.Entry(r1, width=7, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        e_vid.insert(0, "00")
        e_vid.pack(side=tk.LEFT, padx=(4, 10), ipady=2)

        tk.Label(r1, text="VLAN名:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        e_vname = tk.Entry(r1, width=12, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        e_vname.insert(0, "VLAN00")
        e_vname.pack(side=tk.LEFT, padx=4, ipady=2)

        r2 = tk.Frame(acc_box, bg="#1E293B")
        r2.pack(fill=tk.X, pady=(6, 2))
        tk.Label(r2, text="テスト宛先IP(任意):", fg="#88C0D0", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        e_ping = tk.Entry(r2, width=15, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        e_ping.pack(side=tk.LEFT, padx=(4, 10), ipady=2)

        tk.Label(r2, text="テスト送信元VLAN(任意):", fg="#88C0D0", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
        e_svlan = tk.Entry(r2, width=7, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
        e_svlan.pack(side=tk.LEFT, padx=4, ipady=2)

        def _run_access_vlan():
            p_v = e_port.get().strip()
            if not p_v:
                messagebox.showwarning("入力不足", "対象ポートを入力してください。", parent=dlg)
                return
            save_auth_cb()
            vid_v = e_vid.get().strip() or "00"
            vnm_v = e_vname.get().strip() or f"VLAN{vid_v}"
            tip_v = e_ping.get().strip()
            sv_v = e_svlan.get().strip()

            row_cfg = {
                "name": sw["label"], "ip": sw["ip"],
                "username": sw.get("username", ""), "password": sw.get("password", ""),
                "secret": sw.get("secret", ""), "device_type": sw.get("device_type", "alaxala_ax36s_telnet"),
                "vlan_id": vid_v, "vlan_name": vnm_v, "interface": p_v,
                "ping_target": tip_v, "source_vlan": sv_v
            }

            def worker():
                write_log(f"=== VLAN設定実行: {sw['label']} ({sw['ip']}) / {p_v} -> VLAN {vid_v} ===", sw_id=sw_id)
                self._exec_vlan_push(row_cfg, lambda m: write_log(m, sw_id=sw_id))
                sw["port"] = p_v
                sw["vlan"] = f"VLAN {vid_v}"
                self._save_settings()
                self.root.after(0, self.draw_view)
                if tip_v:
                    write_log("リンクアップ安定のため10秒待機中...", sw_id=sw_id)
                    time.sleep(10)
                    self._exec_vlan_ping(row_cfg, lambda m: write_log(m, sw_id=sw_id))
                write_log("=== 完了 ===\n", sw_id=sw_id)

            threading.Thread(target=worker, daemon=True).start()

        def _open_trunk_sub():
            p_v = e_port.get().strip()
            if not p_v:
                messagebox.showwarning("入力不足", "対象ポートを入力してください。", parent=dlg)
                return
            save_auth_cb()
            self._open_trunk_config_dialog(dlg, sw, p_v, lambda m: write_log(m, sw_id=sw_id))

        bf = tk.Frame(dlg, bg="#111827", pady=10)
        bf.pack(fill=tk.X, padx=14)
        tk.Button(bf, text="✔ アクセスVLAN投入・保存", command=_run_access_vlan,
                  bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT, padx=4)
        tk.Button(bf, text="🔀 トランク設定画面を開く", command=_open_trunk_sub,
                  bg="#6C3483", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT, padx=4)
        tk.Button(bf, text="閉じる", command=dlg.destroy,
                  bg="#4B5262", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT)

    def _build_default_24_ports(self, device_type=""):
        vkey = self._get_vendor_key(device_type)
        rows = []
        for i in range(1, 25):
            if vkey == "cisco":
                pname = f"GigabitEthernet1/0/{i}"
            elif vkey == "apresia":
                pname = f"1/{i}"
            elif vkey == "fortinet":
                pname = f"internal{i}"
            else:
                pname = f"gigabitethernet 1/0/{i}"
            rows.append({
                "port": pname,
                "status": "待機",
                "speed": "-",
                "vlan": "取得待ち...",
                "peer": "-"
            })
        return rows

    def open_port_manager_window(self, initial_sw_id=None):
        synced_switches = self.get_synced_switches()
        if not synced_switches:
            messagebox.showinfo("L3/L2スイッチなし", "トポロジーに L3スイッチ または L2スイッチ が登録されていません。\n先に「機器一覧」からスイッチを追加してください。")
            return

        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - ポートマネージャー")
            win.geometry("1440x860")
            win.minsize(920, 620)
            win.configure(bg="#111827")

            state = {
                "selected_sw_id": initial_sw_id if (initial_sw_id and any(s["id"] == initial_sw_id for s in synced_switches)) else synced_switches[0]["id"],
                "selected_port": "",
                "fetch_token": 0,
                "is_fetching": False,
                "sw_logs": {},
                "sw_ports_cache": {k: [dict(x) for x in v] for k, v in self.saved_port_cache.items() if isinstance(v, list)}
            }

            outer_pane = tk.PanedWindow(win, orient=tk.VERTICAL, bg="#334155", sashwidth=7, sashrelief=tk.RAISED, opaqueresize=False)
            outer_pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

            top_pane = tk.PanedWindow(outer_pane, orient=tk.HORIZONTAL, bg="#334155", sashwidth=7, sashrelief=tk.RAISED, opaqueresize=False)
            outer_pane.add(top_pane, minsize=240, height=345)

            step1 = tk.LabelFrame(top_pane, text=" STEP 1. SW選択（エリア①確認 / 列クリックでソート） ", font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B", padx=8, pady=6)
            top_pane.add(step1, minsize=340, width=510)

            sw_cols = ("area", "role", "label", "ip")
            tv_sw = ttk.Treeview(step1, columns=sw_cols, show="headings", height=7)
            tv_sw.heading("area", text="エリア①")
            tv_sw.heading("role", text="階層")
            tv_sw.heading("label", text="スイッチ名")
            tv_sw.heading("ip", text="管理IP")
            tv_sw.column("area", width=72, anchor="center")
            tv_sw.column("role", width=52, anchor="center")
            tv_sw.column("label", width=215)
            tv_sw.column("ip", width=112)
            tv_sw.pack(fill=tk.BOTH, expand=True)
            self._attach_treeview_sort(tv_sw, {"area": "str", "role": "str", "label": "str", "ip": "ip"})

            auth_bar = tk.Frame(step1, bg="#1E293B")
            auth_bar.pack(fill=tk.X, pady=(5, 4))
            tk.Label(auth_bar, text="ID:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_uid = tk.Entry(auth_bar, width=10, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_uid.pack(side=tk.LEFT, padx=2)
            tk.Label(auth_bar, text="PW:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            ent_pwd = tk.Entry(auth_bar, width=11, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT, show="*")
            ent_pwd.pack(side=tk.LEFT, padx=2)
            cb_dtype = ttk.Combobox(auth_bar, values=[
                "cisco_ios_SSH", "cisco_ios_telnet",
                "alaxala_ax36s_SSH", "alaxala_ax36s_telnet",
                "apresia_aeos_SSH", "apresia_aeos_telnet",
                "apresia_light_SSH", "apresia_light_telnet",
                "fortinet_SSH"
            ], width=19)
            cb_dtype.pack(side=tk.LEFT, padx=2, fill=tk.X, expand=True)

            step2 = tk.LabelFrame(top_pane, text=" STEP 2. 全24ポート一覧（列ヘッダークリックでソート可能） ", font=("Yu Gothic UI", 9, "bold"), fg="#EBCB8B", bg="#1E293B", padx=8, pady=6)
            top_pane.add(step2, minsize=420)

            p_top = tk.Frame(step2, bg="#1E293B")
            p_top.pack(fill=tk.X, pady=(0, 4))
            lbl_target_summary = tk.Label(p_top, text="選択中SW: 未選択", font=("Yu Gothic UI", 8, "bold"), fg="#88C0D0", bg="#1E293B")
            lbl_target_summary.pack(side=tk.LEFT)
            lbl_fetch_status = tk.Label(p_top, text="未取得（右の「ポート取得」を押してください）", font=("Yu Gothic UI", 8, "bold"), fg="#EBCB8B", bg="#1E293B")
            lbl_fetch_status.pack(side=tk.RIGHT, padx=(4, 2))

            port_table_frame = tk.Frame(step2, bg="#1E293B")
            port_table_frame.pack(fill=tk.BOTH, expand=True)

            port_cols = ("port", "status", "speed", "vlan", "peer")
            tv_port = ttk.Treeview(port_table_frame, columns=port_cols, show="headings", height=9)
            tv_port.heading("port", text="ポート名 (1〜24+)")
            tv_port.heading("status", text="状態")
            tv_port.heading("speed", text="帯域")
            tv_port.heading("vlan", text="所属VLAN / 種別 (show vlan)")
            tv_port.heading("peer", text="接続先 IP / DNSホスト名 (MAC)")
            tv_port.column("port", width=165)
            tv_port.column("status", width=68, anchor="center")
            tv_port.column("speed", width=96, anchor="center")
            tv_port.column("vlan", width=220)
            tv_port.column("peer", width=350)

            sb_port = ttk.Scrollbar(port_table_frame, orient="vertical", command=tv_port.yview)
            tv_port.configure(yscrollcommand=sb_port.set)
            tv_port.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb_port.pack(side=tk.RIGHT, fill=tk.Y)
            self._attach_treeview_sort(tv_port, {"port": "port", "status": "str", "speed": "speed", "vlan": "vlan", "peer": "str"})

            p_bot = tk.Frame(step2, bg="#1E293B")
            p_bot.pack(fill=tk.X, pady=(4, 0))
            tk.Label(p_bot, text="選択ポート:", fg="#EBCB8B", bg="#1E293B", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT)
            ent_port = tk.Entry(p_bot, width=36, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT)
            ent_port.pack(side=tk.LEFT, padx=6, ipady=2)

            sub_nb = ttk.Notebook(outer_pane)
            outer_pane.add(sub_nb, minsize=250)

            tab_vendor = tk.Frame(sub_nb, bg="#111827")
            tab_term = tk.Frame(sub_nb, bg="#111827")
            tab_mon_log = tk.Frame(sub_nb, bg="#111827")
            sub_nb.add(tab_vendor, text="  選択中SW専用：VLAN設定 ＆ 保守コマンド・実行ログ  ")
            sub_nb.add(tab_term,   text="  内蔵ターミナル  ")
            sub_nb.add(tab_mon_log, text="  死活監視ログ確認 (Ping Logs)  ")

            sw_cmd_hdr = tk.Frame(tab_vendor, bg="#1B2631", pady=4, padx=10)
            sw_cmd_hdr.pack(fill=tk.X, pady=(4, 2))
            lbl_active_cmd_sw = tk.Label(sw_cmd_hdr, text="📌 操作対象SW: 未選択", font=("Yu Gothic UI", 9, "bold"), fg="#58D68D", bg="#1B2631")
            lbl_active_cmd_sw.pack(side=tk.LEFT)



            vendor_box = tk.LabelFrame(tab_vendor, text=" 保守・診断コマンド ", font=("Yu Gothic UI", 8, "bold"), fg="#EBCB8B", bg="#1E293B", padx=6, pady=4)
            vendor_box.pack(fill=tk.X, pady=3)

            log_box = scrolledtext.ScrolledText(tab_vendor, font=("Consolas", 9), bg="#090D16", fg="#ECEFF4", height=10)

            def render_log_for_sw(sw_id):
                if not log_box.winfo_exists():
                    return
                log_box.delete("1.0", tk.END)
                lines = state["sw_logs"].get(sw_id, [])
                if lines:
                    log_box.insert(tk.END, "\n".join(lines) + "\n")
                    log_box.see(tk.END)
                else:
                    sw_obj = self.nodes.get(sw_id)
                    sw_nm = f"{sw_obj['label']} ({sw_obj['ip']})" if sw_obj else sw_id
                    log_box.insert(tk.END, f"[{sw_nm}] 実行ログはまだありません。STEP 1 の「ログイン」またはコマンドボタンを押してください。\n")

            def write_log(msg, sw_id=None):
                target_id = sw_id or state["selected_sw_id"]
                buf = state["sw_logs"].setdefault(target_id, [])
                buf.append(msg)
                if len(buf) > 1200:
                    del buf[:200]
                if target_id == state["selected_sw_id"] and log_box.winfo_exists():
                    if len(buf) == 1:
                        log_box.delete("1.0", tk.END)
                    log_box.insert(tk.END, msg + "\n")
                    log_box.see(tk.END)

            def clear_current_sw_log():
                sid = state["selected_sw_id"]
                state["sw_logs"][sid] = []
                render_log_for_sw(sid)

            tk.Button(sw_cmd_hdr, text="🧹 このSWのログをクリア", command=clear_current_sw_log,
                      bg="#4B5262", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8, pady=1).pack(side=tk.RIGHT)

            def update_summary():
                sw = self.nodes.get(state["selected_sw_id"])
                a1_tag = f"[{self.infer_area_for_node(sw) or '未設定'}] " if sw else ""
                sw_lbl = f"{a1_tag}{sw['label']} ({sw['ip']})" if sw else "未選択"
                p_lbl = ent_port.get().strip() or "未選択"
                lbl_target_summary.config(text=f"① {sw_lbl}  |  ② 選択ポート: {p_lbl}")
                if sw:
                    vkey = self._get_vendor_key(sw.get("device_type", ""))
                    vlabel = VENDOR_COMMAND_MATRIX.get(vkey, {}).get("label", "")
                    lbl_active_cmd_sw.config(text=f"📌 操作対象SW: {a1_tag}{sw['label']} ({sw['ip']})  [{vlabel}]")

            def save_sw_auth_to_master():
                sw = self.nodes.get(state["selected_sw_id"])
                if not sw:
                    return
                sw["username"] = ent_uid.get().strip()
                sw["password"] = ent_pwd.get().strip()
                sw["secret"] = sw["password"]
                sw["device_type"] = cb_dtype.get().strip()
                sw["port"] = ent_port.get().strip() or sw.get("port", "")
                self._save_settings()

            def show_ports_in_table(rows_list):
                for item in tv_port.get_children():
                    tv_port.delete(item)
                for idx_r, rinfo in enumerate(rows_list):
                    tv_port.insert("", tk.END, iid=f"P_{idx_r}", values=(
                        rinfo["port"], rinfo["status"], rinfo["speed"], rinfo["vlan"], rinfo["peer"]
                    ))

            def reset_action_buttons():
                if win.winfo_exists():
                    btn_login_sw.config(state="normal", text="🔑 ログイン")
                    btn_fetch_ports.config(state="normal", text="↻ ポート取得")
                    btn_cancel_sw.config(state="disabled")

            def cancel_fetch_switch():
                if not state["is_fetching"]:
                    return
                state["fetch_token"] += 1
                state["is_fetching"] = False
                reset_action_buttons()
                lbl_fetch_status.config(text="✕ 中断しました", fg="#F1C40F")
                write_log("[中断] 処理を中止しました。")

            def login_only_switch():
                """STEP 1 専用：ログイン成否だけを確認する。"""
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                if state["is_fetching"]:
                    return
                save_sw_auth_to_master()
                state["fetch_token"] += 1
                state["is_fetching"] = True
                my_token = state["fetch_token"]
                t0 = time.perf_counter()

                btn_login_sw.config(state="disabled", text="⏳ ログイン中...")
                btn_fetch_ports.config(state="disabled")
                btn_cancel_sw.config(state="normal")
                lbl_fetch_status.config(text=f"ログイン中 ({sw['ip']})...", fg="#EBCB8B")
                write_log(f"[{sw['ip']}] ({sw['label']}) ログイン確認開始...", sw_id=sw_id)

                def worker():
                    try:
                        with self._connect_node_with_fallback(sw, lambda m: self.root.after(0, lambda msg=m: write_log(msg, sw_id=sw_id))) as conn:
                            dt_sec = time.perf_counter() - t0
                            if state["fetch_token"] != my_token:
                                return
                            try:
                                conn.disconnect()
                            except Exception:
                                pass
                            def _ok():
                                state["is_fetching"] = False
                                reset_action_buttons()
                                if state["selected_sw_id"] == sw_id:
                                    lbl_fetch_status.config(text=f"✔ ログイン成功 ({dt_sec:.1f}秒)", fg="#69F0AE")
                                write_log(f"[{sw['ip']}] ✔ ログイン成功 ({dt_sec:.1f}秒)", sw_id=sw_id)
                            self.root.after(0, _ok)
                    except Exception as e:
                        if state["fetch_token"] != my_token:
                            return
                        def _ng(err_s=str(e)):
                            state["is_fetching"] = False
                            reset_action_buttons()
                            if state["selected_sw_id"] == sw_id:
                                lbl_fetch_status.config(text="✕ ログイン失敗", fg="#FF6B6B")
                            write_log(f"[{sw['ip']}] ✕ ログイン失敗: {err_s}", sw_id=sw_id)
                        self.root.after(0, _ng)

                threading.Thread(target=worker, daemon=True).start()

            def fetch_ports_from_switch():
                """STEP 2 専用：ポート一覧とVLANを取得する。"""
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                if state["is_fetching"]:
                    return

                save_sw_auth_to_master()
                state["fetch_token"] += 1
                state["is_fetching"] = True
                my_token = state["fetch_token"]
                t_start = time.perf_counter()

                btn_login_sw.config(state="disabled")
                btn_fetch_ports.config(state="disabled", text="⏳ 取得中...")
                btn_cancel_sw.config(state="normal")
                lbl_fetch_status.config(text="show port / show vlan 取得中...", fg="#88C0D0")
                write_log(f"[{sw['ip']}] show port / show vlan 取得開始...", sw_id=sw_id)

                def worker():
                    try:
                        with self._connect_node_with_fallback(sw, lambda m: self.root.after(0, lambda msg=m: write_log(msg, sw_id=sw_id))) as conn:
                            if state["fetch_token"] != my_token:
                                return
                            vkey = self._get_vendor_key(sw.get("device_type", ""))
                            if vkey not in ("alaxala", "apresia_light"):
                                try:
                                    conn.enable()
                                except Exception:
                                    pass
                            vspec = VENDOR_COMMAND_MATRIX[vkey]
                            if vspec["paging_off"]:
                                self._send_cmd_handle_paging(conn, vspec["paging_off"], max_wait=5.0)

                            if vkey == "cisco":
                                port_out = self._send_cmd_handle_paging(conn, "show interfaces status")
                                vlan_out = self._send_cmd_handle_paging(conn, "show vlan brief")
                                parsed = self._parse_cisco_ports_enriched(port_out, "", "", vlan_out)
                            elif vkey == "apresia_light":
                                port_out = self._send_cmd_handle_paging(conn, "show ports")
                                vlan_out = self._send_cmd_handle_paging(conn, "show vlan")
                                parsed = self._parse_apresia_light_ports(port_out, vlan_out)
                            elif vkey == "fortinet":
                                port_out = self._send_cmd_handle_paging(conn, "get system interface physical")
                                vlan_out = ""
                                parsed = self._parse_forti_ports_enriched(port_out, "")
                            else:
                                port_out = self._send_cmd_handle_paging(conn, "show port")
                                vlan_out = self._send_cmd_handle_paging(conn, "show vlan")
                                parsed = self._parse_alaxala_ports_enriched(port_out, "", "", vlan_out)

                            el = time.perf_counter() - t_start
                            if state["fetch_token"] != my_token:
                                return

                            def _done():
                                state["is_fetching"] = False
                                reset_action_buttons()
                                if not parsed:
                                    if state["selected_sw_id"] == sw_id:
                                        lbl_fetch_status.config(text="取得結果なし（ログ確認）", fg="#FF6B6B")
                                    write_log(f"[{sw['ip']}] ポート情報を取得できませんでした。", sw_id=sw_id)
                                    return
                                applied_rows, diffs = self._apply_ports_with_diff(
                                    sw_id, parsed, state, tv_port, lbl_fetch_status, write_log
                                )
                                if state["selected_sw_id"] == sw_id:
                                    show_ports_in_table(applied_rows)
                                    if diffs:
                                        lbl_fetch_status.config(text=f"{len(applied_rows)}ポート取得・{len(diffs)}件差異更新 ({el:.1f}秒)", fg="#F1C40F")
                                    else:
                                        lbl_fetch_status.config(text=f"{len(applied_rows)}ポート取得完了・差異なし ({el:.1f}秒)", fg="#69F0AE")
                                write_log(f"[{sw['ip']}] {len(applied_rows)}ポート取得完了 ({el:.1f}秒) / 差異: {len(diffs)}件", sw_id=sw_id)
                                for d_msg in diffs[:25]:
                                    write_log(f"  [差異変更] {d_msg}", sw_id=sw_id)
                                self._save_settings()
                            self.root.after(0, _done)
                    except Exception as e:
                        if state["fetch_token"] != my_token:
                            return
                        def _err(err_s=str(e)):
                            state["is_fetching"] = False
                            reset_action_buttons()
                            if state["selected_sw_id"] == sw_id:
                                lbl_fetch_status.config(text="取得失敗", fg="#FF6B6B")
                            write_log(f"[{sw['ip']}] 取得エラー: {err_s}", sw_id=sw_id)
                        self.root.after(0, _err)

                threading.Thread(target=worker, daemon=True).start()

            def open_arp_to_topology_dialog():
                """ARPテーブル＋MACアドレス学習表を突き合わせて、選択機器をトポロジーへ追加する。"""
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                save_sw_auth_to_master()
                vkey = self._get_vendor_key(sw.get("device_type", ""))
                write_log(f"[{sw['ip']}] ARP ＆ MAC学習表を取得して突き合わせ中...", sw_id=sw_id)

                def worker():
                    try:
                        with self._connect_node_with_fallback(sw, lambda m: self.root.after(0, lambda msg=m: write_log(msg, sw_id=sw_id))) as conn:
                            if vkey not in ("alaxala", "apresia_light"):
                                try:
                                    conn.enable()
                                except Exception:
                                    pass
                            vspec = VENDOR_COMMAND_MATRIX[vkey]
                            if vspec["paging_off"]:
                                self._send_cmd_handle_paging(conn, vspec["paging_off"], max_wait=5.0)

                            if vkey == "cisco":
                                arp_raw = self._send_cmd_handle_paging(conn, "show ip arp")
                                mac_raw = self._send_cmd_handle_paging(conn, "show mac address-table dynamic")
                            elif vkey == "apresia_light":
                                arp_raw = self._send_cmd_handle_paging(conn, "show arpentry")
                                mac_raw = self._send_cmd_handle_paging(conn, "show fdb")
                            elif vkey == "apresia":
                                arp_raw = self._send_cmd_handle_paging(conn, "show ip arp")
                                mac_raw = self._send_cmd_handle_paging(conn, "show fdb")
                            else:
                                arp_raw = self._send_cmd_handle_paging(conn, "show ip arp")
                                mac_raw = self._send_cmd_handle_paging(conn, "show mac-address")

                        arp_map = self._parse_arp(arp_raw)  # mac -> ip
                        mac_entries = self._parse_mac(mac_raw)  # (vlan, mac, port)
                        mac_to_ports = {}
                        mac_to_vlan = {}
                        for vl, mc, pt in mac_entries:
                            mac_to_ports.setdefault(mc, [])
                            if pt not in mac_to_ports[mc]:
                                mac_to_ports[mc].append(pt)
                            if vl and mc not in mac_to_vlan:
                                mac_to_vlan[mc] = vl

                        existing_ips = {n.get("ip", "").strip() for n in self.nodes.values() if n.get("ip")}
                        discovered = []
                        seen_ips = set()
                        for mc, ip_addr in arp_map.items():
                            if not ip_addr or ip_addr in seen_ips:
                                continue
                            seen_ips.add(ip_addr)
                            ports_str = ", ".join(mac_to_ports.get(mc, [])) or "MAC未学習(上流/L3側)"
                            is_gw = ip_addr.endswith(".1")
                            is_reg = ip_addr in existing_ips
                            host_dns = self._resolve_dns(ip_addr)
                            discovered.append({
                                "ip": ip_addr,
                                "mac": mc,
                                "port": ports_str,
                                "vlan": mac_to_vlan.get(mc, ""),
                                "dns": host_dns,
                                "is_gw": is_gw,
                                "is_reg": is_reg,
                                "checked": (not is_gw) and (not is_reg),
                            })
                        discovered.sort(key=lambda x: tuple(int(p) for p in x["ip"].split(".") if p.isdigit()))

                        def _show_dlg():
                            write_log(f"[{sw['ip']}] ARP {len(discovered)}件を解析完了", sw_id=sw_id)
                            dlg = tk.Toplevel(win)
                            dlg.title(f"ARP機器をトポロジーへ追加 - {sw['label']}")
                            dlg.geometry("860x480")
                            dlg.configure(bg="#111827")
                            self._bring_window_to_front(dlg, parent=win)

                            tk.Label(
                                dlg,
                                text=f"基準SW: {sw['label']} ({sw['ip']}) の配下へ追加する機器をチェックしてください（既定でゲートウェイ(.1)・登録済IPはOFF）。",
                                font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#111827"
                            ).pack(anchor="w", padx=12, pady=(10, 6))

                            cols_a = ("chk", "state", "ip", "mac", "port", "host")
                            tv_a = ttk.Treeview(dlg, columns=cols_a, show="headings", height=13)
                            for c_a, h_a, w_a in [
                                ("chk", "追加", 55), ("state", "判定", 105), ("ip", "IPアドレス", 130),
                                ("mac", "MACアドレス", 155), ("port", "学習ポート", 190), ("host", "ホスト名/DNS", 200)
                            ]:
                                tv_a.heading(c_a, text=h_a)
                                tv_a.column(c_a, width=w_a, anchor="center" if c_a in ("chk", "state") else "w")
                            tv_a.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)

                            def _render_a():
                                for it in tv_a.get_children():
                                    tv_a.delete(it)
                                for idx_i, item_d in enumerate(discovered):
                                    st_lbl = "登録済" if item_d["is_reg"] else ("GW(.1)" if item_d["is_gw"] else "新規")
                                    tv_a.insert("", tk.END, iid=str(idx_i), values=(
                                        "☑" if item_d["checked"] else "☐",
                                        st_lbl, item_d["ip"], item_d["mac"], item_d["port"], item_d["dns"] or "-"
                                    ))

                            def _on_clk_a(ev):
                                rid = tv_a.identify_row(ev.y)
                                if rid and rid.isdigit():
                                    i = int(rid)
                                    discovered[i]["checked"] = not discovered[i]["checked"]
                                    _render_a()

                            tv_a.bind("<Button-1>", _on_clk_a)
                            _render_a()

                            def _add_to_topo():
                                added_cnt = 0
                                a1 = self.infer_area_for_node(sw)
                                a2 = (sw.get("area2") or "").strip()
                                for item_d in discovered:
                                    if not item_d["checked"]:
                                        continue
                                    ip_v = item_d["ip"]
                                    nid_new = f"DEV_{ip_v}"
                                    if nid_new in self.nodes:
                                        continue
                                    vid, vname, vlbl = self.resolve_vlan_by_ip(ip_v)
                                    lbl_v = item_d["dns"] or ip_v
                                    self.nodes[nid_new] = {
                                        "id": nid_new, "label": lbl_v, "ip": ip_v,
                                        "dns": item_d["dns"], "mac": item_d["mac"],
                                        "port": item_d["port"], "vlan": vlbl,
                                        "role": "END_PC", "hidden": False,
                                        "username": "", "password": "", "device_type": "",
                                        "vlan_id": vid, "vlan_name": vname,
                                        "parent": sw_id, "area": a1, "area2": a2,
                                        "env_info": "", "memo": f"ARP発見 ({sw['label']})",
                                        "x": sw.get("x", 500.0) + 80.0,
                                        "y": sw.get("y", 300.0) + 80.0,
                                        "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0,
                                        "speed_mbps": 0.0, "history": []
                                    }
                                    added_cnt += 1
                                if added_cnt > 0:
                                    self._save_settings()
                                    self.auto_layout()
                                    write_log(f"[{sw['ip']}] {added_cnt} 台のARP機器をトポロジーへ追加しました。", sw_id=sw_id)
                                dlg.destroy()

                            bf_a = tk.Frame(dlg, bg="#111827", pady=8)
                            bf_a.pack(fill=tk.X, padx=12)
                            tk.Button(bf_a, text="✔ チェックした機器をトポロジーへ追加", command=_add_to_topo,
                                      bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT)
                            tk.Button(bf_a, text="閉じる", command=dlg.destroy,
                                      bg="#4B5262", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT)

                        self.root.after(0, _show_dlg)
                    except Exception as e:
                        self.root.after(0, lambda err_s=str(e): write_log(f"[{sw['ip']}] ARP取得エラー: {err_s}", sw_id=sw_id))

                threading.Thread(target=worker, daemon=True).start()

            tk.Button(p_top, text="↻ ポート取得", command=fetch_ports_from_switch,
                      bg="#2B7A8B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=8, pady=2).pack(side=tk.RIGHT)

            login_btn_row = tk.Frame(step1, bg="#1E293B")
            login_btn_row.pack(fill=tk.X, pady=(2, 0))
            btn_login_sw = tk.Button(
                login_btn_row, text="🔑 ログイン", command=login_only_switch,
                bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, pady=6, cursor="hand2"
            )
            btn_login_sw.pack(side=tk.LEFT, fill=tk.X, expand=True)
            btn_cancel_sw = tk.Button(
                login_btn_row, text="✕ 中断", command=cancel_fetch_switch,
                bg="#7E2222", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=6, state="disabled", cursor="hand2"
            )
            btn_cancel_sw.pack(side=tk.RIGHT, padx=(4, 0))
            btn_fetch_ports = tk.Button(
                login_btn_row, text="↻ ポート取得", command=fetch_ports_from_switch,
                bg="#2B7A8B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=6, cursor="hand2"
            )
            btn_fetch_ports.pack(side=tk.RIGHT, padx=(4, 0))

            def on_port_select(event):
                sel = tv_port.selection()
                if not sel:
                    return
                vals = tv_port.item(sel[0], "values")
                if vals:
                    ent_port.delete(0, tk.END)
                    ent_port.insert(0, vals[0])
                    update_summary()

            tv_port.bind("<<TreeviewSelect>>", on_port_select)
            ent_port.bind("<KeyRelease>", lambda e: update_summary())

            def open_vlan_modal_from_cmd():
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                target_port = ent_port.get().strip()
                self._open_vlan_action_window(
                    win, sw, target_port, save_sw_auth_to_master,
                    lambda m, tid=sw_id: self.root.after(0, lambda msg=m, sid=tid: write_log(msg, sw_id=sid))
                )

            def open_mac_editor_from_cmd():
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                cached = self.saved_arp_mac_cache.get(sw_id, {})
                recs = cached.get("records", []) if isinstance(cached, dict) else []
                if not recs:
                    messagebox.showinfo("MAC学習データなし", "このスイッチのMACアドレス学習表はまだ取得されていません。\n「MACアドレス学習表」または「全調査ログ一括取得」を実行してください。", parent=win)
                    return
                self._open_mac_learning_editor_dialog(
                    win, sw, recs,
                    lambda m, tid=sw_id: self.root.after(0, lambda msg=m, sid=tid: write_log(msg, sw_id=sid))
                )

            def exec_vendor_action(act_def):
                sw_id = state["selected_sw_id"]
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                save_sw_auth_to_master()
                target_port = ent_port.get().strip() or sw.get("port", "")

                if act_def.get("disruptive"):
                    if not messagebox.askyesno(
                        "通信遮断の注意",
                        "この操作を行うと接続されている通信が出来なくなる可能性がございます。それでも実施しますか？",
                        icon="warning",
                        parent=win
                    ):
                        write_log(f"[{sw['ip']}] 通信遮断の注意により操作をキャンセルしました。", sw_id=sw_id)
                        return

                export_save_path = ""
                if act_def.get("special") == "EXPORT_CONFIG":
                    safe_name = re.sub(r'[\\/:*?"<>|]', "_", sw["label"])
                    default_cfg = f"{safe_name}_config_{time.strftime('%Y%m%d_%H%M%S')}.txt"
                    export_save_path = filedialog.asksaveasfilename(
                        parent=win,
                        initialdir=self.log_dir,
                        initialfile=default_cfg,
                        defaultextension=".txt",
                        filetypes=[("Config Text", "*.txt *.cfg *.log"), ("All files", "*.*")],
                        title="コンフィグ出力ファイルの保存先を選択"
                    )
                    if not export_save_path:
                        return

                def worker():
                    vkey = self._get_vendor_key(sw.get("device_type", ""))
                    vspec = VENDOR_COMMAND_MATRIX[vkey]
                    ts_file = os.path.join(self.log_dir, f"{time.strftime('%Y%m%d_%H%M%S')}_{sw['label']}_{act_def['id']}.log")
                    captured = []

                    def out_both(text):
                        captured.append(text)
                        self.root.after(0, lambda t=text: write_log(t, sw_id=sw_id))

                    out_both(f"============================================================")
                    out_both(f"[{sw['ip']}] ({sw['label']}) {act_def['name']} 実行開始")
                    out_both(f"============================================================")
                    try:
                        with self._connect_node_with_fallback(sw, out_both) as conn:
                            if vkey not in ("alaxala", "apresia_light"):
                                try:
                                    conn.enable()
                                except Exception:
                                    pass
                            if vspec["paging_off"]:
                                self._send_cmd_handle_paging(conn, vspec["paging_off"], max_wait=5.0)

                            special = act_def.get("special", "")
                            if special == "EXPORT_CONFIG":
                                cfg_cmd = "show full-configuration" if vkey == "fortinet" else ("show config current_config" if vkey == "apresia_light" else "show running-config")
                                out_both(f">>> {cfg_cmd} を取得中...")
                                cfg_out = self._send_cmd_handle_paging(conn, cfg_cmd)
                                with open(export_save_path, mode="w", encoding="utf-8-sig") as cf:
                                    cf.write(cfg_out)
                                out_both(f"[コンフィグ出力完了] 保存先: {export_save_path} ({len(cfg_out.splitlines())}行)\n")
                                self.root.after(0, lambda p=export_save_path: messagebox.showinfo("コンフィグ出力完了", f"現行コンフィグを出力・保存しました:\n{p}", parent=win))
                            elif special == "TDR_ONE":
                                if vkey == "cisco":
                                    out_both(f"> test cable-diagnostics tdr interface {target_port}")
                                    out_both(conn.send_command_timing(f"test cable-diagnostics tdr interface {target_port}"))
                                    out_both("測定完了まで6秒待機中...")
                                    time.sleep(6)
                                    out_both(self._send_cmd_handle_paging(conn, f"show cable-diagnostics tdr interface {target_port}"))
                                else:
                                    out_both(self._send_cmd_handle_paging(conn, f"show port {target_port}"))
                                    out_both(self._send_cmd_handle_paging(conn, f"show port statistics {target_port}"))
                            elif special == "TDR_ALL":
                                for p_num in range(1, 25):
                                    p_if = f"gi 1/0/{p_num}"
                                    conn.send_command_timing(f"test cable-diagnostics tdr interface {p_if}")
                                out_both("全24ポート測定完了まで10秒待機中...")
                                time.sleep(10)
                                for p_num in range(1, 25):
                                    p_if = f"gi 1/0/{p_num}"
                                    out_both(f"--- {p_if} ---")
                                    out_both(self._send_cmd_handle_paging(conn, f"show cable-diagnostics tdr interface {p_if}"))
                            elif special == "BOUNCE":
                                out_both(conn.send_config_set([f"interface {target_port}", "shutdown", "no shutdown"]))
                            else:
                                joined_out = []
                                for c in act_def.get("cmds", []):
                                    out_both(f"\n>>> {c}")
                                    res_c = self._send_cmd_handle_paging(conn, c)
                                    out_both(res_c)
                                    joined_out.append(res_c)
                                    # 各コマンド結果ごとに 24ポート一覧（状態・帯域・VLAN情報）を即時反映
                                    step_merged = self._merge_cmd_output_into_ports(
                                        sw_id, vkey, res_c, state["sw_ports_cache"].get(sw_id)
                                    )
                                    if step_merged:
                                        applied_s, diffs_s = self._apply_ports_with_diff(
                                            sw_id, step_merged, state, tv_port, lbl_fetch_status, write_log
                                        )
                                        def _step_ui(p_rows=applied_s, d_list=diffs_s, tid=sw_id):
                                            if state["selected_sw_id"] == tid and tv_port.winfo_exists():
                                                show_ports_in_table(p_rows)
                                                if d_list:
                                                    lbl_fetch_status.config(text=f"{len(p_rows)}ポート即時反映・{len(d_list)}件差異更新", fg="#F1C40F")
                                                else:
                                                    lbl_fetch_status.config(text=f"{len(p_rows)}ポート即時反映済", fg="#69F0AE")
                                        self.root.after(0, _step_ui)
                                if act_def.get("id") == "env":
                                    env_sum = self.parse_env_summary("\n".join(joined_out))
                                    sw["env_info"] = f"{env_sum} ({time.strftime('%H:%M')})"
                                    self._save_settings()
                                    self.root.after(0, self.draw_view)

                            if vspec["paging_on"]:
                                self._send_cmd_handle_paging(conn, vspec["paging_on"], max_wait=5.0)

                        # コマンド出力全体からも24ポート一覧情報を抽出し、STEP 2 一覧とキャッシュへ反映
                        combined_cmd_out = "\n".join(captured)
                        merged_ports = self._merge_cmd_output_into_ports(
                            sw_id, vkey, combined_cmd_out, state["sw_ports_cache"].get(sw_id)
                        )
                        if merged_ports:
                            applied_m, diffs_m = self._apply_ports_with_diff(
                                sw_id, merged_ports, state, tv_port, lbl_fetch_status, write_log
                            )
                            def _apply_ports_ui(p_rows=applied_m, d_list=diffs_m, tid=sw_id):
                                if state["selected_sw_id"] == tid and tv_port.winfo_exists():
                                    show_ports_in_table(p_rows)
                                    if d_list:
                                        lbl_fetch_status.config(text=f"{len(p_rows)}ポート反映・{len(d_list)}件差異更新", fg="#F1C40F")
                                    else:
                                        lbl_fetch_status.config(text=f"{len(p_rows)}ポート反映済", fg="#69F0AE")
                            self.root.after(0, _apply_ports_ui)

                        if any(k in combined_cmd_out.lower() for k in ("mac-address", "show fdb", "ip arp", "arpentry")):
                            prev_c = self.saved_arp_mac_cache.get(sw_id, {})
                            prev_r = prev_c.get("records", []) if isinstance(prev_c, dict) else []
                            new_mac_r = self._build_mac_learning_records(sw, combined_cmd_out, combined_cmd_out)
                            if new_mac_r:
                                self._sync_arp_mac_and_prune_missing(sw, new_mac_r, lambda m, tid=sw_id: self.root.after(0, lambda msg=m, sid=tid: write_log(msg, sw_id=sid)))
                                if act_def.get("id") == "mac":
                                    self.root.after(0, lambda s_obj=sw, r_list=new_mac_r, tid=sw_id: self._open_mac_learning_editor_dialog(
                                        win, s_obj, r_list, lambda m, s_id=tid: self.root.after(0, lambda msg=m, x_id=s_id: write_log(msg, sw_id=x_id))
                                    ))

                        if special != "EXPORT_CONFIG":
                            with open(ts_file, mode="w", encoding="utf-8-sig") as lf_out:
                                lf_out.write("\n".join(captured))
                            self.root.after(0, lambda p=ts_file: write_log(f"[ログ自動保存完了] {p}\n", sw_id=sw_id))
                    except Exception as e:
                        self.root.after(0, lambda err=str(e): write_log(f"[{sw['ip']}] 実行エラー: {err}\n", sw_id=sw_id))

                threading.Thread(target=worker, daemon=True).start()

            def rebuild_vendor_buttons(vkey="alaxala"):
                for w in vendor_box.winfo_children():
                    w.destroy()
                vspec = VENDOR_COMMAND_MATRIX.get(vkey, VENDOR_COMMAND_MATRIX["alaxala"])
                tk.Label(vendor_box, text=f"対象メーカー: {vspec['label']}", font=("Yu Gothic UI", 8, "bold"), fg="#88C0D0", bg="#1E293B").grid(row=0, column=0, columnspan=8, sticky="w", padx=4, pady=(0, 3))
                for idx, act_def in enumerate(vspec["actions"]):
                    r = (idx // 8) + 1
                    c = idx % 8
                    if act_def.get("special") == "EXPORT_CONFIG":
                        bg_c = "#1F618D"
                    elif act_def.get("disruptive"):
                        bg_c = "#8E44AD"
                    elif act_def["id"] == "bundle":
                        bg_c = "#2E7D7B"
                    else:
                        bg_c = "#334155"
                    tk.Button(
                        vendor_box, text=act_def["name"], bg=bg_c, fg="white",
                        font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, width=17, pady=3,
                        command=lambda ad=act_def: exec_vendor_action(ad)
                    ).grid(row=r, column=c, padx=2, pady=2)
                extra_cmds = [
                    ("⚙ VLAN設定(A/T)", "#6C3483", open_vlan_modal_from_cmd),
                    ("📋 MAC学習表・編集", "#1F618D", open_mac_editor_from_cmd),
                    ("🗺 ARP機器をトポロジーへ追加", "#2E7D7B", open_arp_to_topology_dialog),
                ]
                for offset_i, (e_lbl, e_bg, e_cmd) in enumerate(extra_cmds):
                    idx_pos = len(vspec["actions"]) + offset_i
                    tk.Button(
                        vendor_box, text=e_lbl, bg=e_bg, fg="white",
                        font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, width=18, pady=3,
                        command=e_cmd
                    ).grid(row=(idx_pos // 8) + 1, column=idx_pos % 8, padx=2, pady=2)

            log_box.pack(fill=tk.BOTH, expand=True, pady=(3, 0))

            sorted_switches = sorted(
                synced_switches,
                key=lambda s: (
                    self.infer_area_for_node(s) or "zzz",
                    0 if s.get("role") == "L3_SW" else 1,
                    s.get("label", "").lower()
                )
            )
            for sw in sorted_switches:
                r_short = "L3-SW" if sw.get("role") == "L3_SW" else "L2-SW"
                a1_disp = self.infer_area_for_node(sw) or "-"
                tv_sw.insert("", tk.END, iid=sw["id"], values=(a1_disp, r_short, sw["label"], sw["ip"]))

            def load_sw_into_steps(sw_id):
                state["selected_sw_id"] = sw_id
                sw = self.nodes.get(sw_id)
                if not sw:
                    return
                ent_uid.delete(0, tk.END)
                ent_uid.insert(0, sw.get("username", "MMPSDAdm"))
                ent_pwd.delete(0, tk.END)
                ent_pwd.insert(0, sw.get("password", ""))
                dtype = self._format_device_type_label(sw.get("device_type") or self.infer_default_device_type(sw.get("label", ""), sw.get("memo", "")))
                cb_dtype.set(dtype)

                def_p = "GigabitEthernet1/0/24" if "cisco" in dtype else "gigabitethernet 1/0/13"
                cur_p = sw.get("port", "")
                ent_port.delete(0, tk.END)
                ent_port.insert(0, cur_p if (cur_p and cur_p not in ("UPLINK", "LOCAL")) else def_p)



                rebuild_vendor_buttons(self._get_vendor_key(dtype))
                if sw_id in state["sw_ports_cache"]:
                    show_ports_in_table(state["sw_ports_cache"][sw_id])
                    lbl_fetch_status.config(text=f"保存データ表示中 ({len(state['sw_ports_cache'][sw_id])}ポート)", fg="#88C0D0")
                else:
                    show_ports_in_table(self._build_default_24_ports(dtype))
                    lbl_fetch_status.config(text="未取得（「ポート取得」を押してください）", fg="#EBCB8B")

                render_log_for_sw(sw_id)
                update_summary()

            def on_sw_select(event):
                sel = tv_sw.selection()
                if sel and sel[0] != state["selected_sw_id"]:
                    load_sw_into_steps(sel[0])

            tv_sw.selection_set(state["selected_sw_id"])
            load_sw_into_steps(state["selected_sw_id"])
            tv_sw.bind("<<TreeviewSelect>>", on_sw_select)

            # --- タブ2: Tera Term同化リアルタイム対話ターミナル ---
            term_ctrl = tk.Frame(tab_term, bg="#1E293B", pady=6, padx=8)
            term_ctrl.pack(fill=tk.X)

            tk.Label(term_ctrl, text="接続種別:", fg="white", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT)
            proto_var = tk.StringVar(value="STEP1選択SW(SSH/Telnet)")
            proto_cb = ttk.Combobox(term_ctrl, textvariable=proto_var, values=["STEP1選択SW(SSH/Telnet)", "シリアル(COMポート直結)"], width=22, state="readonly")
            proto_cb.pack(side=tk.LEFT, padx=4)

            com_ports = [p.device for p in serial.tools.list_ports.comports()] if HAS_SERIAL else ["COM1", "COM3", "COM4"]
            if not com_ports:
                com_ports = ["COM1", "COM3", "COM4"]
            tk.Label(term_ctrl, text="COM:", fg="white", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT, padx=(6, 2))
            com_cb = ttk.Combobox(term_ctrl, values=com_ports, width=7)
            com_cb.set(com_ports[0])
            com_cb.pack(side=tk.LEFT)

            baud_cb = ttk.Combobox(term_ctrl, values=["9600", "19200", "38400", "115200"], width=7)
            baud_cb.set("9600")
            baud_cb.pack(side=tk.LEFT, padx=3)

            term_out = scrolledtext.ScrolledText(tab_term, font=("Consolas", 9), bg="#0D0F12", fg="#69F0AE", insertbackground="white")
            term_out.pack(fill=tk.BOTH, expand=True, pady=4)

            term_state = {"conn": None, "serial": None, "reading": False}

            def term_append(txt):
                if term_out.winfo_exists():
                    term_out.insert(tk.END, txt)
                    term_out.see(tk.END)

            def term_connect():
                term_disconnect()
                mode = proto_var.get()
                if "シリアル" in mode:
                    if not HAS_SERIAL:
                        messagebox.showwarning("シリアル未対応", "pyserial が未インストールです (pip install pyserial)。", parent=win)
                        return
                    try:
                        ser = serial.Serial(com_cb.get().strip(), int(baud_cb.get()), timeout=0.2)
                        term_state["serial"] = ser
                        term_state["reading"] = True
                        term_append(f"\n[Serial Connected: {ser.port} @ {ser.baudrate}bps]\n")
                        ser.write(b"\r\n")

                        def ser_reader():
                            while term_state["reading"] and term_state["serial"]:
                                try:
                                    data = term_state["serial"].read(1024)
                                    if data:
                                        text_chunk = data.decode("utf-8", errors="replace")
                                        self.root.after(0, lambda t=text_chunk: term_append(t))
                                except Exception:
                                    break
                        threading.Thread(target=ser_reader, daemon=True).start()
                    except Exception as e:
                        messagebox.showerror("COM接続エラー", str(e), parent=win)
                else:
                    sw = self.nodes.get(state["selected_sw_id"])
                    if not sw:
                        return
                    save_sw_auth_to_master()
                    term_out.delete("1.0", tk.END)
                    term_append(f"[Connecting to {sw['label']} ({sw['ip']}) ...]\n")

                    def net_conn_worker():
                        try:
                            c = self._connect_node_with_fallback(sw, lambda m: self.root.after(0, lambda: term_append(m + "\n")))
                            try:
                                c.enable()
                            except Exception:
                                pass
                            term_state["conn"] = c
                            term_state["reading"] = True
                            prompt = c.find_prompt()
                            self.root.after(0, lambda: term_append(f"[Connected! Prompt: {prompt}]\n{prompt} "))

                            def net_reader():
                                while term_state["reading"] and term_state["conn"]:
                                    try:
                                        if term_state["conn"].remote_conn and term_state["conn"].remote_conn.recv_ready():
                                            raw = term_state["conn"].read_channel()
                                            if raw:
                                                self.root.after(0, lambda t=raw: term_append(t))
                                    except Exception:
                                        break
                                    time.sleep(0.05)
                            threading.Thread(target=net_reader, daemon=True).start()
                        except Exception as e:
                            self.root.after(0, lambda: term_append(f"[Connection Failed: {e}]\n"))
                    threading.Thread(target=net_conn_worker, daemon=True).start()

            def term_disconnect():
                term_state["reading"] = False
                if term_state["serial"]:
                    try:
                        term_state["serial"].close()
                    except Exception:
                        pass
                    term_state["serial"] = None
                if term_state["conn"]:
                    try:
                        term_state["conn"].disconnect()
                    except Exception:
                        pass
                    term_state["conn"] = None
                term_append("\n[Disconnected]\n")

            def term_send_space():
                if term_state["serial"]:
                    term_state["serial"].write(b" ")
                elif term_state["conn"]:
                    term_state["conn"].write_channel(" ")

            def save_term_log():
                p = os.path.join(self.log_dir, f"terminal_{time.strftime('%Y%m%d_%H%M%S')}.log")
                with open(p, mode="w", encoding="utf-8-sig") as f:
                    f.write(term_out.get("1.0", tk.END))
                messagebox.showinfo("ログ保存", f"ターミナル画面のログを保存しました:\n{p}", parent=win)

            tk.Button(term_ctrl, text="🔌 接続", command=term_connect, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3).pack(side=tk.LEFT, padx=4)
            tk.Button(term_ctrl, text="切断", command=term_disconnect, bg="#7E2222", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=2)
            tk.Button(term_ctrl, text="Space (続き送り)", command=term_send_space, bg="#4B5262", fg="white", font=("Yu Gothic UI", 8), relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=4)
            tk.Button(term_ctrl, text="💾 画面ログ保存", command=save_term_log, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3).pack(side=tk.RIGHT, padx=4)

            cmd_bar = tk.Frame(tab_term, bg="#1E293B", pady=5, padx=8)
            cmd_bar.pack(fill=tk.X)
            tk.Label(cmd_bar, text="コマンド送信:", fg="#EBCB8B", bg="#1E293B", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT)
            cmd_ent = tk.Entry(cmd_bar, font=("Consolas", 10), bg="#090D16", fg="white", insertbackground="white")
            cmd_ent.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6, ipady=3)

            def send_term_cmd(event=None):
                cmd_str = cmd_ent.get()
                cmd_ent.delete(0, tk.END)
                if term_state["serial"]:
                    term_state["serial"].write((cmd_str + "\r\n").encode("utf-8"))
                elif term_state["conn"]:
                    term_state["conn"].write_channel(cmd_str + "\n")
                else:
                    term_append("[未接続です。先に「接続」ボタンを押してください]\n")

            cmd_ent.bind("<Return>", send_term_cmd)
            term_out.bind("<Button-3>", lambda e: cmd_ent.insert(tk.END, self.root.clipboard_get()))
            tk.Button(cmd_bar, text="送信 (Enter)", command=send_term_cmd, bg="#D97B29", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=12, pady=3).pack(side=tk.LEFT)

            # --- タブ3: 死活監視ログ確認 ---
            mon_bar = tk.Frame(tab_mon_log, bg="#1E293B", pady=5, padx=8)
            mon_bar.pack(fill=tk.X)
            mon_txt = scrolledtext.ScrolledText(tab_mon_log, font=("Consolas", 9), bg="#090D16", fg="#A3BE8C")
            mon_txt.pack(fill=tk.BOTH, expand=True)

            def reload_ping_logs():
                mon_txt.delete("1.0", tk.END)
                today_file = os.path.join(self.log_dir, f"ping_log_{time.strftime('%Y-%m-%d')}.csv")
                if os.path.exists(today_file):
                    with open(today_file, encoding="utf-8-sig") as f:
                        mon_txt.insert(tk.END, f.read())
                else:
                    mon_txt.insert(tk.END, "本日の死活監視ログはまだありません。")

            tk.Button(mon_bar, text="↻ 最新ログ再読込", command=reload_ping_logs, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=3).pack(side=tk.LEFT)
            reload_ping_logs()

        self._open_singleton_window("PORT_MANAGER", build)

    # =========================================================================
    # 実機ポート・show vlan・帯域・接続先IP/DNSパーサー（全24ポート展開保証）
    # =========================================================================
    def _expand_port_ranges(self, port_spec_str):
        """
        アラクサラの '1/0/9-12,14-23' や '1/0/1-8,24-25' を全ポート番号リストへ展開する。
        """
        expanded = []
        tokens = [t.strip() for t in port_spec_str.split(",") if t.strip()]
        cur_prefix = ""
        for tok in tokens:
            m_full_range = re.match(r"^(\d+/\d+/)(\d+)-(\d+)$", tok)
            if m_full_range:
                cur_prefix = m_full_range.group(1)
                s_num, e_num = int(m_full_range.group(2)), int(m_full_range.group(3))
                for n in range(s_num, e_num + 1):
                    expanded.append(f"{cur_prefix}{n}")
                continue

            m_full_single = re.match(r"^(\d+/\d+/)(\d+)$", tok)
            if m_full_single:
                cur_prefix = m_full_single.group(1)
                expanded.append(tok)
                continue

            m_short_range = re.match(r"^(\d+)-(\d+)$", tok)
            if m_short_range and cur_prefix:
                s_num, e_num = int(m_short_range.group(1)), int(m_short_range.group(2))
                for n in range(s_num, e_num + 1):
                    expanded.append(f"{cur_prefix}{n}")
                continue

            m_short_single = re.match(r"^(\d+)$", tok)
            if m_short_single and cur_prefix:
                expanded.append(f"{cur_prefix}{m_short_single.group(1)}")
        return expanded

    def _parse_alaxala_show_vlan(self, vlan_text):
        """
        アラクサラ実機の show vlan 出力:
          VLAN ID:502   Type:Protocol/Port based   Status:Up
            Name:VLAN0502
            Untagged(14) :1/0/9-12,14-23
            Tagged(10)   :1/0/1-8,24-25
        を解析し、ポート番号('1/0/13') -> '[Access] 502 (VLAN0502)' or '[TRUNK] 503 + Tag(...)' を返す。
        """
        port_vlans = {}
        cur_vid = ""
        cur_vname = ""
        for line in vlan_text.splitlines():
            m_id = re.search(r"VLAN\s*ID\s*[:=]\s*(\d+)", line, re.IGNORECASE)
            if m_id:
                cur_vid = m_id.group(1)
                cur_vname = ""
                continue
            m_nm = re.search(r"\bName\s*[:=]\s*(\S+)", line, re.IGNORECASE)
            if m_nm and cur_vid:
                cur_vname = m_nm.group(1)
                continue
            # Untagged(14) :1/0/9-12,14-23 や Untagged : 1/0/9-12 に対応
            m_ports = re.search(r"(Untagged|Tagged)(?:\(\d+\))?\s*[:=]\s*(.+)", line, re.IGNORECASE)
            if m_ports and cur_vid:
                tag_mode = m_ports.group(1).capitalize()
                plist = self._expand_port_ranges(m_ports.group(2))
                for p in plist:
                    port_vlans.setdefault(p, []).append((cur_vid, cur_vname, tag_mode))

        result_map = {}
        for p, vlist in port_vlans.items():
            untagged_vids = [x for x in vlist if x[2] == "Untagged"]
            tagged_vids = [x for x in vlist if x[2] == "Tagged"]
            if tagged_vids or len(vlist) >= 2:
                native_str = f"Native:{untagged_vids[0][0]} " if untagged_vids else ""
                tag_list = ",".join(dict.fromkeys(x[0] for x in tagged_vids))
                result_map[p] = f"[TRUNK] {native_str}Tag:{tag_list}"
            else:
                vid, vname, _ = vlist[0]
                vname_disp = f" ({vname})" if (vname and vname.upper() != f"VLAN{int(vid):04d}") else ""
                result_map[p] = f"[Access] {vid}{vname_disp}"
        return result_map

    def _build_port_peer_lookup(self, mac_out, arp_out):
        arp_map = self._parse_arp(arp_out)
        known_mac_info = {}
        for n in self.nodes.values():
            m_norm = self._normalize_mac(n.get("mac", ""))
            if len(m_norm) == 17:
                known_mac_info[m_norm] = (n.get("ip", ""), n.get("dns") or n.get("label", ""))

        port_macs = self._parse_mac(mac_out)
        by_port_norm = {}
        for vlan, mac_norm, raw_port in port_macs:
            p_key = re.sub(r"[^0-9/]", "", raw_port)
            if p_key:
                by_port_norm.setdefault(p_key, []).append((vlan, mac_norm))

        ips_to_resolve = set()
        for p_key, entries in by_port_norm.items():
            uniq = list(dict.fromkeys(m for _, m in entries))
            if len(uniq) >= 4:
                continue
            for m in uniq:
                ip_addr = arp_map.get(m, "")
                if ip_addr and m not in known_mac_info:
                    ips_to_resolve.add(ip_addr)

        dns_cache = {}
        if ips_to_resolve:
            ex = concurrent.futures.ThreadPoolExecutor(max_workers=min(12, len(ips_to_resolve)))
            try:
                futs = {ex.submit(self._resolve_dns, ip): ip for ip in ips_to_resolve}
                done, _ = concurrent.futures.wait(futs.keys(), timeout=1.2)
                for fut in done:
                    ip_val = futs[fut]
                    try:
                        dns_cache[ip_val] = fut.result()
                    except Exception:
                        dns_cache[ip_val] = ""
            finally:
                ex.shutdown(wait=False)

        peer_summary = {}
        for p_key, entries in by_port_norm.items():
            uniq_macs = []
            seen = set()
            for v, m in entries:
                if m not in seen:
                    seen.add(m)
                    uniq_macs.append((v, m))

            if len(uniq_macs) >= 4:
                peer_summary[p_key] = f"[上位/複数機器 {len(uniq_macs)}台]"
                continue

            labels = []
            for v, m in uniq_macs:
                ip_addr = arp_map.get(m, "")
                dns_name = ""
                if not ip_addr and m in known_mac_info:
                    ip_addr, dns_name = known_mac_info[m]
                if ip_addr and not dns_name:
                    dns_name = dns_cache.get(ip_addr, "")

                if ip_addr and dns_name and dns_name != ip_addr:
                    labels.append(f"{ip_addr} ({dns_name})")
                elif ip_addr:
                    labels.append(f"{ip_addr} [{m[-5:]}]")
                else:
                    labels.append(f"MAC:{m}")
            peer_summary[p_key] = " / ".join(labels)

        return peer_summary

    def _parse_cisco_ports_enriched(self, port_text, mac_text, arp_text, vlan_text=""):
        peer_map = self._build_port_peer_lookup(mac_text, arp_text)
        vlan_names = {}
        for line in vlan_text.splitlines():
            mv = re.match(r"^(\d{1,4})\s+(\S+)\s+active", line.strip())
            if mv:
                vlan_names[mv.group(1)] = mv.group(2)

        rows = []
        for line in port_text.splitlines():
            m = re.match(r"^((?:Gi|Fa|Te|Twe|Eth)\S+)\s+(.*?)\s+(connected|notconnect|disabled|err-disabled)\s+(\S+)\s+(\S+)\s+(\S+)", line.strip(), re.IGNORECASE)
            if m:
                p_short, desc, st, vlan, duplex, speed = m.group(1), m.group(2).strip(), m.group(3), m.group(4), m.group(5), m.group(6)
                full_p = p_short.replace("Gi", "GigabitEthernet").replace("Te", "TenGigabitEthernet").replace("Fa", "FastEthernet")
                spd_clean = speed.replace("a-", "")
                spd_disp = f"{spd_clean}M" if spd_clean.isdigit() else spd_clean
                p_key = re.sub(r"[^0-9/]", "", p_short)
                vname = vlan_names.get(vlan, "")
                if vlan == "trunk":
                    vlan_disp = "[TRUNK]"
                else:
                    vlan_disp = f"[Access] {vlan}" + (f" ({vname})" if vname else "")
                peer_txt = "[TRUNK(保護)]" if vlan == "trunk" else peer_map.get(p_key, desc or "-")
                rows.append({
                    "port": full_p,
                    "status": "UP" if st == "connected" else st,
                    "speed": spd_disp,
                    "vlan": vlan_disp,
                    "peer": peer_txt
                })
        return rows

    def _parse_alaxala_ports_enriched(self, port_text, mac_text, arp_text, vlan_text=""):
        peer_map = self._build_port_peer_lookup(mac_text, arp_text)
        port_vlan_map = self._parse_alaxala_show_vlan(vlan_text)

        port_stat_map = {}
        for line in (port_text or "").splitlines():
            m = re.match(r"^\s*(\d+/\d+/\d+)\s+\S+\s+(.*)", line)
            if m:
                p_num, rest = m.group(1), m.group(2).strip()
                tokens = rest.split()
                # Alaxala show port 形式: <ifname> <status(up/down/dis)> <speed(100BASE-TX/1000BASE-T/-)> <duplex> ...
                st_raw = tokens[1] if len(tokens) >= 2 else ""
                spd_raw = tokens[2] if len(tokens) >= 3 else ""
                st_low = st_raw.lower()
                if st_low in ("up", "active", "linkup"):
                    st_disp = "UP"
                elif st_low in ("down", "linkdown", "inactive"):
                    st_disp = "down"
                elif st_low in ("dis", "disabled", "admin-down"):
                    st_disp = "disabled"
                else:
                    st_disp = st_raw or "-"

                if not spd_raw or spd_raw == "-":
                    m_spd = re.search(r"(\d+BASE-[A-Z0-9-]+|\d+\s*[GM]bps|\d{2,5}M|\d+G)", rest, re.IGNORECASE)
                    spd_disp = m_spd.group(1).replace(" ", "") if m_spd else "-"
                else:
                    spd_disp = spd_raw

                port_stat_map[p_num] = (st_disp, spd_disp)

        # 最低でも 1/0/1 〜 1/0/24 の24ポートを必ず生成し、25番以降（SFP等）があれば追加表示
        all_p_nums = set(f"1/0/{i}" for i in range(1, 25))
        all_p_nums.update(port_stat_map.keys())
        all_p_nums.update(port_vlan_map.keys())

        def port_sort_key(p_str):
            parts = [int(x) for x in p_str.split("/") if x.isdigit()]
            return tuple(parts)

        rows = []
        for p_num in sorted(all_p_nums, key=port_sort_key):
            st_disp, spd_disp = port_stat_map.get(p_num, ("-", "-"))
            vlan_disp = port_vlan_map.get(p_num, "未所属 / Default")
            peer_txt = "[TRUNK(保護)]" if "[TRUNK]" in vlan_disp else peer_map.get(p_num, "-")
            rows.append({
                "port": f"gigabitethernet {p_num}",
                "status": st_disp,
                "speed": spd_disp,
                "vlan": vlan_disp,
                "peer": peer_txt
            })
        return rows

    def _parse_apresia_light_ports(self, port_text, vlan_text=""):
        """
        ApresiaLightFM (APLFM108GTSS 等 / D-Link系CLI) の show ports / show vlan 出力を解析する。
        """
        port_vlan_map = {}
        cur_vid = ""
        cur_vname = ""
        for line in (vlan_text or "").splitlines():
            m_vid = re.search(r"VID\s*[:=]\s*(\d+)", line, re.IGNORECASE)
            if m_vid:
                cur_vid = m_vid.group(1)
                m_nm = re.search(r"VLAN\s*Name\s*[:=]\s*(\S+)", line, re.IGNORECASE)
                cur_vname = m_nm.group(1) if m_nm else ""
                continue
            m_ut = re.search(r"(?:Untagged|Current\s+Untagged)\s*ports\s*[:=]\s*(.+)", line, re.IGNORECASE)
            m_tg = re.search(r"(?:Tagged|Current\s+Tagged)\s*ports\s*[:=]\s*(.+)", line, re.IGNORECASE)
            for m_p, mode in ((m_ut, "Untagged"), (m_tg, "Tagged")):
                if m_p and cur_vid:
                    raw_spec = m_p.group(1).strip()
                    for tok in re.split(r"[,\s]+", raw_spec):
                        m_rng = re.match(r"^(\d+)-(\d+)$", tok)
                        if m_rng:
                            for n in range(int(m_rng.group(1)), int(m_rng.group(2)) + 1):
                                port_vlan_map.setdefault(str(n), []).append((cur_vid, cur_vname, mode))
                        elif tok.isdigit():
                            port_vlan_map.setdefault(tok, []).append((cur_vid, cur_vname, mode))

        vlan_disp_map = {}
        for p, vlist in port_vlan_map.items():
            ut = [x for x in vlist if x[2] == "Untagged"]
            tg = [x for x in vlist if x[2] == "Tagged"]
            if tg or len(vlist) >= 2:
                nat = f"Native:{ut[0][0]} " if ut else ""
                tgs = ",".join(dict.fromkeys(x[0] for x in tg))
                vlan_disp_map[p] = f"[TRUNK] {nat}Tag:{tgs}"
            elif vlist:
                vid, vnm, _ = vlist[0]
                vlan_disp_map[p] = f"[Access] {vid}" + (f" ({vnm})" if vnm else "")

        rows = []
        seen_ports = set()
        for line in (port_text or "").splitlines():
            # 例: "1    Enabled  Auto/Disabled   Link Down ..." or "1    Enabled  Auto   1000M/Full/None ..."
            m = re.match(r"^\s*(\d{1,2})\s+(Enabled|Disabled)\s+(.*)", line, re.IGNORECASE)
            if m:
                p_num, adm, rest = m.group(1), m.group(2), m.group(3)
                if p_num in seen_ports:
                    continue
                seen_ports.add(p_num)
                low = rest.lower()
                if "link down" in low or adm.lower() == "disabled":
                    st_disp = "down"
                    spd_disp = "-"
                else:
                    m_spd = re.search(r"(\d+\s*[GM]bps|\d{2,5}M|\d+G)", rest, re.IGNORECASE)
                    if m_spd:
                        st_disp = "UP"
                        spd_disp = m_spd.group(1).replace(" ", "")
                    else:
                        st_disp = "UP" if "up" in low or "full" in low or "half" in low else "-"
                        spd_disp = "-"
                rows.append({
                    "port": f"Port {p_num}",
                    "status": st_disp,
                    "speed": spd_disp,
                    "vlan": vlan_disp_map.get(p_num, "-"),
                    "peer": "-"
                })
        return rows

    def _parse_forti_ports_enriched(self, port_text, arp_text):
        rows = []
        cur_if = ""
        cur_st = "down"
        cur_spd = "-"
        for line in port_text.splitlines():
            m_name = re.match(r"^\s*==\s*\[(\S+)\]", line)
            if m_name:
                if cur_if:
                    rows.append({"port": cur_if, "status": cur_st, "speed": cur_spd, "vlan": "-", "peer": "-"})
                cur_if = m_name.group(1)
                cur_st = "down"
                cur_spd = "-"
            elif "status:" in line:
                cur_st = "UP" if "up" in line.lower() else "down"
            elif "speed:" in line:
                m_s = re.search(r"speed:\s*(\d+\s*\S+)", line, re.IGNORECASE)
                if m_s:
                    cur_spd = m_s.group(1)
        if cur_if:
            rows.append({"port": cur_if, "status": cur_st, "speed": cur_spd, "vlan": "-", "peer": "-"})
        return rows

    def _merge_cmd_output_into_ports(self, sw_id, vkey, raw_text, existing_rows=None):
        """
        保守コマンドボタンで取得したテキストからポート状態・帯域・VLAN・MAC/ARP情報を抽出し、
        24ポート一覧データへマージして返す。
        """
        if not raw_text or not raw_text.strip():
            return existing_rows

        sw = self.nodes.get(sw_id, {})
        base_rows = [dict(r) for r in (existing_rows or self._build_default_24_ports(sw.get("device_type", "")))]

        def _norm_p(p_str):
            s = str(p_str or "").lower()
            s = re.sub(r"^(?:gigabitethernet|tengigabitethernet|fastethernet|geth|tengeth|gi|te|fa|port)\s*", "", s, flags=re.IGNORECASE)
            return re.sub(r"[^0-9/]", "", s).strip()

        by_key = {}
        for row in base_rows:
            k = _norm_p(row.get("port", ""))
            if k:
                by_key[k] = row

        # 1) ポート状態・帯域の更新
        has_port_status = False
        if vkey == "cisco":
            parsed_c = self._parse_cisco_ports_enriched(raw_text, raw_text, raw_text, raw_text)
            if parsed_c:
                has_port_status = True
                for pr in parsed_c:
                    k = _norm_p(pr["port"])
                    if k in by_key:
                        by_key[k]["status"] = pr["status"]
                        by_key[k]["speed"] = pr["speed"]
                        if pr["vlan"] and pr["vlan"] != "[Access] -":
                            by_key[k]["vlan"] = pr["vlan"]
                        if pr["peer"] and pr["peer"] != "-":
                            by_key[k]["peer"] = pr["peer"]
        elif vkey == "apresia_light":
            parsed_al = self._parse_apresia_light_ports(raw_text, raw_text)
            if parsed_al:
                has_port_status = True
                for pr in parsed_al:
                    k = _norm_p(pr["port"])
                    if k in by_key:
                        by_key[k]["status"] = pr["status"]
                        by_key[k]["speed"] = pr["speed"]
                        if pr["vlan"] and pr["vlan"] != "-":
                            by_key[k]["vlan"] = pr["vlan"]
        elif vkey == "fortinet":
            parsed_f = self._parse_forti_ports_enriched(raw_text, raw_text)
            if parsed_f:
                has_port_status = True
                for pr in parsed_f:
                    k = _norm_p(pr["port"])
                    if k in by_key:
                        by_key[k]["status"] = pr["status"]
                        by_key[k]["speed"] = pr["speed"]
        else:
            # Alaxala / 汎用 show port 形式（例: "1/0/23 geth1/0/23 up 100BASE-TX full(auto) on 1522 -/-"）
            for line in raw_text.splitlines():
                m = re.match(r"^\s*(\d+/\d+/\d+)\s+\S+\s+(.*)", line)
                if m:
                    p_num, rest = m.group(1), m.group(2).strip()
                    tokens = rest.split()
                    st_raw = tokens[1].lower() if len(tokens) >= 2 else ""
                    spd_raw = tokens[2] if len(tokens) >= 3 else "-"
                    if st_raw in ("up", "active", "linkup"):
                        st_disp = "UP"
                    elif st_raw in ("down", "linkdown", "inactive"):
                        st_disp = "down"
                    elif st_raw in ("dis", "disabled", "admin-down"):
                        st_disp = "disabled"
                    else:
                        st_disp = st_raw or "-"
                    if not spd_raw or spd_raw == "-":
                        m_spd = re.search(r"(\d+BASE-[A-Z0-9-]+|\d+\s*[GM]bps|\d{2,5}M|\d+G)", rest, re.IGNORECASE)
                        spd_disp = m_spd.group(1).replace(" ", "") if m_spd else "-"
                    else:
                        spd_disp = spd_raw
                    if p_num in by_key:
                        has_port_status = True
                        by_key[p_num]["status"] = st_disp
                        by_key[p_num]["speed"] = spd_disp

        # 2) VLAN構成の更新（show vlan 出力が含まれる場合）
        vlan_map = self._parse_alaxala_show_vlan(raw_text)
        has_vlan = False
        if vlan_map:
            has_vlan = True
            for p_num, v_disp in vlan_map.items():
                if p_num in by_key:
                    by_key[p_num]["vlan"] = v_disp

        # 3) MAC / ARP 接続先情報の更新
        peer_map = self._build_port_peer_lookup(raw_text, raw_text)
        has_peer = False
        if peer_map:
            for p_num, p_info in peer_map.items():
                if p_num in by_key and p_info and p_info != "-":
                    has_peer = True
                    if "[TRUNK]" not in by_key[p_num].get("vlan", ""):
                        by_key[p_num]["peer"] = p_info

        if not (has_port_status or has_vlan or has_peer):
            return existing_rows
        return base_rows

    # =========================================================================
    # Excel / CSV パーサー
    # =========================================================================
    def _parse_excel_inventory(self, xlsx_path, parent_win=None):
        if not HAS_OPENPYXL:
            messagebox.showerror("ライブラリ不足", "Excel読込用の openpyxl が未インストールです。\npip install openpyxl を実行してください。", parent=parent_win)
            return []

        pw_table = {
            "1": ("MMPSDAdm", "PSD2024o502"),
            "2": ("adpro", "6FZKDjfL"),
            "3": ("admin", "PSD2024o502"),
            "4": ("admin", "C!scoAdm!nP@ssword"),
        }
        results = []
        try:
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            sheet_name = "機器一覧" if "機器一覧" in wb.sheetnames else wb.sheetnames[0]
            ws = wb[sheet_name]

            header_row = None
            col_map = {}
            for r in range(1, min(15, ws.max_row + 1)):
                row_vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                if "ホスト名" in row_vals and "管理IPアドレス" in row_vals:
                    header_row = r
                    for c_idx, val in enumerate(row_vals, 1):
                        if val and val not in col_map:
                            col_map[val] = c_idx
                    break

            if not header_row:
                return []

            for r in range(header_row + 1, ws.max_row + 1):
                def cell_str(col_name):
                    c = col_map.get(col_name)
                    if not c:
                        return ""
                    v = ws.cell(r, c).value
                    return str(v).strip() if v is not None else ""

                ip = cell_str("管理IPアドレス")
                host = cell_str("ホスト名")
                maker = cell_str("機器タイプ").lower()
                if not ip or not re.match(r"^\d+\.\d+\.\d+\.\d+$", ip):
                    continue

                maker_raw = cell_str("機器タイプ")
                model_raw = cell_str("機器型式") or cell_str("機器形式")
                proto_raw = cell_str("telnet/ssh") or cell_str("telnet or SSH") or cell_str("remote")
                pw_pat = cell_str("PW_Pattern").replace(".0", "")

                uid = cell_str("ID") or cell_str("ID：") or cell_str("ID:") or cell_str("ID ：")
                pwd = cell_str("Pass") or cell_str("PASS") or cell_str("Pass:") or cell_str("PASS:")
                if (not uid or not pwd or uid == "不明") and pw_pat in pw_table:
                    uid, pwd = pw_table[pw_pat]

                dtype = self._resolve_device_type_from_excel_cols(maker_raw, model_raw, proto_raw)
                if "cisco" in dtype:
                    def_intf = "GigabitEthernet1/0/24"
                elif "forti" in dtype:
                    def_intf = "internal1"
                elif "apresia_light" in dtype:
                    def_intf = "Port 1"
                elif "apresia" in dtype:
                    def_intf = "1/1"
                else:
                    def_intf = "gigabitethernet 1/0/24"

                auto_vid, auto_vname, _ = self.resolve_vlan_by_ip(ip)
                site_val = cell_str("エリア①") or cell_str("エリア1") or cell_str("拠点")
                room_val = cell_str("エリア②") or cell_str("エリア2") or cell_str("フロア") or cell_str("部屋") or cell_str("設置場所")
                memo_parts = [site_val, model_raw, cell_str("Remark"), cell_str("備考")]
                memo = " ".join(p for p in memo_parts if p)

                results.append({
                    "name": host or ip, "ip": ip, "username": uid, "password": pwd,
                    "secret": pwd, "device_type": dtype, "vlan_id": auto_vid,
                    "vlan_name": auto_vname, "interface": def_intf,
                    "ping_target": "", "source_vlan": "",
                    "area": site_val, "area2": room_val,
                    "maker": maker_raw, "model": model_raw, "proto_mode": proto_raw,
                    "memo": memo
                })
        except Exception as e:
            if parent_win:
                messagebox.showerror("Excel読込エラー", str(e), parent=parent_win)
        return results

    def _parse_any_device_csv(self, csv_file):
        pw_table = {
            "1": ("MMPSDAdm", "PSD2024o502"),
            "2": ("adpro", "6FZKDjfL"),
            "3": ("admin", "PSD2024o502"),
            "4": ("admin", "C!scoAdm!nP@ssword"),
        }
        results = []
        for enc in ("utf-8-sig", "cp932", "utf-8"):
            try:
                with open(csv_file, mode="r", encoding=enc) as f:
                    reader = csv.DictReader(f)
                    for r in reader:
                        if ("管理IPアドレス" in r and (r.get("管理IPアドレス") or "").strip()):
                            ip = (r.get("管理IPアドレス") or "").strip()
                            host = (r.get("ホスト名") or "").strip() or ip
                            a1 = (r.get("エリア①") or r.get("エリア1") or "").strip()
                            a2 = (r.get("エリア②") or r.get("エリア2") or "").strip()
                            mk = (r.get("機器タイプ") or "").strip()
                            md = (r.get("機器型式") or r.get("機器形式") or "").strip()
                            pr = (r.get("telnet/ssh") or r.get("telnet or SSH") or "").strip()
                            uid = (r.get("ID") or r.get("ID：") or r.get("ID:") or "").strip()
                            pwd = (r.get("Pass") or r.get("PASS") or r.get("Pass:") or "").strip()
                            dtype = self._resolve_device_type_from_excel_cols(mk, md, pr)
                            vid, vname, _ = self.resolve_vlan_by_ip(ip)
                            results.append({
                                "name": host, "ip": ip, "username": uid, "password": pwd, "secret": pwd,
                                "device_type": dtype, "vlan_id": vid, "vlan_name": vname,
                                "interface": "GigabitEthernet1/0/24" if "cisco" in dtype else ("internal1" if "forti" in dtype else "gigabitethernet 1/0/13"),
                                "ping_target": "", "source_vlan": "",
                                "area": a1, "area2": a2, "maker": mk, "model": md, "proto_mode": pr,
                                "memo": f"{a1} {md}".strip()
                            })
                        elif "ip" in r and r.get("ip", "").strip():
                            ip = r.get("ip", "").strip()
                            vid, vname, _ = self.resolve_vlan_by_ip(ip)
                            results.append({
                                "name": r.get("name", "").strip() or ip,
                                "ip": ip,
                                "username": r.get("username", "").strip(),
                                "password": r.get("password", "").strip(),
                                "secret": r.get("secret", "").strip(),
                                "device_type": r.get("device_type", "").strip() or "alaxala_ax36s_telnet",
                                "vlan_id": r.get("vlan_id", "").strip() or vid,
                                "vlan_name": r.get("vlan_name", "").strip() or vname,
                                "interface": r.get("interface", "").strip() or "gigabitethernet 1/0/13",
                                "ping_target": r.get("ping_target", "").strip(),
                                "source_vlan": r.get("source_vlan", "").strip(),
                                "area": (r.get("area1") or r.get("area") or "").strip(),
                                "area2": (r.get("area2") or "").strip(),
                                "memo": r.get("memo", "").strip(),
                            })
                        elif "ipadddress" in r and r.get("ipadddress", "").strip():
                            remote = r.get("remote", "").strip().lower()
                            pw_pat = r.get("pw_pattern", "").strip()
                            ip = r.get("ipadddress", "").strip()
                            host = r.get("hostname", "").strip() or ip
                            maker = r.get("machie_maker", "").strip().lower()
                            uid = r.get("id", "").strip()
                            pwd = r.get("pass", "").strip()
                            if (not uid or not pwd) and pw_pat in pw_table:
                                uid, pwd = pw_table[pw_pat]

                            is_telnet = (remote == "a")
                            if "cisco" in maker:
                                dtype = "cisco_ios_telnet" if is_telnet else "cisco_ios"
                                def_intf = "GigabitEthernet1/0/24"
                            elif "forti" in maker:
                                dtype = "fortinet"
                                def_intf = "internal1"
                            elif "apresia" in maker:
                                dtype = "apresia_aeos_telnet" if is_telnet else "apresia_aeos"
                                def_intf = "1/1"
                            else:
                                dtype = "alaxala_ax36s_telnet" if is_telnet else "alaxala_ax36s"
                                def_intf = "gigabitethernet 1/0/24"

                            auto_vid, auto_vname, _ = self.resolve_vlan_by_ip(ip)
                            results.append({
                                "name": host, "ip": ip, "username": uid, "password": pwd,
                                "secret": pwd, "device_type": dtype, "vlan_id": auto_vid,
                                "vlan_name": auto_vname, "interface": def_intf,
                                "ping_target": "", "source_vlan": "",
                                "memo": f"{r.get('location', '')} {r.get('facility', '')}".strip()
                            })
                if results:
                    break
            except Exception:
                continue
        return results

    def _exec_vlan_push(self, row, log_fn):
        ip, intf, vid = row['ip'], row['interface'], row['vlan_id']
        vname = row['vlan_name'] or f"VLAN{vid}"
        log_fn(f"[{ip}] ({row['name']}) 接続中...")
        try:
            with self._connect_node_with_fallback(row, log_fn) as conn:
                try:
                    conn.enable()
                except Exception:
                    pass
                vkey = self._get_vendor_key(row["device_type"])
                # 全メーカー対応トランク誤上書き防止ガード
                try:
                    cur = self._send_cmd_handle_paging(conn, f"show running-config interface {intf}")
                    if "switchport mode trunk" in cur.lower() or "mode trunk" in cur.lower():
                        log_fn(f"[{ip}] 【安全スキップ】{intf} はトランクポートのためアクセスポート上書きを中止しました。（変更は「🔀 トランク設定(別画面)」を使用してください）")
                        return
                except Exception:
                    pass

                cmds = [f"vlan {vid}", f"name {vname}", "exit", f"interface {intf}",
                        "switchport mode access", f"switchport access vlan {vid}", "no shutdown"]
                save_cmd = VENDOR_COMMAND_MATRIX[vkey]["save"] or "save"
                ver_cmd = f"show vlan id {vid}" if vkey == "cisco" else f"show vlan {vid}"
                log_fn(conn.send_config_set(cmds))
                sout = conn.send_command_timing(save_cmd)
                if "confirm" in sout.lower() or "[y/n]" in sout.lower():
                    conn.send_command_timing("y")
                log_fn(f"[{ip}] 設定保存完了 ({save_cmd})")
                log_fn(conn.send_command(ver_cmd))
        except Exception as e:
            log_fn(f"[{ip}] エラー: {e}")

    def _open_trunk_config_dialog(self, parent_win, sw, target_port, log_fn):
        """別ウィンドウでトランクポートの Native VLAN と 許可(Tagged) VLAN を安全に設定する。"""
        dlg = tk.Toplevel(parent_win)
        dlg.title(f"🔀 トランクポート設定 - {sw['label']} ({target_port})")
        dlg.geometry("620x560")
        dlg.configure(bg="#111827")
        self._bring_window_to_front(dlg, parent=parent_win)

        tk.Label(dlg, text=f"対象SW: {sw['label']} ({sw['ip']})   /   対象ポート: {target_port}",
                 font=("Yu Gothic UI", 9, "bold"), fg="#58D68D", bg="#111827").pack(anchor="w", padx=14, pady=(10, 4))
        tk.Label(dlg, text="トランクポートに通すVLANをチェックまたは入力してください（下のコマンドプレビューを確認して実行）。",
                 font=("Yu Gothic UI", 8), fg="#D8DEE9", bg="#111827").pack(anchor="w", padx=14, pady=(0, 6))

        f_nat = tk.Frame(dlg, bg="#1E293B", pady=6, padx=10)
        f_nat.pack(fill=tk.X, padx=14, pady=4)
        tk.Label(f_nat, text="Native VLAN (Untagged):", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT)
        var_native = tk.StringVar(value="1")
        tk.Entry(f_nat, textvariable=var_native, width=10, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT).pack(side=tk.LEFT, padx=8, ipady=2)
        tk.Label(f_nat, text="※未指定なら native vlan 行を省略", fg="#9AA5B4", bg="#1E293B", font=("Yu Gothic UI", 7)).pack(side=tk.LEFT)

        chk_box = tk.LabelFrame(dlg, text=" 登録済みVLANから選択（チェックしたVLANをトランク許可） ", font=("Yu Gothic UI", 8, "bold"), fg="#88C0D0", bg="#1E293B", padx=8, pady=6)
        chk_box.pack(fill=tk.X, padx=14, pady=4)

        uniq_vlans = {}
        for seg in self.vlan_segments:
            vid = str(seg.get("vlan_id", "")).strip()
            if vid and vid != "00" and vid not in uniq_vlans:
                uniq_vlans[vid] = seg.get("desc") or seg.get("vlan_name") or f"VLAN{vid}"
        if "1" not in uniq_vlans:
            uniq_vlans["1"] = "Default"

        chk_vars = {}
        chk_grid = tk.Frame(chk_box, bg="#1E293B")
        chk_grid.pack(fill=tk.X)
        for idx_v, (vid, vdesc) in enumerate(sorted(uniq_vlans.items(), key=lambda kv: int(kv[0]) if kv[0].isdigit() else 9999)):
            var_v = tk.BooleanVar(value=False)
            chk_vars[vid] = var_v
            tk.Checkbutton(
                chk_grid, text=f"VLAN {vid} ({vdesc[:10]})", variable=var_v,
                bg="#1E293B", fg="#ECEFF4", selectcolor="#334155",
                activebackground="#1E293B", activeforeground="white", font=("Yu Gothic UI", 8)
            ).grid(row=idx_v // 3, column=idx_v % 3, sticky="w", padx=6, pady=2)

        f_ext = tk.Frame(dlg, bg="#1E293B", pady=6, padx=10)
        f_ext.pack(fill=tk.X, padx=14, pady=4)
        tk.Label(f_ext, text="追加VLAN (カンマ/範囲可):", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT)
        var_extra = tk.StringVar(value="")
        tk.Entry(f_ext, textvariable=var_extra, width=32, bg="#334155", fg="white", insertbackground="white", relief=tk.FLAT).pack(side=tk.LEFT, padx=8, ipady=2)
        tk.Label(f_ext, text="例: 245,500-506", fg="#9AA5B4", bg="#1E293B", font=("Yu Gothic UI", 7)).pack(side=tk.LEFT)

        tk.Label(dlg, text="投入コマンドプレビュー:", fg="#EBCB8B", bg="#111827", font=("Yu Gothic UI", 8, "bold")).pack(anchor="w", padx=14, pady=(4, 2))
        prev_txt = scrolledtext.ScrolledText(dlg, font=("Consolas", 9), bg="#090D16", fg="#A3BE8C", height=9)
        prev_txt.pack(fill=tk.BOTH, expand=True, padx=14, pady=2)

        vkey = self._get_vendor_key(sw.get("device_type", ""))

        def build_trunk_cmds():
            selected = [vid for vid, vv in chk_vars.items() if vv.get()]
            extra = [x.strip() for x in var_extra.get().replace(" ", "").split(",") if x.strip()]
            all_allowed = []
            for item in selected + extra:
                if item not in all_allowed:
                    all_allowed.append(item)
            nat = var_native.get().strip()
            allowed_str = ",".join(all_allowed)

            cmds = [f"interface {target_port}", "switchport mode trunk"]
            if nat:
                cmds.append(f"switchport trunk native vlan {nat}")
            if allowed_str:
                cmds.append(f"switchport trunk allowed vlan {allowed_str}")
            cmds.append("no shutdown")
            return cmds, allowed_str

        def refresh_preview(*args):
            cmds, _ = build_trunk_cmds()
            prev_txt.delete("1.0", tk.END)
            prev_txt.insert(tk.END, "\n".join(cmds))

        var_native.trace_add("write", refresh_preview)
        var_extra.trace_add("write", refresh_preview)
        for vv in chk_vars.values():
            vv.trace_add("write", refresh_preview)
        refresh_preview()

        def run_trunk_push():
            cmds, allowed_str = build_trunk_cmds()
            if not allowed_str:
                messagebox.showwarning("VLAN未指定", "トランクに通すVLANを1つ以上チェックまたは入力してください。", parent=dlg)
                return
            if not messagebox.askyesno(
                "トランク設定投入の確認",
                f"{sw['label']} ({sw['ip']}) の {target_port} へトランク設定を投入・保存しますか？\n\n"
                f"許可VLAN: {allowed_str}\nNative VLAN: {var_native.get().strip() or '変更なし'}",
                icon="warning", parent=dlg
            ):
                return

            def worker():
                log_fn(f"=== トランク設定投入: {sw['label']} ({sw['ip']}) / {target_port} ===")
                try:
                    with self._connect_node_with_fallback(sw, log_fn) as conn:
                        try:
                            conn.enable()
                        except Exception:
                            pass
                        log_fn(conn.send_config_set(cmds))
                        save_cmd = VENDOR_COMMAND_MATRIX[vkey]["save"] or "save"
                        sout = conn.send_command_timing(save_cmd)
                        if "confirm" in sout.lower() or "[y/n]" in sout.lower():
                            conn.send_command_timing("y")
                        log_fn(f"[{sw['ip']}] トランク設定保存完了 ({save_cmd})")
                        ver_cmd = "show interfaces trunk" if vkey == "cisco" else "show vlan"
                        log_fn(self._send_cmd_handle_paging(conn, ver_cmd))
                except Exception as e:
                    log_fn(f"[{sw['ip']}] トランク設定エラー: {e}")
                log_fn("=== トランク設定完了 ===\n")

            threading.Thread(target=worker, daemon=True).start()
            dlg.destroy()

        bf = tk.Frame(dlg, bg="#111827", pady=8)
        bf.pack(fill=tk.X, padx=14)
        tk.Button(bf, text="✔ トランク設定を実機へ投入・保存", command=run_trunk_push, bg="#6C3483", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=6).pack(side=tk.LEFT)
        tk.Button(bf, text="キャンセル", command=dlg.destroy, bg="#4B5262", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT)

    def _exec_vlan_ping(self, row, log_fn):
        tip = row.get("ping_target", "").strip()
        svlan = row.get("source_vlan", "").strip()
        if not tip:
            return
        try:
            with self._connect_node_with_fallback(row, log_fn) as conn:
                try:
                    conn.enable()
                except Exception:
                    pass
                if "cisco" in row["device_type"]:
                    cmd = f"ping {tip} source vlan {svlan} repeat 3" if svlan else f"ping {tip} repeat 3"
                    out = conn.send_command(cmd)
                    ok = "Success rate is 100 percent" in out or "!" in out
                else:
                    cmd = f"ping {tip} vlan {svlan} -c 3" if svlan else f"ping {tip} -c 3"
                    out = conn.send_command(cmd)
                    ok = "0% packet loss" in out or "bytes from" in out
                log_fn(f"  -> [{'OK' if ok else 'NG'}] {row['ip']} ===> {tip}")
        except Exception as e:
            log_fn(f"[{row['ip']}] Ping確認エラー: {e}")

    # =========================================================================
    # 速度グラフ / Pingツール / 設定＆HELP
    # =========================================================================
    def open_speed_graph_window(self):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - 速度グラフ")
            win.geometry("960x600")
            win.configure(bg="#0F172A")

            top_bar = tk.Frame(win, bg="#111827", pady=6, padx=10)
            top_bar.pack(fill=tk.X)

            vis_nodes = [(nid, n) for nid, n in self.nodes.items() if not n.get("hidden") and nid != "WWW_CLOUD"]
            filter_choices = ["全ノード表示 (上位6台)"] + [f"{n.get('label', nid)} ({n.get('ip', '')})" for nid, n in vis_nodes]
            choice_to_nid = {f"{n.get('label', nid)} ({n.get('ip', '')})": nid for nid, n in vis_nodes}

            tk.Label(top_bar, text="表示ノード:", fg="#ECEFF4", bg="#111827", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT)
            filter_var = tk.StringVar(value=filter_choices[0])
            cb_filter = ttk.Combobox(top_bar, textvariable=filter_var, values=filter_choices, width=28, state="readonly")
            cb_filter.pack(side=tk.LEFT, padx=4)

            tk.Label(top_bar, text="時間軸間隔:", fg="#88C0D0", bg="#111827", font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT, padx=(8, 2))
            interval_map = {
                "全データ (約10秒毎)": 0,
                "30秒毎 (平均)": 30,
                "1分毎 (平均)": 60,
                "5分毎 (平均)": 300,
            }
            interval_var = tk.StringVar(value="30秒毎 (平均)")
            cb_interval = ttk.Combobox(top_bar, textvariable=interval_var, values=list(interval_map.keys()), width=17, state="readonly")
            cb_interval.pack(side=tk.LEFT, padx=4)

            auto_scale_var = tk.BooleanVar(value=True)
            tk.Checkbutton(top_bar, text="Y軸オートスケール", variable=auto_scale_var, bg="#111827", fg="#EBCB8B",
                           selectcolor="#2E3440", activebackground="#111827", activeforeground="#EBCB8B",
                           font=("Yu Gothic UI", 8, "bold")).pack(side=tk.LEFT, padx=6)

            def aggregate_history(raw_hist, bucket_sec):
                if not raw_hist:
                    return []
                norm = []
                now_ep = time.time()
                for idx_h, item in enumerate(raw_hist):
                    if len(item) >= 3:
                        norm.append((item[0], float(item[1]), float(item[2])))
                    else:
                        est_ep = now_ep - (len(raw_hist) - 1 - idx_h) * 10.0
                        norm.append((item[0], float(item[1]), est_ep))
                if bucket_sec <= 0:
                    return [(t, s) for t, s, _ in norm]

                buckets = {}
                for t_str, spd, ep in norm:
                    b_key = int(ep // bucket_sec) * bucket_sec
                    buckets.setdefault(b_key, []).append(spd)
                out = []
                for bk in sorted(buckets.keys()):
                    vals = buckets[bk]
                    avg_s = round(sum(vals) / len(vals), 1)
                    lbl_t = time.strftime("%H:%M:%S", time.localtime(bk))
                    out.append((lbl_t, avg_s))
                return out

            def export_graph_csv():
                default_name = f"speed_graph_{time.strftime('%Y%m%d_%H%M%S')}.csv"
                save_path = filedialog.asksaveasfilename(
                    parent=win,
                    initialdir=self.log_dir,
                    initialfile=default_name,
                    defaultextension=".csv",
                    filetypes=[("CSV files", "*.csv")]
                )
                if not save_path:
                    return
                try:
                    b_sec = interval_map.get(interval_var.get(), 0)
                    with open(save_path, mode="w", encoding="utf-8-sig", newline="") as f:
                        w = csv.writer(f)
                        w.writerow(["ホスト名", "IPアドレス", "時刻", "推定帯域_Mbps"])
                        for nid, node in self.nodes.items():
                            if node.get("hidden") or nid == "WWW_CLOUD":
                                continue
                            for ts, spd in aggregate_history(node.get("history", []), b_sec):
                                w.writerow([node.get("label", nid), node.get("ip", ""), ts, spd])
                    messagebox.showinfo("CSV出力完了", f"速度グラフのデータをCSVに保存しました:\n{save_path}", parent=win)
                except Exception as e:
                    messagebox.showerror("出力エラー", str(e), parent=win)

            tk.Button(top_bar, text="📥 CSV出力", command=export_graph_csv, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.RIGHT)

            stat_bar = tk.Frame(win, bg="#1E293B", pady=5, padx=12)
            stat_bar.pack(fill=tk.X, padx=12, pady=(6, 0))
            lbl_stats = tk.Label(stat_bar, text="統計集計中...", font=("Consolas", 9, "bold"), fg="#88C0D0", bg="#1E293B", anchor="w")
            lbl_stats.pack(fill=tk.X)

            cv = tk.Canvas(win, bg="#0B1120", highlightthickness=0)
            cv.pack(fill=tk.BOTH, expand=True, padx=12, pady=8)

            colors = ["#2ECC71", "#3498DB", "#F1C40F", "#E67E22", "#9B59B6", "#1ABC9C"]

            def render_graph(*args):
                if not win.winfo_exists():
                    return
                cv.delete("all")
                cw = max(620, cv.winfo_width() or 880)
                ch = max(340, cv.winfo_height() or 420)
                pad_l, pad_r, pad_t, pad_b = 64, 24, 34, 46
                plot_w = cw - pad_l - pad_r
                plot_h = ch - pad_t - pad_b

                b_sec = interval_map.get(interval_var.get(), 0)
                sel_text = filter_var.get()
                if sel_text in choice_to_nid and choice_to_nid[sel_text] in self.nodes:
                    target_items = [(choice_to_nid[sel_text], self.nodes[choice_to_nid[sel_text]])]
                else:
                    target_items = [(nid, n) for nid, n in self.nodes.items() if not n.get("hidden") and nid != "WWW_CLOUD"][:6]

                series_map = {}
                all_vals = []
                for nid, node in target_items:
                    agg = aggregate_history(node.get("history", []), b_sec)
                    series_map[nid] = agg
                    for _, spd in agg:
                        all_vals.append(spd)

                if all_vals:
                    cur_val = target_items[0][1].get("speed_mbps", 0.0) if len(target_items) == 1 else (sum(n.get("speed_mbps", 0.0) for _, n in target_items) / len(target_items))
                    avg_val = sum(all_vals) / len(all_vals)
                    min_val = min(all_vals)
                    max_val = max(all_vals)
                    lbl_stats.config(text=f"間隔: {interval_var.get()}  |  現在: {cur_val:.1f}M  |  平均: {avg_val:.1f}M  |  最小: {min_val:.1f}M  |  最大: {max_val:.1f}M  (点数: {len(all_vals)})")
                else:
                    max_val = 100.0
                    lbl_stats.config(text="計測データ待機中...（数秒後に自動更新されます）")

                if auto_scale_var.get() and all_vals:
                    raw_top = max(5.0, max_val * 1.18)
                    nice_steps = [5, 10, 20, 50, 100, 150, 200, 300, 500, 1000]
                    y_max = next((s for s in nice_steps if s >= raw_top), math.ceil(raw_top / 100.0) * 100.0)
                else:
                    y_max = 100.0

                for g_i in range(5):
                    frac = g_i / 4.0
                    gy = pad_t + plot_h * (1.0 - frac)
                    val_lbl = y_max * frac
                    cv.create_line(pad_l, gy, pad_l + plot_w, gy, fill="#1E293B", dash=(2, 4))
                    cv.create_text(pad_l - 8, gy, text=f"{val_lbl:.0f}M", anchor="e", fill="#9AA5B4", font=("Consolas", 8))

                cv.create_line(pad_l, pad_t + plot_h, pad_l + plot_w, pad_t + plot_h, fill="#666")
                cv.create_line(pad_l, pad_t, pad_l, pad_t + plot_h, fill="#666")

                if y_max >= 1.0:
                    warn_y = pad_t + plot_h * (1.0 - min(1.0, 1.0 / y_max))
                    cv.create_line(pad_l, warn_y, pad_l + plot_w, warn_y, fill="#E74C3C", dash=(4, 4))
                    cv.create_text(pad_l + 65, warn_y - 8, text="1.0 Mbps 警告基準", fill="#E74C3C", font=("Yu Gothic UI", 7, "bold"))

                x_tick_drawn = False
                for idx, (nid, node) in enumerate(target_items):
                    hist = series_map.get(nid, [])
                    col = colors[idx % len(colors)]
                    cv.create_text(pad_l + plot_w - 10, pad_t + 10 + idx * 17,
                                   text=f"■ {node['label']} ({node.get('speed_mbps', 0):.1f} Mbps)",
                                   anchor="e", fill=col, font=("Yu Gothic UI", 8, "bold"))
                    if len(hist) >= 2:
                        pts = []
                        for i, (_, spd) in enumerate(hist):
                            x = pad_l + (i / max(1, len(hist) - 1)) * plot_w
                            y = pad_t + plot_h * (1.0 - min(1.0, max(0.0, spd / y_max)))
                            pts.extend([x, y])
                        cv.create_line(*pts, fill=col, width=2)
                    elif len(hist) == 1:
                        x = pad_l + plot_w / 2.0
                        y = pad_t + plot_h * (1.0 - min(1.0, max(0.0, hist[0][1] / y_max)))
                        cv.create_oval(x - 3, y - 3, x + 3, y + 3, fill=col, outline="")

                    if not x_tick_drawn and hist:
                        x_tick_drawn = True
                        n_pts = len(hist)
                        tick_idxs = sorted(set([0, n_pts // 4, n_pts // 2, (3 * n_pts) // 4, n_pts - 1]))
                        for ti in tick_idxs:
                            tx = pad_l + (ti / max(1, n_pts - 1)) * plot_w if n_pts > 1 else pad_l + plot_w / 2.0
                            cv.create_line(tx, pad_t + plot_h, tx, pad_t + plot_h + 4, fill="#666")
                            cv.create_text(tx, pad_t + plot_h + 16, text=hist[ti][0], fill="#9AA5B4", font=("Consolas", 8))

            def auto_refresh():
                if win.winfo_exists():
                    render_graph()
                    win.after(3000, auto_refresh)

            cb_filter.bind("<<ComboboxSelected>>", render_graph)
            cb_interval.bind("<<ComboboxSelected>>", render_graph)
            auto_scale_var.trace_add("write", render_graph)
            cv.bind("<Configure>", render_graph)
            tk.Button(top_bar, text="↻ 再描画", command=render_graph, bg="#3B6998", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.RIGHT, padx=4)

            win.after(150, auto_refresh)

        self._open_singleton_window("SPEED_GRAPH", build)

    def open_ping_tool_window(self):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - Pingツール")
            win.geometry("560x400")
            win.configure(bg="#111827")

            top = tk.Frame(win, bg="#111827", pady=8)
            top.pack(fill=tk.X, padx=10)
            tk.Label(top, text="宛先IP:", fg="white", bg="#111827", font=("Yu Gothic UI", 9)).pack(side=tk.LEFT)
            ip_ent = tk.Entry(top, width=20, bg="#2E3440", fg="white", insertbackground="white")
            ip_ent.insert(0, "")
            ip_ent.pack(side=tk.LEFT, padx=6)

            cnt_cb = ttk.Combobox(top, values=["4", "10", "1", "-t"], width=6)
            cnt_cb.set("4")
            cnt_cb.pack(side=tk.LEFT, padx=4)

            out = scrolledtext.ScrolledText(win, font=("Consolas", 9), bg="#090D16", fg="#A3BE8C")
            out.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

            def run_p():
                target = ip_ent.get().strip()
                if target and '_m7233_record_ping_ip' in globals():
                    try:
                        _m7233_record_ping_ip(target)
                    except Exception:
                        pass
                cnt = cnt_cb.get().strip()
                cmd = ["ping", "-t", target] if cnt == "-t" else ["ping", "-n", cnt, target]
                def worker():
                    si = subprocess.STARTUPINFO()
                    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, startupinfo=si)
                    for raw_line in p.stdout:
                        line = raw_line.decode("cp932", errors="ignore")
                        if out.winfo_exists():
                            out.insert(tk.END, line)
                            out.see(tk.END)
                threading.Thread(target=worker, daemon=True).start()

            tk.Button(top, text="Ping送信", command=run_p, bg="#9E6B2B", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=10).pack(side=tk.LEFT, padx=6)
            # === MINET_V7233_HOOK_PING_UI_EXACT ===
            try:
                if '_m7233_mount_ping_history_bar' in globals():
                    _m7233_mount_ping_history_bar(top, ip_ent, None)
            except Exception:
                pass

        self._open_singleton_window("PING_TOOL", build)

    def open_settings_help_window(self):
        def build(win):
            win.title(f"MiNet ver{APP_VERSION} - 設定＆HELP")
            win.geometry("760x580")
            win.configure(bg="#111827")

            q_box = tk.LabelFrame(win, text=" 描画・処理品質プリセット（PCスペック・用途に合わせて選択） ",
                                  font=("Yu Gothic UI", 9, "bold"), fg="#88C0D0", bg="#1E293B", padx=10, pady=6)
            q_box.pack(fill=tk.X, padx=12, pady=(8, 2))
            q_var = tk.StringVar(value=self.quality_mode)
            q_btns = [
                ("ウルトラパフォーマンス", "ultra"),
                ("パフォーマンス", "performance"),
                ("クオリティ", "quality"),
                ("ハイクオリティ", "high"),
            ]
            lbl_q_desc = tk.Label(q_box, text=self.get_quality_spec()["desc"], font=("Yu Gothic UI", 8), fg="#A3BE8C", bg="#1E293B")
            for q_lbl, q_key in q_btns:
                def _pick_q(k=q_key):
                    q_var.set(k)
                    self.apply_quality_preset(k, save=True)
                    lbl_q_desc.config(text=self.get_quality_spec()["desc"])
                tk.Radiobutton(
                    q_box, text=q_lbl, variable=q_var, value=q_key, command=_pick_q,
                    bg="#1E293B", fg="#ECEFF4", selectcolor="#334155",
                    activebackground="#1E293B", activeforeground="#F1C40F",
                    font=("Yu Gothic UI", 8, "bold")
                ).pack(side=tk.LEFT, padx=6)
            lbl_q_desc.pack(side=tk.RIGHT, padx=6)

            nb = ttk.Notebook(win)
            nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

            tab_keys = tk.Frame(nb, bg="#111827")
            tab_manual = tk.Frame(nb, bg="#111827")
            tab_patch = tk.Frame(nb, bg="#111827")
            nb.add(tab_keys, text="  ボタン配置・操作キー設定  ")
            nb.add(tab_manual, text="  操作マニュアル (詳しい使い方)  ")
            nb.add(tab_patch, text="  パッチノート (更新履歴)  ")

            tk.Label(tab_keys, text="上部ツールバーのボタン表示順・表示ON/OFF・ショートカットキー（F1〜F12/Escape）を個人設定できます。",
                     font=("Yu Gothic UI", 9), fg="#ECEFF4", bg="#111827").pack(anchor="w", padx=12, pady=(10, 6))

            cols = ("order", "label", "visible", "key")
            tv = ttk.Treeview(tab_keys, columns=cols, show="headings", height=11)
            tv.heading("order", text="順番")
            tv.heading("label", text="ボタン機能名")
            tv.heading("visible", text="表示状態")
            tv.heading("key", text="ショートカットキー")
            tv.column("order", width=60, anchor="center")
            tv.column("label", width=220)
            tv.column("visible", width=100, anchor="center")
            tv.column("key", width=140, anchor="center")
            tv.pack(fill=tk.X, padx=12, pady=6)

            def reload_cfg_tree():
                for item in tv.get_children():
                    tv.delete(item)
                for idx, item in enumerate(self.toolbar_cfg):
                    tv.insert("", tk.END, iid=str(idx), values=(
                        idx + 1, item["label"], "表示" if item.get("visible", True) else "非表示", item.get("key", "")
                    ))

            ctrl = tk.Frame(tab_keys, bg="#1E293B", pady=8, padx=10)
            ctrl.pack(fill=tk.X, padx=12, pady=6)

            def move_item(delta):
                sel = tv.selection()
                if not sel:
                    return
                idx = int(sel[0])
                new_idx = idx + delta
                if 0 <= new_idx < len(self.toolbar_cfg):
                    self.toolbar_cfg[idx], self.toolbar_cfg[new_idx] = self.toolbar_cfg[new_idx], self.toolbar_cfg[idx]
                    reload_cfg_tree()
                    tv.selection_set(str(new_idx))

            def toggle_vis():
                sel = tv.selection()
                if not sel:
                    return
                idx = int(sel[0])
                self.toolbar_cfg[idx]["visible"] = not self.toolbar_cfg[idx].get("visible", True)
                reload_cfg_tree()
                tv.selection_set(str(idx))

            tk.Button(ctrl, text="▲ 左へ移動", command=lambda: move_item(-1), bg="#4B5262", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.LEFT, padx=4)
            tk.Button(ctrl, text="▼ 右へ移動", command=lambda: move_item(1), bg="#4B5262", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.LEFT, padx=4)
            tk.Button(ctrl, text="👁 表示 / 非表示切替", command=toggle_vis, bg="#5E81AC", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=4).pack(side=tk.LEFT, padx=4)

            tk.Label(ctrl, text="割当キー:", fg="#ECEFF4", bg="#1E293B", font=("Yu Gothic UI", 8)).pack(side=tk.LEFT, padx=(12, 4))
            key_cb = ttk.Combobox(ctrl, values=["", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12", "Escape"], width=7, state="readonly")
            key_cb.pack(side=tk.LEFT)

            def set_key():
                sel = tv.selection()
                if not sel:
                    return
                idx = int(sel[0])
                self.toolbar_cfg[idx]["key"] = key_cb.get()
                reload_cfg_tree()
                tv.selection_set(str(idx))

            tk.Button(ctrl, text="キー設定", command=set_key, bg="#9E6B2B", fg="white", font=("Yu Gothic UI", 8, "bold"), relief=tk.FLAT, padx=8, pady=4).pack(side=tk.LEFT, padx=4)

            bottom_act = tk.Frame(tab_keys, bg="#111827", pady=10)
            bottom_act.pack(fill=tk.X, padx=12)

            def save_toolbar_layout():
                self._save_settings()
                self._rebuild_toolbar_buttons()
                self._bind_shortcuts()
                messagebox.showinfo("保存完了", "ボタン配置と操作キー設定を適用・保存しました。", parent=win)

            def reset_toolbar_layout():
                self.toolbar_cfg = [dict(x) for x in DEFAULT_TOOLBAR_CONFIG]
                reload_cfg_tree()

            tk.Button(bottom_act, text="💾 配置・キー設定を保存して画面に反映", command=save_toolbar_layout, bg="#3E8E5A", fg="white", font=("Yu Gothic UI", 9, "bold"), relief=tk.FLAT, padx=16, pady=6).pack(side=tk.LEFT, padx=4)
            tk.Button(bottom_act, text="初期配置に戻す", command=reset_toolbar_layout, bg="#7E2222", fg="white", font=("Yu Gothic UI", 9), relief=tk.FLAT, padx=12, pady=6).pack(side=tk.RIGHT, padx=4)

            reload_cfg_tree()

            mtxt = scrolledtext.ScrolledText(tab_manual, font=("Yu Gothic UI", 9), bg="#090D16", fg="#D8DEE9")
            mtxt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
            mtxt.insert(tk.END, MANUAL_TEXT)
            mtxt.config(state="disabled")

            ptxt = scrolledtext.ScrolledText(tab_patch, font=("Yu Gothic UI", 9), bg="#090D16", fg="#ECEFF4")
            ptxt.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
            ptxt.insert(tk.END, PATCH_NOTES_TEXT)
            ptxt.config(state="disabled")

        self._open_singleton_window("SETTINGS_HELP", build)

    # =========================================================================
    # settings.txt 永続保存・読込（廃止ボタンの自動クリーンアップ付き）
    # =========================================================================

    def _save_settings_61733_extra(self):
        """7.2.33 追加設定を settings.txt および persistent_store に二重同期する。"""
        import json, shutil
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        pdir = os.path.join(local_app, "MiNet", "persistent_store")
        payload = {
            "version": APP_VERSION,
            "auto_monitor_on_startup": bool(getattr(self, "auto_monitor_on_startup", False)),
            "auto_export_48h_enabled": bool(getattr(self, "auto_export_48h_enabled", True)),
            "auto_export_48h_dir": getattr(self, "auto_export_48h_dir", os.path.join(self.log_dir, "speed_48h")),
            "last_48h_export_ts": float(getattr(self, "last_48h_export_ts", 0.0)),
            "ping_ip_history": list(getattr(self, "ping_ip_history", [])),
            "tv_col_orders": getattr(self, "_tv_col_orders", {}),
        }
        for target_dir in (self.base_dir, pdir):
            try:
                os.makedirs(target_dir, exist_ok=True)
                with open(os.path.join(target_dir, "minet_61733_config.json"), "w", encoding="utf-8") as f:
                    json.dump(payload, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
        try:
            if os.path.exists(self.settings_path):
                os.makedirs(pdir, exist_ok=True)
                shutil.copy2(self.settings_path, os.path.join(pdir, "settings.txt"))
        except Exception:
            pass

    def _load_settings_61733_extra(self):
        """起動時に 7.2.33 追加設定を復元する（起動時監視は既定 OFF）。"""
        import json
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        pdir = os.path.join(local_app, "MiNet", "persistent_store")
        cands = [
            os.path.join(self.base_dir, "minet_61733_config.json"),
            os.path.join(pdir, "minet_61733_config.json"),
        ]
        existing = [p for p in cands if os.path.exists(p)]
        existing.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        for p in existing:
            try:
                data = json.load(open(p, "r", encoding="utf-8"))
                if not isinstance(data, dict):
                    continue
                self.auto_monitor_on_startup = bool(data.get("auto_monitor_on_startup", False))
                self.monitoring = self.auto_monitor_on_startup
                self.auto_export_48h_enabled = bool(data.get("auto_export_48h_enabled", True))
                if data.get("auto_export_48h_dir"):
                    self.auto_export_48h_dir = data["auto_export_48h_dir"]
                self.last_48h_export_ts = float(data.get("last_48h_export_ts", 0.0))
                if isinstance(data.get("ping_ip_history"), list):
                    self.ping_ip_history = list(data["ping_ip_history"])
                if isinstance(data.get("tv_col_orders"), dict):
                    self._tv_col_orders = dict(data["tv_col_orders"])
                return
            except Exception:
                continue
        self.auto_monitor_on_startup = False
        self.monitoring = False

    def _check_and_export_48h_speed_csv(self):
        """48時間（172,800秒）経過ごとに、登録済み全機器の速度CSVを自動出力する。"""
        if getattr(self, "auto_export_48h_enabled", True):
            now_ts = time.time()
            last_ts = float(getattr(self, "last_48h_export_ts", 0.0))
            if last_ts <= 0.0 or (now_ts - last_ts) >= 48 * 3600:
                self.export_48h_speed_csv(silent=True)
        if hasattr(self, "root") and self.root.winfo_exists():
            self.root.after(15 * 60 * 1000, self._check_and_export_48h_speed_csv)

    def export_48h_speed_csv(self, silent=False):
        """登録されている全機器の直近48時間分の速度履歴をCSVへ出力する。"""
        out_dir = getattr(self, "auto_export_48h_dir", None) or os.path.join(self.log_dir, "speed_48h")
        os.makedirs(out_dir, exist_ok=True)
        now_ts = time.time()
        cutoff = now_ts - (48 * 3600)
        ts_str = time.strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(out_dir, f"minet_speed_48h_{ts_str}.csv")
        rows_written = 0
        try:
            with open(out_path, mode="w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(["Timestamp", "TimeLabel", "NodeID", "Host", "IP", "Area1", "Area2", "Status", "RTT_ms", "Loss_pct", "Speed_Mbps"])
                for nid, nd in self.nodes.items():
                    if nid == "WWW_CLOUD":
                        continue
                    hist = nd.get("history") or []
                    matched = False
                    for item in hist:
                        if isinstance(item, (list, tuple)) and len(item) >= 3:
                            t_lbl, spd_v, t_epoch = item[0], item[1], float(item[2])
                            if t_epoch >= cutoff:
                                ts_iso = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(t_epoch))
                                w.writerow([
                                    ts_iso, t_lbl, nid, nd.get("label", ""), nd.get("ip", ""),
                                    self.infer_area_for_node(nd), nd.get("area2", ""),
                                    nd.get("status", ""), nd.get("rtt_ms", ""), nd.get("loss_pct", ""), spd_v
                                ])
                                rows_written += 1
                                matched = True
                    if not matched:
                        w.writerow([
                            time.strftime("%Y-%m-%d %H:%M:%S"), time.strftime("%H:%M:%S"),
                            nid, nd.get("label", ""), nd.get("ip", ""),
                            self.infer_area_for_node(nd), nd.get("area2", ""),
                            nd.get("status", ""), nd.get("rtt_ms", ""), nd.get("loss_pct", ""),
                            nd.get("speed_mbps", 0.0)
                        ])
                        rows_written += 1
            self.last_48h_export_ts = now_ts
            self._save_settings_61733_extra()
            if not silent:
                messagebox.showinfo("48時間CSV出力完了", f"保存しました:\n{out_path}\n({rows_written}行)", parent=self.root)
            return out_path
        except Exception as e:
            if not silent:
                messagebox.showerror("48時間CSV出力エラー", str(e), parent=self.root)
            return None

    def get_ping_target_choices(self):
        """機器一覧の登録IP＋履歴IPをPingツール選択用に返す。"""
        choices = []
        seen = set()
        for nid, nd in self.nodes.items():
            ip = (nd.get("ip") or "").strip()
            if not ip or ip == "WAN" or ip in seen:
                continue
            seen.add(ip)
            lbl = nd.get("label", nid)
            a1 = self.infer_area_for_node(nd)
            choices.append(f"{ip}  [{lbl}{' / ' + a1 if a1 else ''}]")
        for ip in reversed(getattr(self, "ping_ip_history", []) or []):
            if ip and ip not in seen:
                seen.add(ip)
                choices.append(f"{ip}  [履歴]")
        return choices

    def record_ping_ip_history(self, ip_str):
        ip = (ip_str or "").strip()
        if not ip:
            return
        hist = list(getattr(self, "ping_ip_history", []) or [])
        if ip in hist:
            hist.remove(ip)
        hist.append(ip)
        self.ping_ip_history = hist[-50:]
        self._save_settings_61733_extra()

    def _sync_persistent_61633(self):
        import json, shutil
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        pdir = os.path.join(local_app, "MiNet", "persistent_store")
        try:
            os.makedirs(pdir, exist_ok=True)
            if os.path.exists(self.settings_path):
                shutil.copy2(self.settings_path, os.path.join(pdir, "settings.txt"))
            payload = {
                "version": APP_VERSION,
                "quality_mode": self.quality_mode,
                "last_success_auth": self.last_success_auth,
                "tv_col_orders": getattr(self, "_tv_col_orders", {}),
            }
            with open(os.path.join(pdir, "minet_61633_sync.json"), "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _save_settings(self):
        try:
            with open(self.settings_path, mode="w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter="\t")
                w.writerow([
                    "BG",
                    self.bg_config.get("bg_color", "#0F172A"),
                    self.bg_config.get("image_path", ""),
                    "1" if self.bg_config.get("show_image", True) else "0",
                    "1" if self.bg_config.get("show_areas", True) else "0",
                    "1" if self.bg_config.get("show_grid", True) else "0",
                    round(float(self.bg_config.get("cloud_w", 280.0)), 1),
                    round(float(self.bg_config.get("cloud_h", 125.0)), 1),
                    "1" if self.bg_config.get("show_intra_links", True) else "0",
                    "1" if self.bg_config.get("show_vlan_badges", True) else "0",
                ])
                for adef in self.area_defs:
                    w.writerow([
                        "AREA", adef.get("name", ""), adef.get("keyword", ""),
                        adef.get("fill", "#1A2634"), adef.get("outline", "#5DADE2"),
                        "1" if adef.get("locked", False) else "0",
                        "" if adef.get("x1") is None else round(float(adef["x1"]), 1),
                        "" if adef.get("y1") is None else round(float(adef["y1"]), 1),
                        "" if adef.get("x2") is None else round(float(adef["x2"]), 1),
                        "" if adef.get("y2") is None else round(float(adef["y2"]), 1),
                    ])
                for item in self.toolbar_cfg:
                    w.writerow(["BTN", item["id"], item["label"], "1" if item.get("visible", True) else "0", item.get("key", "")])
                for seg in self.vlan_segments:
                    w.writerow(["SEG", seg.get("prefix", ""), seg.get("octet3", ""), seg.get("vlan_id", "00"), seg.get("vlan_name", "VLAN00"), seg.get("desc", "")])
                for nid, n in self.nodes.items():
                    w.writerow([
                        "NODE", nid, n.get("label", ""), n.get("ip", ""), n.get("dns", ""),
                        n.get("mac", ""), n.get("port", ""), n.get("vlan", ""),
                        n.get("parent", ""), n.get("memo", ""),
                        round(n.get("x", 300), 1), round(n.get("y", 300), 1),
                        n.get("role", "END_PC"), "1" if n.get("hidden", False) else "0",
                        n.get("username", ""), n.get("password", ""), n.get("device_type", ""),
                        n.get("area", ""), n.get("area2", ""), n.get("env_info", ""),
                        n.get("maker", ""), n.get("model", ""), n.get("proto_mode", "")
                    ])
        except Exception:
            pass

        self._sync_persistent_61633()
        self._save_settings_61733_extra()
    def _load_settings(self):
        if not os.path.exists(self.settings_path):
            return
        try:
            loaded_btns = []
            loaded_segs = []
            loaded_areas = []
            obsolete_ids = {"port_mgr", "arp_scan", "arp_stop"}
            with open(self.settings_path, mode="r", encoding="utf-8-sig") as f:
                r = csv.reader(f, delimiter="\t")
                for row in r:
                    if len(row) >= 6 and row[0] == "BG":
                        self.bg_config["bg_color"] = row[1] or "#0F172A"
                        self.bg_config["image_path"] = row[2]
                        self.bg_config["show_image"] = (row[3] == "1")
                        self.bg_config["show_areas"] = (row[4] == "1")
                        self.bg_config["show_grid"] = (row[5] == "1")
                        if len(row) >= 8:
                            try:
                                self.bg_config["cloud_w"] = float(row[6])
                                self.bg_config["cloud_h"] = float(row[7])
                            except Exception:
                                pass
                        if len(row) >= 9:
                            self.bg_config["show_intra_links"] = (row[8] == "1")
                        if len(row) >= 10:
                            self.bg_config["show_vlan_badges"] = (row[9] == "1")
                    elif len(row) >= 5 and row[0] == "AREA":
                        def _opt_f(idx):
                            try:
                                return float(row[idx]) if (len(row) > idx and row[idx] != "") else None
                            except Exception:
                                return None
                        loaded_areas.append({
                            "name": row[1], "keyword": row[2], "fill": row[3], "outline": row[4],
                            "locked": (row[5] == "1") if len(row) >= 6 else False,
                            "x1": _opt_f(6), "y1": _opt_f(7), "x2": _opt_f(8), "y2": _opt_f(9)
                        })
                    elif len(row) >= 5 and row[0] == "BTN":
                        if row[1] in obsolete_ids:
                            continue
                        loaded_btns.append({
                            "id": row[1], "label": row[2],
                            "visible": (row[3] == "1"), "key": row[4]
                        })
                    elif len(row) >= 6 and row[0] == "SEG":
                        loaded_segs.append({
                            "prefix": row[1], "octet3": row[2],
                            "vlan_id": row[3], "vlan_name": row[4], "desc": row[5]
                        })
                    elif len(row) >= 12 and row[0] == "NODE":
                        nid = row[1]
                        role = row[12] if len(row) >= 13 and row[12] in ROLE_HIERARCHY else self.infer_device_role(row[2], row[3], row[9])
                        hidden = (row[13] == "1") if len(row) >= 14 else False
                        uid = row[14] if len(row) >= 15 else ""
                        pwd = row[15] if len(row) >= 16 else ""
                        dtype = row[16] if len(row) >= 17 else ""
                        area = row[17] if len(row) >= 18 else ""
                        area2 = row[18] if len(row) >= 19 else ""
                        env_info = row[19] if len(row) >= 20 else ""
                        maker = row[20] if len(row) >= 21 else ""
                        model = row[21] if len(row) >= 22 else ""
                        proto_mode = row[22] if len(row) >= 23 else ""
                        self.nodes[nid] = {
                            "id": nid, "label": row[2], "ip": row[3], "dns": row[4],
                            "mac": row[5], "port": row[6], "vlan": row[7],
                            "parent": row[8], "memo": row[9],
                            "x": float(row[10]), "y": float(row[11]),
                            "role": role, "hidden": hidden,
                            "username": uid, "password": pwd, "device_type": dtype,
                            "area": area, "area2": area2, "env_info": env_info,
                            "maker": maker, "model": model, "proto_mode": proto_mode,
                            "status": "UNKNOWN", "rtt_ms": 0, "loss_pct": 0, "speed_mbps": 0.0, "history": []
                        }
            if loaded_areas:
                self.area_defs = loaded_areas
            if loaded_btns:
                existing_ids = {b["id"] for b in loaded_btns}
                for d in DEFAULT_TOOLBAR_CONFIG:
                    if d["id"] not in existing_ids:
                        loaded_btns.append(dict(d))
                self.toolbar_cfg = loaded_btns
            if loaded_segs:
                self.vlan_segments = loaded_segs
        except Exception:
            pass



# === MINET_V6_15_33_PATCH_START ===
STARTUP_AUTH_ENABLED = False  # 指示があるまで無効化（プレスリリース時に True へ変更）
STARTUP_AUTH_ID = "mpsd"
STARTUP_AUTH_PASS = ""
# === MINET_V6_15_33_PATCH_END ===




# === MINET_61733_4FIXES_START ===
def _m61733_disp_cols(tv):
    dcols = tv["displaycolumns"]
    if not dcols or dcols == ("#all",):
        return list(tv["columns"])
    return list(dcols)

def _m61733_col_from_x(tv, x):
    cid = tv.identify_column(x)
    if not cid or not cid.startswith("#"):
        return None
    idx = int(cid[1:]) - 1
    cols = _m61733_disp_cols(tv)
    return cols[idx] if 0 <= idx < len(cols) else None

def _m61733_sort_tree_col(tv, col, reverse=False):
    def _key(val):
        s = str(val or "").strip()
        m_ip = re.search(r"(\d+)\.(\d+)\.(\d+)\.(\d+)", s)
        if m_ip:
            return (0, tuple(int(g) for g in m_ip.groups()), s.lower())
        m_num = re.search(r"(\d+)", s)
        if col in ("vlan_id", "vlan") and m_num:
            return (0, (int(m_num.group(1)),), s.lower())
        return (1 if not s else 0, (), s.lower())

    rows = [(tv.set(iid, col), iid) for iid in tv.get_children("")]
    rows.sort(key=lambda pair: _key(pair[0]), reverse=reverse)
    for idx, (_, iid) in enumerate(rows):
        tv.move(iid, "", idx)

def _m61733_wire_device_list_events(app, win):
    if not win or not win.winfo_exists():
        return
    tvs = []
    stack = [win]
    while stack:
        w = stack.pop()
        try:
            if w.winfo_class() == "Treeview":
                tvs.append(w)
            stack.extend(w.winfo_children())
        except Exception:
            pass

    for tv in tvs:
        cols = list(tv["columns"])
        is_seg = ("vlan_id" in cols and "prefix" in cols)
        is_dev = ("chk" in cols and "label" in cols)
        if not (is_seg or is_dev):
            continue

        if getattr(tv, "_m61733_wired", False):
            continue
        tv._m61733_wired = True

        sort_state = {"col": None, "rev": False}

        def _on_press(event, t=tv):
            if t.identify_region(event.x, event.y) == "heading":
                col = _m61733_col_from_x(t, event.x)
                if col:
                    t._selected_move_col = col
                    lbl = getattr(t, "_m61733_sel_lbl", None)
                    hmap = getattr(t, "_m61733_headers", {})
                    if lbl is not None and lbl.winfo_exists():
                        lbl.config(text=f"選択列: {hmap.get(col, col)}")

        def _on_dclick(event, t=tv, seg_flag=is_seg, dev_flag=is_dev):
            region = t.identify_region(event.x, event.y)
            if region == "heading":
                col = _m61733_col_from_x(t, event.x)
                if col:
                    if sort_state["col"] == col:
                        sort_state["rev"] = not sort_state["rev"]
                    else:
                        sort_state["col"] = col
                        sort_state["rev"] = False
                    _m61733_sort_tree_col(t, col, reverse=sort_state["rev"])
                return "break"
            if seg_flag:
                # VLAN表はダブルクリック編集機能を削除済み
                return "break"
            if dev_flag:
                row_id = t.identify_row(event.y)
                if row_id and row_id in app.nodes:
                    app.open_single_node_editor(row_id)
                return "break"
            return None

        tv.unbind("<Double-Button-1>")
        tv.bind("<ButtonPress-1>", _on_press, add="+")
        tv.bind("<Double-Button-1>", _on_dclick)
# === MINET_61733_4FIXES_END ===


# === MINET_COL_SELECT_FINAL ===
def _m61733_resolve_clicked_col(tv, x):
    cid_num = tv.identify_column(x)
    if not cid_num or not cid_num.startswith("#"):
        return None
    try:
        idx = int(cid_num[1:]) - 1
    except ValueError:
        return None
    dcols = tv["displaycolumns"]
    cols = list(tv["columns"]) if (not dcols or dcols == ("#all",)) else list(dcols)
    if 0 <= idx < len(cols):
        return cols[idx]
    return None

_orig_wire_dev_events = globals().get("_m61733_wire_device_list_events")
if callable(_orig_wire_dev_events):
    def _m61733_wire_device_list_events(app, win):
        _orig_wire_dev_events(app, win)
        if not win or not win.winfo_exists():
            return
        stack = [win]
        while stack:
            w = stack.pop()
            try:
                if w.winfo_class() == "Treeview":
                    cols = list(w["columns"])
                    if ("chk" in cols and "label" in cols) or ("vlan_id" in cols and "prefix" in cols):
                        def _on_hdr_select(evt, t=w):
                            if t.identify_region(evt.x, evt.y) != "heading":
                                return
                            col = _m61733_resolve_clicked_col(t, evt.x)
                            if not col:
                                return
                            def _apply(_c=col, _t=t):
                                _t._selected_move_col = _c
                                lbl = getattr(_t, "_m61733_sel_lbl", None)
                                hmap = getattr(_t, "_m61733_headers", {})
                                if lbl is not None and lbl.winfo_exists():
                                    lbl.config(text=f"選択列: {hmap.get(_c, _c)}")
                            _apply()
                            t.after(10, _apply)
                        if not getattr(w, "_m61733_hdr_sel_bound", False):
                            w._m61733_hdr_sel_bound = True
                            w.bind("<ButtonRelease-1>", _on_hdr_select, add="+")
                stack.extend(w.winfo_children())
            except Exception:
                pass

# === MINET_V7233_CANDIDATE2_START ===
from datetime import datetime as _dt
import json as _json
import os as _os
import re as _re
import shutil as _shutil

def _m7233_runtime_dir():
    import sys
    if getattr(sys, "frozen", False):
        return _os.path.dirname(_os.path.abspath(sys.executable))
    return _os.path.dirname(_os.path.abspath(__file__))

def _m7233_ensure_release_dirs():
    base = _m7233_runtime_dir()
    cfg_dir = _os.path.join(base, "configs")
    bak_dir = _os.path.join(base, "backups")
    _os.makedirs(cfg_dir, exist_ok=True)
    _os.makedirs(bak_dir, exist_ok=True)
    return base, cfg_dir, bak_dir

def _m7233_backup_file(src_path):
    if not src_path or not _os.path.exists(src_path):
        return None
    _, _, bak_dir = _m7233_ensure_release_dirs()
    stamp = _dt.now().strftime("%Y%m%d_%H%M%S")
    name, ext = _os.path.splitext(_os.path.basename(src_path))
    dst = _os.path.join(bak_dir, f"{name}_{stamp}{ext}")
    _shutil.copy2(src_path, dst)
    return dst

def _m7233_resolve_bundle_path():
    base, cfg_dir, _ = _m7233_ensure_release_dirs()
    candidates = [
        _os.path.join(base, "minet_persistent_bundle.json"),
        _os.path.join(cfg_dir, "minet_persistent_bundle.json"),
        _os.path.join(base, "minet_61733_config.json"),
        _os.path.join(base, "minet_7133_config.json"),
    ]
    for p in candidates:
        if _os.path.exists(p):
            return p
    return candidates[0]

def _m7233_normalize_auth_proto(val):
    s = str(val or "").strip()
    trans = str.maketrans({
        "ｓ": "s", "ｈ": "h", "ｔ": "t", "ｅ": "e", "ｌ": "l", "ｎ": "n",
        "ｏ": "o", "ｍ": "m", "ｉ": "i", "／": "/", " ": " ",
    })
    s = _re.sub(r"\s+", " ", s.translate(trans)).strip().lower()
    if "ssh" in s and "telnet" not in s:
        return "ssh"
    if "telnet" in s and "ssh" not in s:
        return "telnet"
    if s in ("〇", "○", "o", "telnet/ssh", "ssh/telnet"):
        return "telnet/ssh"
    return s

def _m7233_export_portable_bundle(app, include_credentials=False):
    base, _, _ = _m7233_ensure_release_dirs()
    target = _os.path.join(base, "minet_persistent_bundle.json")
    _m7233_backup_file(target)
    nodes_out = {}
    for k, v in (getattr(app, "nodes", {}) or {}).items():
        if isinstance(v, dict):
            item = dict(v)
            if not include_credentials:
                item.pop("password", None)
                item.pop("pass", None)
            nodes_out[k] = item
    payload = {
        "schema_version": 2,
        "app_version": "7.2.33",
        "exported_at": _dt.now().isoformat(timespec="seconds"),
        "credentials_included": bool(include_credentials),
        "nodes": nodes_out,
        "vlan_segments": getattr(app, "vlan_segments", None) or getattr(app, "segments", None) or [],
    }
    with open(target, "w", encoding="utf-8") as f:
        _json.dump(payload, f, ensure_ascii=False, indent=2)
    return target
# === MINET_V7233_CANDIDATE2_END ===

# === MINET_V7233_3BTN_TOOLBAR_START ===
import csv as _csv
import json as _json
import os as _os
from tkinter import filedialog as _filedialog, messagebox as _messagebox, simpledialog as _simpledialog

def _m7233_detect_import_kind(path):
    ext = _os.path.splitext(path)[1].lower()
    if ext == ".json":
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = _json.load(f)
            if isinstance(data, dict) and ("nodes" in data or "vlan_segments" in data or "schema_version" in data):
                return "bundle"
        except Exception:
            pass
        return "unknown"
    if ext in (".xlsx", ".xlsm", ".xls"):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            names = [str(n) for n in wb.sheetnames]
            wb.close()
            has_dev = any(("機器" in n) or ("device" in n.lower()) for n in names)
            has_vlan = any(("vlan" in n.lower()) or ("セグメント" in n) for n in names)
            if has_dev and has_vlan:
                return "both_xlsx"
            if has_vlan:
                return "vlan"
            if has_dev:
                return "device"
        except Exception:
            pass
        return "device"
    if ext == ".csv":
        try:
            with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                header = f.readline()
            if any(k in header for k in ("セグメント", "サブネットマスク", "IPプレフィックス", "vlan_id")):
                return "vlan"
        except Exception:
            pass
        return "device"
    return "unknown"

def _m7233_unified_import(app, parent=None):
    path = _filedialog.askopenfilename(
        parent=parent,
        title="インポートするファイルを選択",
        filetypes=[
            ("対応ファイル", "*.xlsx;*.xlsm;*.csv;*.json"),
            ("Excel", "*.xlsx;*.xlsm;*.xls"),
            ("CSV", "*.csv"),
            ("JSONバンドル", "*.json"),
            ("すべて", "*.*"),
        ],
    )
    if not path:
        return
    kind = _m7233_detect_import_kind(path)
    label_map = {
        "bundle": "設定バンドル (JSON)",
        "both_xlsx": "機器一覧 + VLAN表 (2シート Excel)",
        "device": "機器一覧 (Excel/CSV)",
        "vlan": "VLAN表 (Excel/CSV)",
        "unknown": "判別不能",
    }
    ok = _messagebox.askyesno(
        "インポート確認",
        f"検出種別: {label_map.get(kind, kind)}\n対象: {_os.path.basename(path)}\n\n続行前に backups/ へ自動退避します。よろしいですか？",
        parent=parent,
    )
    if not ok:
        return

    if "_m7233_backup_file" in globals() and callable(globals()["_m7233_backup_file"]):
        globals()["_m7233_backup_file"](path)
        if "_m7233_resolve_bundle_path" in globals():
            bpath = globals()["_m7233_resolve_bundle_path"]()
            if _os.path.exists(bpath):
                globals()["_m7233_backup_file"](bpath)

    if kind == "bundle":
        with open(path, "r", encoding="utf-8") as f:
            data = _json.load(f)
        if isinstance(data.get("nodes"), dict) and hasattr(app, "nodes"):
            app.nodes.update(data["nodes"])
        if isinstance(data.get("vlan_segments"), list):
            if hasattr(app, "vlan_segments"):
                app.vlan_segments = data["vlan_segments"]
            elif hasattr(app, "segments"):
                app.segments = data["vlan_segments"]
        cb_ref = getattr(app, "_m7233_refresh_cb", None)
        if callable(cb_ref):
            try:
                cb_ref()
            except Exception:
                pass
        _messagebox.showinfo("完了", "設定バンドルを取り込みました。", parent=parent)
        return

    errors = []
    did_any = False

    if kind in ("device", "both_xlsx"):
        cb_dev = getattr(app, "_m7233_device_import_cb", None)
        if callable(cb_dev):
            try:
                cb_dev(path)
                did_any = True
            except Exception as e:
                errors.append(f"機器読込: {type(e).__name__}: {e}")
        else:
            for fn_name in ("import_devices_file", "import_excel_or_csv"):
                fn = getattr(app, fn_name, None)
                if callable(fn):
                    try:
                        fn(path)
                        did_any = True
                        break
                    except TypeError:
                        try:
                            fn()
                            did_any = True
                            break
                        except Exception as e:
                            errors.append(f"機器読込({fn_name}): {type(e).__name__}: {e}")
                    except Exception as e:
                        errors.append(f"機器読込({fn_name}): {type(e).__name__}: {e}")

    if kind in ("vlan", "both_xlsx"):
        cb_vlan = getattr(app, "_m7233_vlan_import_cb", None)
        loader = globals().get("_m7233_load_vlan_xlsx")
        vlan_ok = False
        if callable(loader) and path.lower().endswith((".xlsx", ".xlsm", ".xls")):
            try:
                cnt = loader(app, path)
                if cnt:
                    did_any = True
                    vlan_ok = True
            except Exception as e:
                errors.append(f"VLAN_XLSX: {type(e).__name__}: {e}")
        if not vlan_ok and callable(cb_vlan):
            try:
                cb_vlan(path)
                did_any = True
                vlan_ok = True
            except Exception as e:
                errors.append(f"VLAN読込: {type(e).__name__}: {e}")

    cb_ref = getattr(app, "_m7233_refresh_cb", None)
    if callable(cb_ref):
        try:
            cb_ref()
        except Exception as e:
            errors.append(f"再描画: {type(e).__name__}: {e}")

    if errors:
        _messagebox.showerror(
            "インポートエラー",
            f"「{label_map.get(kind, kind)}」でエラーが発生しました:\n" + "\n".join(errors),
            parent=parent,
        )
    elif did_any:
        _messagebox.showinfo("完了", f"「{label_map.get(kind, kind)}」を取り込みました。件数と拠点表示を確認してください。", parent=parent)
    else:
        _messagebox.showwarning("未接続", "対応するインポート関数が見つかりませんでした。", parent=parent)

def _m7233_unified_export(app, parent=None):
    choice = _simpledialog.askstring(
        "エクスポート種別",
        "出力種別を入力してください:\n  1: 設定バンドル (JSON / 資格情報除外)\n  2: 機器一覧 (CSV)\n  3: VLAN表 (CSV)",
        initialvalue="1",
        parent=parent,
    )
    if not choice:
        return
    c = choice.strip()
    if c == "1":
        fn = globals().get("_m7233_export_portable_bundle")
        if callable(fn):
            out = fn(app, include_credentials=False)
            _messagebox.showinfo("完了", f"バンドルを書き出しました:\n{out}", parent=parent)
        return
    base = globals()["_m7233_runtime_dir"]() if "_m7233_runtime_dir" in globals() else "."
    cfg_dir = _os.path.join(base, "configs")
    _os.makedirs(cfg_dir, exist_ok=True)
    if c == "2":
        out = _os.path.join(cfg_dir, "devices_latest.csv")
        nodes = getattr(app, "nodes", {}) or {}
        with open(out, "w", encoding="utf-8-sig", newline="") as f:
            w = _csv.writer(f)
            w.writerow(["id", "label", "ip", "area1", "area2", "role", "vlan", "parent"])
            for nid, n in nodes.items():
                if isinstance(n, dict):
                    w.writerow([nid, n.get("label", ""), n.get("ip", ""), n.get("area1", ""), n.get("area2", ""), n.get("role", ""), n.get("vlan", ""), n.get("parent", "")])
        _messagebox.showinfo("完了", f"機器一覧を書き出しました:\n{out}", parent=parent)
    elif c == "3":
        out = _os.path.join(cfg_dir, "vlans_latest.csv")
        segs = getattr(app, "vlan_segments", None) or getattr(app, "segments", None) or []
        with open(out, "w", encoding="utf-8-sig", newline="") as f:
            w = _csv.writer(f)
            w.writerow(["site", "area2", "prefix", "vlan_id", "vlan_name", "note"])
            for s in segs:
                if isinstance(s, dict):
                    w.writerow([s.get("site", ""), s.get("area2", ""), s.get("prefix", ""), s.get("vlan_id", ""), s.get("vlan_name", ""), s.get("note", "")])
        _messagebox.showinfo("完了", f"VLAN表を書き出しました:\n{out}", parent=parent)

def _m7233_mount_3btn_toolbar(app, bar_frame, template_cmd=None):
    import tkinter as tk
    if getattr(bar_frame, "_m7233_3btn_mounted", False):
        return
    bar_frame._m7233_3btn_mounted = True
    for child in list(bar_frame.winfo_children()):
        txt = ""
        try:
            txt = str(child.cget("text"))
        except Exception:
            pass
        if "読み込み" in txt or "雛形" in txt or "エクスポート" in txt or "インポート" in txt:
            child.pack_forget()
    tk.Button(bar_frame, text="インポート", command=lambda: _m7233_unified_import(app, bar_frame), bg="#0F766E", fg="#FFFFFF", relief="flat", padx=10, pady=2).pack(side="left", padx=2)
    tk.Button(bar_frame, text="エクスポート", command=lambda: _m7233_unified_export(app, bar_frame), bg="#334155", fg="#FFFFFF", relief="flat", padx=10, pady=2).pack(side="left", padx=2)
    if callable(template_cmd):
        tk.Button(bar_frame, text="雛形", command=template_cmd, bg="#475569", fg="#FFFFFF", relief="flat", padx=10, pady=2).pack(side="left", padx=2)
# === MINET_V7233_3BTN_TOOLBAR_END ===

# === MINET_V7233_PING_HISTORY_START ===
import json as _ping_json
import os as _ping_os
import re as _ping_re
from datetime import datetime as _ping_dt

_PING_HISTORY_MAX = 200

def _m7233_ping_history_path():
    if "_m7233_runtime_dir" in globals() and callable(globals()["_m7233_runtime_dir"]):
        base = globals()["_m7233_runtime_dir"]()
    else:
        import sys
        base = _ping_os.path.dirname(_ping_os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
    cfg_dir = _ping_os.path.join(base, "configs")
    _ping_os.makedirs(cfg_dir, exist_ok=True)
    return _ping_os.path.join(cfg_dir, "ping_history.json")

def _m7233_load_ping_history():
    path = _m7233_ping_history_path()
    if not _ping_os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = _ping_json.load(f)
        items = data.get("items", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        out = []
        for it in items:
            if isinstance(it, dict) and it.get("ip"):
                out.append({"ip": str(it["ip"]).strip(), "last_used": str(it.get("last_used", "")), "count": int(it.get("count", 1) or 1)})
            elif isinstance(it, str) and it.strip():
                out.append({"ip": it.strip(), "last_used": "", "count": 1})
        return out[:_PING_HISTORY_MAX]
    except Exception:
        return []

def _m7233_save_ping_history(items):
    path = _m7233_ping_history_path()
    tmp = path + ".tmp"
    payload = {
        "schema_version": 1,
        "updated_at": _ping_dt.now().isoformat(timespec="seconds"),
        "items": list(items)[:_PING_HISTORY_MAX],
    }
    with open(tmp, "w", encoding="utf-8") as f:
        _ping_json.dump(payload, f, ensure_ascii=False, indent=2)
    _ping_os.replace(tmp, path)

def _m7233_record_ping_ip(ip_text, combo_or_widget=None):
    raw = str(ip_text or "").strip()
    if not raw:
        return []
    # "192.0.2.35 (HOST)" のような表示でも先頭トークンを抽出
    m = _ping_re.search(r"(\d{1,3}(?:\.\d{1,3}){3}|[A-Za-z0-9.-]+)", raw)
    target = m.group(1) if m else raw
    now = _ping_dt.now().isoformat(timespec="seconds")
    items = _m7233_load_ping_history()
    prev_count = 0
    filtered = []
    for it in items:
        if it.get("ip") == target:
            prev_count = int(it.get("count", 1) or 1)
        else:
            filtered.append(it)
    filtered.insert(0, {"ip": target, "last_used": now, "count": prev_count + 1})
    filtered = filtered[:_PING_HISTORY_MAX]
    _m7233_save_ping_history(filtered)
    if combo_or_widget is not None:
        try:
            vals = [x["ip"] for x in filtered]
            if hasattr(combo_or_widget, "configure") and "values" in combo_or_widget.keys():
                combo_or_widget.configure(values=vals)
        except Exception:
            pass
    return filtered

def _m7233_attach_ping_history_ui(parent, ip_var_or_entry, on_select=None):
    import tkinter as tk
    from tkinter import ttk
    items = _m7233_load_ping_history()
    vals = [x["ip"] for x in items]
    if hasattr(ip_var_or_entry, "configure") and "values" in getattr(ip_var_or_entry, "keys", lambda: [])():
        try:
            ip_var_or_entry.configure(values=vals)
        except Exception:
            pass
        return ip_var_or_entry
    combo = ttk.Combobox(parent, values=vals, width=22)
    try:
        cur = ip_var_or_entry.get() if hasattr(ip_var_or_entry, "get") else ""
        if cur:
            combo.set(cur)
    except Exception:
        pass
    def _pick(_evt=None):
        val = combo.get().strip()
        if not val:
            return
        if hasattr(ip_var_or_entry, "delete") and hasattr(ip_var_or_entry, "insert"):
            ip_var_or_entry.delete(0, tk.END)
            ip_var_or_entry.insert(0, val)
        elif hasattr(ip_var_or_entry, "set"):
            ip_var_or_entry.set(val)
        if callable(on_select):
            try:
                on_select(val)
            except Exception:
                pass
    combo.bind("<<ComboboxSelected>>", _pick)
    combo.pack(side="left", padx=4)
    return combo
# === MINET_V7233_PING_HISTORY_END ===

# === MINET_V7233_PING_UI_HIST_START ===
def _m7233_delete_ping_history_ip(ip_text):
    target = str(ip_text or "").strip()
    if "_m7233_load_ping_history" not in globals() or "_m7233_save_ping_history" not in globals():
        return []
    items = _m7233_load_ping_history()
    if not target:
        items = []
    else:
        items = [it for it in items if str(it.get("ip", "")).strip() != target]
    _m7233_save_ping_history(items)
    return items

def _m7233_mount_ping_history_bar(parent_bar, ip_entry, send_btn=None):
    import tkinter as tk
    from tkinter import ttk, messagebox
    if getattr(parent_bar, "_m7233_ping_hist_mounted", False):
        return
    parent_bar._m7233_ping_hist_mounted = True

    def _vals():
        if "_m7233_load_ping_history" in globals():
            return [x.get("ip", "") for x in _m7233_load_ping_history() if x.get("ip")]
        return []

    hist_var = tk.StringVar(value="")
    combo = ttk.Combobox(parent_bar, textvariable=hist_var, values=_vals(), width=18, state="readonly")
    combo.pack(side="left", padx=(4, 2))

    def _refresh_combo(select_ip=None):
        vals = _vals()
        combo.configure(values=vals)
        if select_ip and select_ip in vals:
            hist_var.set(select_ip)
        elif vals:
            hist_var.set(vals[0])
        else:
            hist_var.set("")

    def _on_pick(_evt=None):
        val = hist_var.get().strip()
        if not val or ip_entry is None:
            return
        try:
            ip_entry.delete(0, tk.END)
            ip_entry.insert(0, val)
        except Exception:
            pass

    combo.bind("<<ComboboxSelected>>", _on_pick)

    def _record_current(_evt=None):
        if ip_entry is None:
            return
        try:
            cur = ip_entry.get().strip()
        except Exception:
            cur = ""
        if cur and "_m7233_record_ping_ip" in globals():
            _m7233_record_ping_ip(cur)
            parent_bar.after(150, lambda c=cur: _refresh_combo(c))

    if ip_entry is not None:
        ip_entry.bind("<Return>", _record_current, add="+")
    if send_btn is not None:
        send_btn.bind("<Button-1>", _record_current, add="+")

    def _clear_menu():
        cur_ip = ""
        try:
            cur_ip = ip_entry.get().strip() if ip_entry is not None else ""
        except Exception:
            cur_ip = ""
        picked = hist_var.get().strip()
        target_ip = picked or cur_ip
        if target_ip:
            ans = messagebox.askyesnocancel(
                "Ping履歴の削除",
                f"「{target_ip}」を履歴から削除しますか？\n\n・はい：このIPだけ削除\n・いいえ：履歴をすべて削除\n・キャンセル：何もしない",
                parent=parent_bar,
            )
            if ans is True:
                _m7233_delete_ping_history_ip(target_ip)
                _refresh_combo()
            elif ans is False:
                _m7233_delete_ping_history_ip("")
                _refresh_combo()
        else:
            if messagebox.askyesno("Ping履歴の全削除", "保存されているPing履歴をすべて削除しますか？", parent=parent_bar):
                _m7233_delete_ping_history_ip("")
                _refresh_combo()

    tk.Button(
        parent_bar,
        text="履歴消去",
        command=_clear_menu,
        bg="#475569",
        fg="#FFFFFF",
        relief="flat",
        padx=8,
        pady=2,
    ).pack(side="left", padx=2)
    _refresh_combo()
# === MINET_V7233_PING_UI_HIST_END ===


# === PORTFOLIO_DYNAMIC_SITE_PALETTE ===
_PORTFOLIO_PALETTE = ['#2563EB', '#0D9488', '#D97706', '#7C3AED', '#DB2777', '#4B5563']
def _portfolio_ensure_site_styles(sites, style_list):
    if not isinstance(style_list, list):
        return
    known = {str(x.get('name', '')).strip() for x in style_list if isinstance(x, dict)}
    idx = len(style_list)
    for s in sites or []:
        name = str(s or '').strip()
        if not name or name in known:
            continue
        color = _PORTFOLIO_PALETTE[idx % len(_PORTFOLIO_PALETTE)]
        style_list.append({'name': name, 'keyword': name, 'fill': color})
        known.add(name)
        idx += 1

if __name__ == "__main__":
    root = tk.Tk()
    # === MINET_MAXIMIZE_START ===
    def _m61733_maximize_root():
        try:
            if root.winfo_exists():
                root.state("zoomed")
        except Exception:
            pass
    root.after(120, _m61733_maximize_root)
    # === MINET_MAXIMIZE_END ===
    app = MiNetV2App(root)
    root.mainloop()
