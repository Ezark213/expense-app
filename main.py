# -*- coding: utf-8 -*-
"""
経費計上アプリ（Expense App）v4.0
- 税込入力方式への変更
- 8パターン税区分（インボイス制度対応）
- 検索・フィルター機能
- 領収書/Excel添付
- 合計入力対応（明細はExcelで管理）
- データ編集機能
- 会計ソフト連携（弥生/freee/マネーフォワード）
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import csv
import os
import sys
import shutil

# 新規モジュール
import tax_calculator
import data_migrator


def get_resource_path(relative_path):
    """PyInstaller用: リソースファイルのパスを取得"""
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)


def get_app_dir():
    """アプリケーションの実行ディレクトリを取得（データ保存用）"""
    if hasattr(sys, '_MEIPASS'):
        # exe実行時: exeのあるディレクトリ
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

# Windows高DPI対応
try:
    from ctypes import windll
    windll.shcore.SetProcessDpiAwareness(1)
except:
    pass

# PDF出力用（オプション）
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    font_path = "C:/Windows/Fonts/msgothic.ttc"
    if os.path.exists(font_path):
        pdfmetrics.registerFont(TTFont('MSGothic', font_path))
        PDF_AVAILABLE = True
        PDF_FONT = 'MSGothic'
    else:
        PDF_AVAILABLE = False
        PDF_FONT = 'Helvetica'
except ImportError:
    PDF_AVAILABLE = False
    PDF_FONT = 'Helvetica'


class KeihiApp:
    def __init__(self, root):
        self.root = root
        self.root.title("経費計上アプリ v4.0")
        self.root.geometry("620x720")
        self.root.minsize(600, 680)

        # アプリアイコンを設定
        icon_path = get_resource_path("assets/icon.ico")
        if os.path.exists(icon_path):
            try:
                self.root.iconbitmap(icon_path)
            except Exception:
                pass  # アイコン設定失敗は無視

        # カラースキーム
        self.colors = {
            'primary': '#4F46E5',
            'primary_hover': '#4338CA',
            'secondary': '#10B981',
            'secondary_hover': '#059669',
            'danger': '#EF4444',
            'danger_hover': '#DC2626',
            'warning': '#F59E0B',
            'bg_card': '#FFFFFF',
            'bg_light': '#F9FAFB',
            'bg_window': '#E8EEF4',
            'text_dark': '#1F2937',
            'text_medium': '#6B7280',
            'text_light': '#9CA3AF',
            'border': '#E5E7EB',
            'accent': '#818CF8',
        }

        self.root.configure(bg=self.colors['bg_window'])

        # データ保存先（exe実行時はexeと同じディレクトリ）
        app_dir = get_app_dir()
        self.data_dir = os.path.join(app_dir, "data")
        self.export_dir = os.path.join(app_dir, "exports")
        self.receipt_dir = os.path.join(self.data_dir, "receipts")
        self.csv_file = os.path.join(self.data_dir, "keihi_log.csv")

        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(self.export_dir, exist_ok=True)
        os.makedirs(self.receipt_dir, exist_ok=True)

        # 内部データリスト
        self.data_list = []

        # 勘定科目リスト
        self.account_items = [
            "旅費交通費", "交際費", "会議費", "消耗品費", "通信費",
            "水道光熱費", "新聞図書費", "外注費", "広告宣伝費", "賃借料",
            "保険料", "修繕費", "諸会費", "福利厚生費", "租税公課",
            "支払手数料", "雑費"
        ]

        # 8パターン税区分（tax_calculatorから取得）
        self.tax_options = tax_calculator.get_tax_categories()

        # バックアップディレクトリ
        self.backup_dir = os.path.join(self.data_dir, "backup")
        os.makedirs(self.backup_dir, exist_ok=True)

        # 編集モード用
        self.edit_index = None

        self.setup_styles()
        self.create_menu()
        self.create_widgets()
        self.load_data()

    def setup_styles(self):
        """カスタムスタイルの設定"""
        self.style = ttk.Style()
        self.style.theme_use('clam')

        default_font = ('Yu Gothic UI', 10)
        heading_font = ('Yu Gothic UI', 12, 'bold')
        large_font = ('Yu Gothic UI', 11)

        self.style.configure('Card.TFrame', background=self.colors['bg_card'])
        self.style.configure('Window.TFrame', background=self.colors['bg_window'])

        self.style.configure('TLabel',
                             background=self.colors['bg_card'],
                             foreground=self.colors['text_dark'],
                             font=default_font)
        self.style.configure('Heading.TLabel',
                             background=self.colors['bg_card'],
                             foreground=self.colors['text_dark'],
                             font=heading_font)
        self.style.configure('Status.TLabel',
                             background=self.colors['bg_light'],
                             foreground=self.colors['text_medium'],
                             font=default_font,
                             padding=(10, 5))

        self.style.configure('Card.TLabelframe',
                             background=self.colors['bg_card'],
                             font=heading_font)
        self.style.configure('Card.TLabelframe.Label',
                             background=self.colors['bg_card'],
                             foreground=self.colors['primary'],
                             font=heading_font)

        self.style.configure('Primary.TButton',
                             background=self.colors['primary'],
                             foreground='white',
                             font=large_font,
                             padding=(20, 10))
        self.style.map('Primary.TButton',
                       background=[('active', self.colors['primary_hover'])])

        self.style.configure('Success.TButton',
                             background=self.colors['secondary'],
                             foreground='white',
                             font=large_font,
                             padding=(15, 8))
        self.style.map('Success.TButton',
                       background=[('active', self.colors['secondary_hover'])])

        self.style.configure('Danger.TButton',
                             background=self.colors['danger'],
                             foreground='white',
                             font=default_font,
                             padding=(10, 5))
        self.style.map('Danger.TButton',
                       background=[('active', self.colors['danger_hover'])])

        self.style.configure('TButton', font=default_font, padding=(10, 5))
        self.style.configure('TEntry', font=default_font, padding=5)
        self.style.configure('TCombobox', font=default_font, padding=5)

        self.style.configure('Treeview',
                             font=default_font,
                             rowheight=28,
                             background=self.colors['bg_card'],
                             fieldbackground=self.colors['bg_card'])
        self.style.configure('Treeview.Heading',
                             font=('Yu Gothic UI', 10, 'bold'),
                             background=self.colors['bg_light'],
                             foreground=self.colors['text_dark'])
        self.style.map('Treeview',
                       background=[('selected', self.colors['primary'])],
                       foreground=[('selected', 'white')])

    def create_menu(self):
        """メニューバーの作成"""
        menubar = tk.Menu(self.root, bg=self.colors['bg_card'],
                          fg=self.colors['text_dark'],
                          font=('Yu Gothic UI', 10))
        self.root.config(menu=menubar)

        # ファイルメニュー
        file_menu = tk.Menu(menubar, tearoff=0,
                            bg=self.colors['bg_card'],
                            fg=self.colors['text_dark'],
                            font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="ファイル", menu=file_menu)
        file_menu.add_command(label="CSV読み込み...", command=self.import_csv)
        file_menu.add_command(label="全データをCSV出力...", command=self.export_all_csv)
        file_menu.add_command(label="全データをPDF出力...", command=self.export_all_pdf)
        file_menu.add_separator()
        file_menu.add_command(label="終了", command=self.root.quit)

        # 表示メニュー
        view_menu = tk.Menu(menubar, tearoff=0,
                            bg=self.colors['bg_card'],
                            fg=self.colors['text_dark'],
                            font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="表示", menu=view_menu)
        view_menu.add_command(label="登録データ一覧...", command=self.show_data_list_window)

        # 編集メニュー
        edit_menu = tk.Menu(menubar, tearoff=0,
                            bg=self.colors['bg_card'],
                            fg=self.colors['text_dark'],
                            font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="編集", menu=edit_menu)
        edit_menu.add_command(label="全データをリセット", command=self.reset_all)

        # 会計ソフト連携メニュー
        export_menu = tk.Menu(menubar, tearoff=0,
                              bg=self.colors['bg_card'],
                              fg=self.colors['text_dark'],
                              font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="会計連携", menu=export_menu)
        export_menu.add_command(label="弥生会計形式で出力...", command=lambda: self.export_accounting("yayoi"))
        export_menu.add_command(label="freee形式で出力...", command=lambda: self.export_accounting("freee"))
        export_menu.add_command(label="マネーフォワード形式で出力...", command=lambda: self.export_accounting("mf"))

        # ヘルプメニュー
        help_menu = tk.Menu(menubar, tearoff=0,
                            bg=self.colors['bg_card'],
                            fg=self.colors['text_dark'],
                            font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="ヘルプ", menu=help_menu)
        help_menu.add_command(label="使い方", command=self.show_help)
        help_menu.add_separator()
        help_menu.add_command(label="バージョン情報", command=self.show_about)

    def create_widgets(self):
        """ウィジェットの作成"""
        main_container = ttk.Frame(self.root, style='Window.TFrame', padding=15)
        main_container.pack(fill=tk.BOTH, expand=True)

        self.create_header(main_container)
        self.create_input_section(main_container)
        self.create_summary_section(main_container)
        self.create_status_bar()

    def create_header(self, parent):
        """ヘッダーの作成"""
        header_frame = ttk.Frame(parent, style='Card.TFrame', padding=15)
        header_frame.pack(fill=tk.X, pady=(0, 15))

        title_label = ttk.Label(header_frame,
                                text="経費計上アプリ",
                                style='Heading.TLabel',
                                font=('Yu Gothic UI', 18, 'bold'))
        title_label.pack(side=tk.LEFT)

        date_label = ttk.Label(header_frame,
                               text=f"{datetime.now().strftime('%Y年%m月%d日')}",
                               style='TLabel')
        date_label.pack(side=tk.RIGHT)

    def create_input_section(self, parent):
        """入力セクションの作成"""
        input_frame = ttk.LabelFrame(parent,
                                     text=" 経費入力",
                                     style='Card.TLabelframe',
                                     padding=15)
        input_frame.pack(fill=tk.X, pady=(0, 10))

        grid_frame = ttk.Frame(input_frame, style='Card.TFrame')
        grid_frame.pack(fill=tk.X)

        row = 0

        # 日付 & 勘定科目
        ttk.Label(grid_frame, text="日付:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(grid_frame, textvariable=self.date_var, width=15)
        self.date_entry.grid(row=row, column=1, sticky=tk.W, padx=(0, 20), pady=5)

        ttk.Label(grid_frame, text="勘定科目:", style='TLabel').grid(row=row, column=2, sticky=tk.W, pady=5)
        self.account_var = tk.StringVar()
        self.account_combo = ttk.Combobox(grid_frame, textvariable=self.account_var,
                                          values=self.account_items, width=15, state="readonly")
        self.account_combo.grid(row=row, column=3, sticky=tk.W, pady=5)
        self.account_combo.current(0)

        row += 1

        # 内容
        ttk.Label(grid_frame, text="内容:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.content_var = tk.StringVar()
        self.content_entry = ttk.Entry(grid_frame, textvariable=self.content_var, width=40)
        self.content_entry.grid(row=row, column=1, columnspan=3, sticky=tk.W, pady=5)

        # 金額セクション（税込入力方式）
        amount_frame = ttk.LabelFrame(input_frame,
                                      text=" 金額・消費税",
                                      style='Card.TLabelframe',
                                      padding=10)
        amount_frame.pack(fill=tk.X, pady=(10, 0))

        amount_grid = ttk.Frame(amount_frame, style='Card.TFrame')
        amount_grid.pack(fill=tk.X)

        # 税込金額入力（メイン入力）
        ttk.Label(amount_grid, text="金額(税込):", style='TLabel',
                  font=('Yu Gothic UI', 10, 'bold')).grid(row=0, column=0, sticky=tk.W, pady=5)
        self.amount_var = tk.StringVar()
        self.amount_entry = ttk.Entry(amount_grid, textvariable=self.amount_var, width=12)
        self.amount_entry.grid(row=0, column=1, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円", style='TLabel').grid(row=0, column=2, sticky=tk.W, padx=(5, 10), pady=5)

        # 税区分（8パターン統合）
        ttk.Label(amount_grid, text="税区分:", style='TLabel').grid(row=1, column=0, sticky=tk.W, pady=5)
        self.tax_var = tk.StringVar()
        self.tax_combo = ttk.Combobox(amount_grid, textvariable=self.tax_var,
                                      values=self.tax_options, width=32, state="readonly")
        self.tax_combo.grid(row=1, column=1, columnspan=2, sticky=tk.W, pady=5)
        self.tax_combo.current(0)
        self.tax_combo.bind("<<ComboboxSelected>>", self.update_tax_amount)

        # 消費税額（自動計算・編集不可）
        ttk.Label(amount_grid, text="消費税額:", style='TLabel').grid(row=2, column=0, sticky=tk.W, pady=5)
        self.tax_amount_var = tk.StringVar(value="0")
        tax_amount_display = ttk.Label(amount_grid, textvariable=self.tax_amount_var,
                                       style='TLabel', width=12,
                                       background=self.colors['bg_light'],
                                       relief='sunken', anchor='e')
        tax_amount_display.grid(row=2, column=1, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円（自動計算）", style='TLabel',
                  foreground=self.colors['text_light']).grid(row=2, column=2, sticky=tk.W, padx=(5, 0), pady=5)

        # 税抜金額（自動計算・編集不可）
        ttk.Label(amount_grid, text="税抜金額:", style='TLabel').grid(row=3, column=0, sticky=tk.W, pady=5)
        self.net_amount_var = tk.StringVar(value="0")
        net_amount_display = ttk.Label(amount_grid, textvariable=self.net_amount_var,
                                       style='TLabel', width=12,
                                       font=('Yu Gothic UI', 11, 'bold'),
                                       foreground=self.colors['primary'],
                                       background=self.colors['bg_light'],
                                       relief='sunken', anchor='e')
        net_amount_display.grid(row=3, column=1, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円（自動計算）", style='TLabel',
                  foreground=self.colors['text_light']).grid(row=3, column=2, sticky=tk.W, padx=(5, 0), pady=5)

        # インボイス番号（金額セクション内に配置）
        ttk.Label(amount_grid, text="インボイス番号:", style='TLabel').grid(row=4, column=0, sticky=tk.W, pady=5)

        invoice_num_frame = ttk.Frame(amount_grid, style='Card.TFrame')
        invoice_num_frame.grid(row=4, column=1, sticky=tk.W, pady=5)

        ttk.Label(invoice_num_frame, text="T", style='TLabel',
                  font=('Yu Gothic UI', 10, 'bold')).pack(side=tk.LEFT)
        self.invoice_num_var = tk.StringVar()
        self.invoice_entry = ttk.Entry(invoice_num_frame, textvariable=self.invoice_num_var, width=15)
        self.invoice_entry.pack(side=tk.LEFT, padx=(2, 0))

        ttk.Label(amount_grid, text="(13桁・任意)", style='TLabel',
                  foreground=self.colors['text_light']).grid(row=4, column=2, sticky=tk.W, padx=(5, 0), pady=5)

        self.amount_var.trace_add("write", lambda *args: self.update_tax_amount())

        # 添付資料セクション
        attach_frame = ttk.LabelFrame(input_frame,
                                      text=" 添付資料",
                                      style='Card.TLabelframe',
                                      padding=10)
        attach_frame.pack(fill=tk.X, pady=(10, 0))

        attach_grid = ttk.Frame(attach_frame, style='Card.TFrame')
        attach_grid.pack(fill=tk.X)

        # 合計入力チェックボックス
        self.is_aggregate_var = tk.BooleanVar(value=False)
        aggregate_check = ttk.Checkbutton(attach_grid, text="合計入力（明細はExcelで添付）",
                                          variable=self.is_aggregate_var,
                                          command=self.toggle_aggregate_mode)
        aggregate_check.grid(row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 5))

        # 領収書/Excel添付
        self.receipt_path_var = tk.StringVar()
        self.receipt_label = ttk.Label(attach_grid, text="領収書:", style='TLabel')
        self.receipt_label.grid(row=1, column=0, sticky=tk.W, pady=5)
        self.receipt_entry = ttk.Entry(attach_grid, textvariable=self.receipt_path_var, width=35, state='readonly')
        self.receipt_entry.grid(row=1, column=1, sticky=tk.W, pady=5)
        self.receipt_browse_btn = ttk.Button(attach_grid, text="参照...", command=self.browse_receipt)
        self.receipt_browse_btn.grid(row=1, column=2, padx=(5, 0), pady=5)
        ttk.Button(attach_grid, text="クリア", command=lambda: self.receipt_path_var.set("")).grid(row=1, column=3, padx=(5, 0), pady=5)

        # ボタン
        btn_frame = ttk.Frame(input_frame, style='Card.TFrame')
        btn_frame.pack(fill=tk.X, pady=(15, 0))

        ttk.Button(btn_frame, text="登録データ一覧",
                   command=self.show_data_list_window).pack(side=tk.LEFT)

        self.register_btn = ttk.Button(btn_frame, text="登録",
                                       command=self.register_expense,
                                       style='Primary.TButton')
        self.register_btn.pack(side=tk.RIGHT)

        self.cancel_edit_btn = ttk.Button(btn_frame, text="編集キャンセル",
                                          command=self.cancel_edit,
                                          style='Danger.TButton')

        clear_btn = ttk.Button(btn_frame, text="クリア",
                               command=self.clear_form)
        clear_btn.pack(side=tk.RIGHT, padx=(0, 10))

    def create_summary_section(self, parent):
        """サマリーセクションの作成"""
        summary_frame = ttk.LabelFrame(parent,
                                       text=" 集計情報",
                                       style='Card.TLabelframe',
                                       padding=15)
        summary_frame.pack(fill=tk.X, pady=(0, 10))

        self.total_count_var = tk.StringVar(value="0")
        self.total_sum_var = tk.StringVar(value="0")

        grid = ttk.Frame(summary_frame, style='Card.TFrame')
        grid.pack(fill=tk.X)

        ttk.Label(grid, text="登録件数:", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=3)
        ttk.Label(grid, textvariable=self.total_count_var, style='Heading.TLabel',
                  foreground=self.colors['primary']).grid(row=0, column=1, sticky=tk.W, padx=(10, 5), pady=3)
        ttk.Label(grid, text="件", style='TLabel').grid(row=0, column=2, sticky=tk.W, pady=3)

        ttk.Label(grid, text="合計金額:", style='TLabel').grid(row=1, column=0, sticky=tk.W, pady=3)
        ttk.Label(grid, textvariable=self.total_sum_var, style='Heading.TLabel',
                  foreground=self.colors['secondary']).grid(row=1, column=1, sticky=tk.W, padx=(10, 5), pady=3)
        ttk.Label(grid, text="円", style='TLabel').grid(row=1, column=2, sticky=tk.W, pady=3)

    def create_status_bar(self):
        """ステータスバーの作成"""
        self.status_var = tk.StringVar(value="準備完了")
        status_bar = ttk.Label(self.root, textvariable=self.status_var,
                               style='Status.TLabel', anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def toggle_aggregate_mode(self):
        """合計入力モードの切り替え"""
        if self.is_aggregate_var.get():
            self.receipt_label.configure(text="明細Excel:")
            self.receipt_browse_btn.configure(command=self.browse_excel)
        else:
            self.receipt_label.configure(text="領収書:")
            self.receipt_browse_btn.configure(command=self.browse_receipt)
        self.receipt_path_var.set("")

    def browse_receipt(self):
        """領収書ファイルを選択"""
        filepath = filedialog.askopenfilename(
            filetypes=[
                ("画像ファイル", "*.png;*.jpg;*.jpeg;*.gif;*.bmp"),
                ("PDFファイル", "*.pdf"),
                ("すべてのファイル", "*.*")
            ]
        )
        if filepath:
            self.receipt_path_var.set(filepath)

    def browse_excel(self):
        """Excelファイルを選択（合計入力用）"""
        filepath = filedialog.askopenfilename(
            filetypes=[
                ("Excelファイル", "*.xlsx;*.xls"),
                ("CSVファイル", "*.csv"),
                ("すべてのファイル", "*.*")
            ]
        )
        if filepath:
            self.receipt_path_var.set(filepath)

    def show_data_list_window(self):
        """データ一覧ウィンドウを表示（検索・フィルター・編集機能付き）"""
        list_window = tk.Toplevel(self.root)
        list_window.title("登録データ一覧")
        list_window.geometry("1300x600")
        list_window.transient(self.root)

        # 検索・フィルターフレーム
        filter_frame = ttk.LabelFrame(list_window, text=" 検索・フィルター", padding=10)
        filter_frame.pack(fill=tk.X, padx=10, pady=10)

        filter_grid = ttk.Frame(filter_frame)
        filter_grid.pack(fill=tk.X)

        # キーワード検索
        ttk.Label(filter_grid, text="キーワード:").grid(row=0, column=0, sticky=tk.W, padx=5)
        search_var = tk.StringVar()
        search_entry = ttk.Entry(filter_grid, textvariable=search_var, width=20)
        search_entry.grid(row=0, column=1, sticky=tk.W, padx=5)

        # 勘定科目フィルター
        ttk.Label(filter_grid, text="勘定科目:").grid(row=0, column=2, sticky=tk.W, padx=5)
        account_filter_var = tk.StringVar(value="すべて")
        account_filter = ttk.Combobox(filter_grid, textvariable=account_filter_var,
                                      values=["すべて"] + self.account_items, width=12, state="readonly")
        account_filter.grid(row=0, column=3, sticky=tk.W, padx=5)

        # 日付範囲
        ttk.Label(filter_grid, text="期間:").grid(row=0, column=4, sticky=tk.W, padx=5)
        date_from_var = tk.StringVar()
        date_from = ttk.Entry(filter_grid, textvariable=date_from_var, width=12)
        date_from.grid(row=0, column=5, sticky=tk.W, padx=2)
        ttk.Label(filter_grid, text="〜").grid(row=0, column=6)
        date_to_var = tk.StringVar()
        date_to = ttk.Entry(filter_grid, textvariable=date_to_var, width=12)
        date_to.grid(row=0, column=7, sticky=tk.W, padx=2)

        def apply_filter():
            """フィルターを適用"""
            filtered = []
            keyword = search_var.get().lower()
            account = account_filter_var.get()
            d_from = date_from_var.get()
            d_to = date_to_var.get()

            for d in self.data_list:
                # キーワード検索
                if keyword:
                    searchable = " ".join(str(v).lower() for v in d.values())
                    if keyword not in searchable:
                        continue
                # 勘定科目フィルター
                if account != "すべて" and d.get("勘定科目") != account:
                    continue
                # 日付範囲
                date_str = str(d.get("日付", ""))
                if d_from and date_str < d_from:
                    continue
                if d_to and date_str > d_to:
                    continue
                filtered.append(d)

            refresh_tree_filtered(filtered)

        def reset_filter():
            """フィルターをリセット"""
            search_var.set("")
            account_filter_var.set("すべて")
            date_from_var.set("")
            date_to_var.set("")
            refresh_tree_filtered(self.data_list)

        ttk.Button(filter_grid, text="検索", command=apply_filter).grid(row=0, column=8, padx=10)
        ttk.Button(filter_grid, text="リセット", command=reset_filter).grid(row=0, column=9, padx=5)

        # ツールバー
        toolbar = ttk.Frame(list_window, padding=10)
        toolbar.pack(fill=tk.X)

        ttk.Button(toolbar, text="選択削除",
                   command=lambda: self.delete_selected(tree, list_window),
                   style='Danger.TButton').pack(side=tk.LEFT)

        ttk.Button(toolbar, text="選択編集",
                   command=lambda: self.edit_selected(tree, list_window)).pack(side=tk.LEFT, padx=(10, 0))

        ttk.Button(toolbar, text="添付資料を開く",
                   command=lambda: self.open_receipt(tree)).pack(side=tk.LEFT, padx=(10, 0))

        ttk.Button(toolbar, text="PDF出力",
                   command=self.export_all_pdf).pack(side=tk.RIGHT)
        ttk.Button(toolbar, text="CSV出力",
                   command=self.export_all_csv).pack(side=tk.RIGHT, padx=(0, 10))

        # データテーブル（新フォーマット対応）
        columns = ("日付", "勘定科目", "内容",
                   "金額(税込)", "税区分", "消費税額", "税抜金額", "番号", "合計", "添付")

        tree_container = ttk.Frame(list_window)
        tree_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        tree = ttk.Treeview(tree_container, columns=columns, show="headings", height=18)

        col_widths = [90, 90, 180, 90, 180, 80, 80, 120, 40, 50]
        for col, width in zip(columns, col_widths):
            tree.heading(col, text=col)
            tree.column(col, width=width, anchor=tk.CENTER if col != "内容" else tk.W)

        v_scroll = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=tree.yview)
        h_scroll = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        tree.grid(row=0, column=0, sticky='nsew')
        v_scroll.grid(row=0, column=1, sticky='ns')
        h_scroll.grid(row=1, column=0, sticky='ew')

        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        def refresh_tree_filtered(data):
            """フィルター済みデータでTreeviewを更新（新フォーマット対応）"""
            for item in tree.get_children():
                tree.delete(item)
            for d in data:
                # 添付資料の有無を表示
                attach_path = d.get("添付資料") or d.get("領収書", "")
                attach = "あり" if attach_path else ""
                aggregate = d.get("合計入力", "")

                # 新フォーマットと旧フォーマットの両対応
                total_amount = d.get("金額(税込)") or d.get("税込金額", "")
                tax_category = d.get("税区分") or d.get("消費税区分", "")
                net_amount = d.get("税抜金額", "")

                values = (
                    d.get("日付", ""),
                    d.get("勘定科目", ""),
                    d.get("内容", ""),
                    total_amount,
                    tax_category,
                    d.get("消費税額", ""),
                    net_amount,
                    d.get("インボイス番号", ""),
                    aggregate,
                    attach
                )
                tree.insert("", tk.END, values=values)

        refresh_tree_filtered(self.data_list)

        # ダブルクリックで編集
        tree.bind("<Double-1>", lambda e: self.edit_selected(tree, list_window))

    def edit_selected(self, tree, window):
        """選択した行を編集モードにする（新フォーマット対応）"""
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("選択エラー", "編集する行を選択してください")
            return

        idx = tree.index(selected[0])
        data = self.data_list[idx]

        # フォームに値をセット
        self.date_var.set(data.get("日付", ""))
        self.account_var.set(data.get("勘定科目", ""))
        self.content_var.set(data.get("内容", ""))

        # 新フォーマット: 金額(税込)、旧フォーマット: 税込金額
        total_amount = data.get("金額(税込)") or data.get("税込金額", "")
        self.amount_var.set(str(total_amount))

        # 新フォーマット: 税区分、旧フォーマット: 消費税区分+インボイス区分から変換
        tax_category = data.get("税区分")
        if not tax_category:
            # 旧フォーマットの場合、マッピングして税区分を設定
            old_tax = data.get("消費税区分", "10%")
            old_invoice = data.get("インボイス区分", "適格請求書")
            tax_category = data_migrator.map_to_new_category(old_tax, old_invoice)

        # 税区分をコンボボックスで選択
        if tax_category in self.tax_options:
            self.tax_combo.set(tax_category)
        else:
            self.tax_combo.current(0)

        invoice_num = str(data.get("インボイス番号", ""))
        if invoice_num.startswith("T"):
            invoice_num = invoice_num[1:]
        self.invoice_num_var.set(invoice_num)

        # 添付資料
        attach_path = data.get("添付資料") or data.get("領収書", "")
        self.receipt_path_var.set(attach_path)

        # 合計入力モード
        is_aggregate = data.get("合計入力", "") == "○"
        self.is_aggregate_var.set(is_aggregate)
        self.toggle_aggregate_mode()
        self.receipt_path_var.set(attach_path)

        self.update_tax_amount()

        # 編集モードを設定
        self.edit_index = idx
        self.register_btn.configure(text="更新")
        self.cancel_edit_btn.pack(side=tk.RIGHT, padx=(0, 10))

        window.destroy()
        self.status_var.set(f"編集中: {data.get('内容', '')}")

    def cancel_edit(self):
        """編集モードをキャンセル"""
        self.edit_index = None
        self.register_btn.configure(text="登録")
        self.cancel_edit_btn.pack_forget()
        self.clear_form()
        self.status_var.set("編集をキャンセルしました")

    def open_receipt(self, tree):
        """選択行の添付資料を開く"""
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("選択エラー", "行を選択してください")
            return

        idx = tree.index(selected[0])
        # 新旧フォーマット対応
        receipt_path = self.data_list[idx].get("添付資料") or self.data_list[idx].get("領収書", "")

        if not receipt_path or not os.path.exists(receipt_path):
            messagebox.showinfo("情報", "添付資料がありません")
            return

        os.startfile(receipt_path)

    def refresh_tree(self, tree):
        """Treeviewを更新"""
        for item in tree.get_children():
            tree.delete(item)
        for d in self.data_list:
            receipt = "あり" if d.get("領収書") else ""
            values = list(d.values()) + [receipt] if "領収書" not in d else list(d.values())
            tree.insert("", tk.END, values=values)

    def update_tax_amount(self, event=None):
        """消費税額と税抜金額を自動計算（税込入力方式）"""
        try:
            total_amount = int(self.amount_var.get().replace(",", "")) if self.amount_var.get() else 0
            tax_category = self.tax_var.get()

            if total_amount > 0 and tax_category:
                result = tax_calculator.calculate(total_amount, tax_category)
                self.tax_amount_var.set(f"{result.tax_amount:,}")
                self.net_amount_var.set(f"{result.net_amount:,}")
            else:
                self.tax_amount_var.set("0")
                self.net_amount_var.set("0")
        except (ValueError, Exception):
            self.tax_amount_var.set("0")
            self.net_amount_var.set("0")

    def clear_form(self):
        """入力フォームをクリア"""
        self.content_var.set("")
        self.amount_var.set("")
        self.invoice_num_var.set("")
        self.receipt_path_var.set("")
        self.is_aggregate_var.set(False)
        self.toggle_aggregate_mode()
        self.tax_combo.current(0)  # デフォルト税区分にリセット
        self.update_tax_amount()

    def register_expense(self):
        """経費を登録または更新"""
        if not self.content_var.get().strip():
            messagebox.showwarning("入力エラー", "内容を入力してください")
            return
        if not self.amount_var.get().strip():
            messagebox.showwarning("入力エラー", "金額を入力してください")
            return

        try:
            total_amount = int(self.amount_var.get().replace(",", ""))
        except ValueError:
            messagebox.showwarning("入力エラー", "金額は数値で入力してください")
            return

        if total_amount < 1 or total_amount > 999999999:
            messagebox.showwarning("入力エラー", "金額は1以上999,999,999以下で入力してください")
            return

        # インボイス番号の処理（T自動付与、重複防止、小文字正規化）
        invoice_num = self.invoice_num_var.get().strip()
        if invoice_num:
            # 小文字tを大文字Tに正規化
            invoice_num = invoice_num.upper()
            # Tプレフィックスがあれば除去して数字のみ取得
            if invoice_num.startswith("T"):
                invoice_num = invoice_num[1:]
            invoice_num = ''.join(filter(str.isdigit, invoice_num))
            if len(invoice_num) != 13:
                messagebox.showwarning("入力エラー", "インボイス番号は13桁で入力してください")
                return
            invoice_num = f"T{invoice_num}"
        else:
            invoice_num = ""

        # 税区分と消費税計算（新方式）
        tax_category = self.tax_var.get()
        try:
            result = tax_calculator.calculate(total_amount, tax_category)
            tax_amount = result.tax_amount
            net_amount = result.net_amount
        except ValueError as e:
            messagebox.showwarning("計算エラー", str(e))
            return

        # 領収書のコピー処理
        receipt_path = self.receipt_path_var.get()
        if receipt_path and os.path.exists(receipt_path):
            ext = os.path.splitext(receipt_path)[1].lower()
            # 許可されたファイル形式のチェック
            allowed_ext = ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.pdf', '.xlsx', '.xls', '.csv']
            if ext not in allowed_ext:
                messagebox.showwarning("入力エラー", f"このファイル形式は対応していません: {ext}")
                return
            # ファイルサイズチェック（10MB制限）
            if os.path.getsize(receipt_path) > 10 * 1024 * 1024:
                messagebox.showwarning("入力エラー", "ファイルサイズが10MBを超えています")
                return

            new_name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{self.content_var.get()[:10]}{ext}"
            new_path = os.path.join(self.receipt_dir, new_name)
            try:
                shutil.copy2(receipt_path, new_path)
                receipt_path = new_path
            except Exception:
                pass

        # 合計入力かどうか
        is_aggregate = "○" if self.is_aggregate_var.get() else ""

        # 新フォーマットでデータ作成（使用者は出力時に入力）
        data = {
            "日付": self.date_var.get(),
            "勘定科目": self.account_var.get(),
            "内容": self.content_var.get(),
            "金額(税込)": total_amount,
            "税区分": tax_category,
            "消費税額": tax_amount,
            "税抜金額": net_amount,
            "インボイス番号": invoice_num,
            "合計入力": is_aggregate,
            "添付資料": receipt_path
        }

        if self.edit_index is not None:
            # 更新モード
            self.data_list[self.edit_index] = data
            self.save_all_data()
            self.edit_index = None
            self.register_btn.configure(text="登録")
            self.cancel_edit_btn.pack_forget()
            self.status_var.set(f"更新完了: {data['内容']} - {total_amount:,}円")
        else:
            # 新規登録モード
            self.data_list.insert(0, data)
            self.save_to_csv(data)
            self.status_var.set(f"登録完了: {data['内容']} - {total_amount:,}円")

        self.clear_form()
        self.update_summary()

    def save_to_csv(self, data):
        """CSVファイルに保存"""
        file_exists = os.path.exists(self.csv_file)
        with open(self.csv_file, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=data.keys())
            if not file_exists:
                writer.writeheader()
            writer.writerow(data)

    def load_data(self):
        """CSVからデータを読み込み（旧フォーマット自動変換対応）"""
        self.data_list = []
        if not os.path.exists(self.csv_file):
            return

        try:
            # data_migratorを使用して読み込み（自動変換対応）
            self.data_list, was_migrated = data_migrator.load_and_migrate(self.csv_file)

            if was_migrated:
                # 旧フォーマットから変換された場合、バックアップを作成して新形式で保存
                backup_path = data_migrator.create_backup(self.csv_file, self.backup_dir)
                if backup_path:
                    self.status_var.set(f"旧データを変換しました（バックアップ: {os.path.basename(backup_path)}）")
                # 新フォーマットで保存
                self.save_all_data()

            self.update_summary()
            if not was_migrated:
                self.status_var.set(f"データ読み込み完了: {len(self.data_list)}件")
        except Exception as e:
            messagebox.showerror("エラー", f"データ読み込みエラー: {e}")

    def update_summary(self):
        """集計情報を更新"""
        count = len(self.data_list)
        total = 0
        for data in self.data_list:
            try:
                # 新フォーマット: 金額(税込)、旧フォーマット: 税込金額 に対応
                amount = data.get("金額(税込)") or data.get("税込金額", 0)
                total += int(str(amount).replace(",", ""))
            except Exception:
                pass
        self.total_count_var.set(f"{count:,}")
        self.total_sum_var.set(f"{total:,}")

    def delete_selected(self, tree, window):
        """選択行を削除"""
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("選択エラー", "削除する行を選択してください")
            return

        if messagebox.askyesno("確認", f"{len(selected)}件のデータを削除しますか？"):
            indices_to_delete = []
            for item in selected:
                idx = tree.index(item)
                indices_to_delete.append(idx)

            for idx in sorted(indices_to_delete, reverse=True):
                del self.data_list[idx]

            self.save_all_data()
            self.update_summary()
            self.status_var.set(f"{len(selected)}件削除しました")
            window.destroy()
            self.show_data_list_window()

    def reset_all(self):
        """全データをリセット"""
        if messagebox.askyesno("確認", "全てのデータを削除しますか？\nこの操作は取り消せません。"):
            self.data_list = []
            if os.path.exists(self.csv_file):
                os.remove(self.csv_file)
            self.update_summary()
            self.status_var.set("全データをリセットしました")

    def save_all_data(self):
        """現在のデータを全てCSVに保存（新フォーマット）"""
        # 新フォーマットのカラム
        columns = data_migrator.NEW_FORMAT_HEADERS

        # バックアップを作成してから保存
        data_migrator.create_backup(self.csv_file, self.backup_dir)

        with open(self.csv_file, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns, extrasaction='ignore')
            writer.writeheader()
            writer.writerows(self.data_list)

    # ========== 会計ソフト連携出力 ==========

    def export_accounting(self, software):
        """会計ソフト形式でエクスポート"""
        if not self.data_list:
            messagebox.showinfo("情報", "出力するデータがありません")
            return

        software_names = {"yayoi": "弥生会計", "freee": "freee", "mf": "マネーフォワード"}
        name = software_names.get(software, software)

        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfile=f"keihi_{software}_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not filepath:
            return

        try:
            if software == "yayoi":
                self.export_yayoi(filepath)
            elif software == "freee":
                self.export_freee(filepath)
            elif software == "mf":
                self.export_moneyforward(filepath)

            self.status_var.set(f"{name}形式で出力完了")
            messagebox.showinfo("出力完了", f"{filepath}\n{name}形式で出力しました")
        except Exception as e:
            messagebox.showerror("エラー", f"出力エラー: {e}")

    def export_yayoi(self, filepath):
        """弥生会計形式で出力（8パターン税区分対応）"""
        # 新税区分 → 弥生会計税区分コード マッピング
        YAYOI_TAX_MAP = {
            "10%・適格（インボイス）": "課対仕入10%",
            "10%・区分記載（経過措置80%）": "課対仕入10%（経80）",
            "10%・区分記載（経過措置50%）": "課対仕入10%（経50）",
            "8%（軽減税率）・適格（インボイス）": "課対仕入8%（軽）",
            "8%（軽減税率）・区分記載（経過措置80%）": "課対仕入8%（軽経80）",
            "8%（軽減税率）・区分記載（経過措置50%）": "課対仕入8%（軽経50）",
            "非課税": "非課税仕入",
            "不課税": "対象外",
        }

        columns = ["識別フラグ", "伝票No.", "決算", "取引日付", "借方勘定科目", "借方補助科目",
                   "借方部門", "借方税区分", "借方金額", "借方税金額", "貸方勘定科目", "貸方補助科目",
                   "貸方部門", "貸方税区分", "貸方金額", "貸方税金額", "摘要", "番号", "期日", "タイプ"]

        with open(filepath, "w", newline="", encoding="cp932", errors="replace") as f:
            writer = csv.writer(f)
            writer.writerow(columns)

            for i, d in enumerate(self.data_list, 1):
                # 新フォーマットの税区分を取得
                tax_category = d.get("税区分", "")
                yayoi_tax = YAYOI_TAX_MAP.get(tax_category, "対象外")

                # 金額取得（新旧フォーマット対応）
                net_amount = d.get("税抜金額", 0)
                tax_amount = d.get("消費税額", 0)
                total_amount = d.get("金額(税込)") or d.get("税込金額", 0)

                row = [
                    "2111",  # 識別フラグ（仕訳データ）
                    str(i),
                    "",
                    d.get("日付", "").replace("-", "/"),
                    d.get("勘定科目", ""),
                    "",
                    "",
                    yayoi_tax,
                    str(net_amount),
                    str(tax_amount),
                    "現金",  # 貸方（仮）
                    "",
                    "",
                    "",
                    str(total_amount),
                    "",
                    f"{d.get('内容', '')} {d.get('使用者', '')}",
                    d.get("インボイス番号", ""),
                    "",
                    "0"
                ]
                writer.writerow(row)

    def export_freee(self, filepath):
        """freee形式で出力（8パターン税区分対応）"""
        # 新税区分 → freee税区分コード マッピング
        FREEE_TAX_MAP = {
            "10%・適格（インボイス）": "課対仕入10%",
            "10%・区分記載（経過措置80%）": "課対仕入10%（控80）",
            "10%・区分記載（経過措置50%）": "課対仕入10%（控50）",
            "8%（軽減税率）・適格（インボイス）": "課対仕入8%(軽)",
            "8%（軽減税率）・区分記載（経過措置80%）": "課対仕入8%(軽控80)",
            "8%（軽減税率）・区分記載（経過措置50%）": "課対仕入8%(軽控50)",
            "非課税": "非課税仕入",
            "不課税": "対象外",
        }

        columns = ["取引日", "勘定科目", "税区分", "金額", "取引先", "品目", "メモタグ", "摘要", "決済日", "決済口座", "決済金額"]

        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(columns)

            for d in self.data_list:
                # 新フォーマットの税区分を取得
                tax_category = d.get("税区分", "")
                freee_tax = FREEE_TAX_MAP.get(tax_category, "対象外")

                # 金額取得（新旧フォーマット対応）
                total_amount = d.get("金額(税込)") or d.get("税込金額", 0)

                row = [
                    d.get("日付", ""),
                    d.get("勘定科目", ""),
                    freee_tax,
                    str(total_amount),
                    "",
                    "",
                    "",
                    f"{d.get('内容', '')} [{d.get('使用者', '')}]",
                    "",
                    "",
                    ""
                ]
                writer.writerow(row)

    def export_moneyforward(self, filepath):
        """マネーフォワード形式で出力（8パターン税区分対応）"""
        # 新税区分 → マネーフォワード税区分コード マッピング
        MF_TAX_MAP = {
            "10%・適格（インボイス）": "課税仕入 10%",
            "10%・区分記載（経過措置80%）": "課税仕入 10%(経過80%)",
            "10%・区分記載（経過措置50%）": "課税仕入 10%(経過50%)",
            "8%（軽減税率）・適格（インボイス）": "課税仕入 8%(軽減)",
            "8%（軽減税率）・区分記載（経過措置80%）": "課税仕入 8%(軽減経過80%)",
            "8%（軽減税率）・区分記載（経過措置50%）": "課税仕入 8%(軽減経過50%)",
            "非課税": "非課税仕入",
            "不課税": "不課税",
        }

        columns = ["取引日", "借方勘定科目", "借方税区分", "借方金額", "借方税額",
                   "貸方勘定科目", "貸方税区分", "貸方金額", "貸方税額", "摘要"]

        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(columns)

            for d in self.data_list:
                # 新フォーマットの税区分を取得
                tax_category = d.get("税区分", "")
                mf_tax = MF_TAX_MAP.get(tax_category, "不課税")

                # 金額取得（新旧フォーマット対応）
                net_amount = d.get("税抜金額", 0)
                tax_amount = d.get("消費税額", 0)
                total_amount = d.get("金額(税込)") or d.get("税込金額", 0)

                row = [
                    d.get("日付", ""),
                    d.get("勘定科目", ""),
                    mf_tax,
                    str(net_amount),
                    str(tax_amount),
                    "現金",  # 貸方（仮）
                    "",
                    str(total_amount),
                    "",
                    f"{d.get('内容', '')} {d.get('使用者', '')}"
                ]
                writer.writerow(row)

    # ========== PDF出力機能 ==========

    def generate_pdf(self, filepath, data_list, title="経費仕訳一覧", user_name=""):
        """仕訳形式のPDFを生成"""
        if not PDF_AVAILABLE:
            messagebox.showerror("エラー", "PDF出力にはreportlabが必要です。\n\npip install reportlab")
            return False

        try:
            # 横向き（landscape）で出力して税区分が全て表示されるようにする
            doc = SimpleDocTemplate(filepath, pagesize=landscape(A4),
                                    leftMargin=15*mm, rightMargin=15*mm,
                                    topMargin=15*mm, bottomMargin=15*mm)
            elements = []

            title_style = ParagraphStyle('Title', fontName=PDF_FONT, fontSize=16, alignment=1, spaceAfter=8*mm)
            elements.append(Paragraph(title, title_style))

            date_style = ParagraphStyle('Date', fontName=PDF_FONT, fontSize=10, alignment=2, spaceAfter=5*mm)
            elements.append(Paragraph(f"出力日: {datetime.now().strftime('%Y年%m月%d日 %H:%M')}", date_style))

            if not data_list:
                no_data_style = ParagraphStyle('NoData', fontName=PDF_FONT, fontSize=12, alignment=1)
                elements.append(Paragraph("データがありません", no_data_style))
                doc.build(elements)
                return True

            grouped = {}
            for d in data_list:
                account = str(d.get("勘定科目", "その他"))
                # 新フォーマットの税区分を使用
                tax_category = d.get("税区分", "")
                if not tax_category:
                    # 旧フォーマットの場合
                    tax_type = str(d.get("消費税区分", "10%"))
                    invoice_type = str(d.get("インボイス区分", "適用なし"))
                    tax_category = data_migrator.map_to_new_category(tax_type, invoice_type)

                key = (account, tax_category)
                if key not in grouped:
                    grouped[key] = {"税抜合計": 0, "税額合計": 0, "税込合計": 0, "件数": 0}

                try:
                    tax_excl = int(str(d.get("税抜金額", 0)).replace(",", ""))
                    tax_amt = int(str(d.get("消費税額", 0)).replace(",", ""))
                    # 新旧フォーマット対応
                    tax_incl = d.get("金額(税込)") or d.get("税込金額", 0)
                    tax_incl = int(str(tax_incl).replace(",", ""))
                except Exception:
                    tax_excl = tax_amt = tax_incl = 0

                grouped[key]["税抜合計"] += tax_excl
                grouped[key]["税額合計"] += tax_amt
                grouped[key]["税込合計"] += tax_incl
                grouped[key]["件数"] += 1

            headers = ["勘定科目", "税区分", "税抜金額", "消費税額", "税込金額", "件数"]
            table_data = [headers]

            grand_total_excl = 0
            grand_total_tax = 0
            grand_total_incl = 0
            grand_total_count = 0

            for key in sorted(grouped.keys(), key=lambda x: (x[0], x[1])):
                account, tax_category = key
                data = grouped[key]
                row = [account, tax_category,
                       f"{data['税抜合計']:,}", f"{data['税額合計']:,}",
                       f"{data['税込合計']:,}", str(data['件数'])]
                table_data.append(row)
                grand_total_excl += data['税抜合計']
                grand_total_tax += data['税額合計']
                grand_total_incl += data['税込合計']
                grand_total_count += data['件数']

            table_data.append(["合計", "", f"{grand_total_excl:,}",
                               f"{grand_total_tax:,}", f"{grand_total_incl:,}", str(grand_total_count)])

            # 6列：勘定科目、税区分、税抜金額、消費税額、税込金額、件数
            # 税区分が長いため幅を広げる
            col_widths = [32*mm, 85*mm, 28*mm, 26*mm, 28*mm, 16*mm]
            table = Table(table_data, colWidths=col_widths)

            table.setStyle(TableStyle([
                ('FONTNAME', (0, 0), (-1, -1), PDF_FONT),
                ('FONTSIZE', (0, 0), (-1, -1), 10),
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4F46E5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                ('ALIGN', (0, 1), (2, -1), 'LEFT'),
                ('ALIGN', (3, 1), (-1, -1), 'RIGHT'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#E8EEF4')),
                ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#F9FAFB')]),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
            ]))

            elements.append(table)
            elements.append(Spacer(1, 10*mm))

            note_style = ParagraphStyle('Note', fontName=PDF_FONT, fontSize=9,
                                        textColor=colors.HexColor('#6B7280'))
            elements.append(Paragraph("※ 税区分: インボイス制度に基づく8パターン分類", note_style))

            doc.build(elements)
            return True

        except Exception as e:
            messagebox.showerror("エラー", f"PDF生成エラー: {e}")
            return False

    def show_export_dialog(self, export_type="pdf"):
        """出力設定ダイアログを表示"""
        dialog = tk.Toplevel(self.root)
        dialog.title("出力設定")
        dialog.geometry("400x250")
        dialog.transient(self.root)
        dialog.grab_set()

        # 結果を格納
        result = {"confirmed": False, "user_name": "", "month": "", "filename": ""}

        # 現在の月をデフォルトに
        current_month = datetime.now().month

        frame = ttk.Frame(dialog, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        # 使用者（氏名）
        ttk.Label(frame, text="使用者（氏名）:", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=8)
        user_var = tk.StringVar()
        user_entry = ttk.Entry(frame, textvariable=user_var, width=25)
        user_entry.grid(row=0, column=1, sticky=tk.W, pady=8)

        # 対象月
        ttk.Label(frame, text="対象月:", style='TLabel').grid(row=1, column=0, sticky=tk.W, pady=8)
        month_var = tk.StringVar(value=str(current_month))
        month_combo = ttk.Combobox(frame, textvariable=month_var,
                                   values=[str(i) for i in range(1, 13)], width=5, state="readonly")
        month_combo.grid(row=1, column=1, sticky=tk.W, pady=8)
        ttk.Label(frame, text="月", style='TLabel').grid(row=1, column=2, sticky=tk.W, padx=(5, 0), pady=8)

        # ファイル名
        ttk.Label(frame, text="ファイル名:", style='TLabel').grid(row=2, column=0, sticky=tk.W, pady=8)
        ext = ".pdf" if export_type == "pdf" else ".csv"
        default_filename = f"経費申請_{datetime.now().strftime('%Y%m%d')}"
        filename_var = tk.StringVar(value=default_filename)
        filename_entry = ttk.Entry(frame, textvariable=filename_var, width=25)
        filename_entry.grid(row=2, column=1, sticky=tk.W, pady=8)
        ttk.Label(frame, text=ext, style='TLabel').grid(row=2, column=2, sticky=tk.W, pady=8)

        # ファイル名を自動更新
        def update_filename(*args):
            name = user_var.get().strip()
            month = month_var.get()
            if name and month:
                filename_var.set(f"{name}_{month}月_経費申請")
            elif name:
                filename_var.set(f"{name}_経費申請")
            elif month:
                filename_var.set(f"{month}月_経費申請")

        user_var.trace_add("write", update_filename)
        month_var.trace_add("write", update_filename)

        def on_ok():
            if not user_var.get().strip():
                messagebox.showwarning("入力エラー", "使用者（氏名）を入力してください", parent=dialog)
                return
            result["confirmed"] = True
            result["user_name"] = user_var.get().strip()
            result["month"] = month_var.get()
            result["filename"] = filename_var.get().strip()
            dialog.destroy()

        def on_cancel():
            dialog.destroy()

        # ボタン
        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=3, column=0, columnspan=3, pady=20)

        ttk.Button(btn_frame, text="出力", command=on_ok, style='Primary.TButton').pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="キャンセル", command=on_cancel).pack(side=tk.RIGHT, padx=5)

        # フォーカスを設定
        user_entry.focus_set()

        # ダイアログを中央に配置
        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - dialog.winfo_width()) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        dialog.wait_window()
        return result

    def export_all_pdf(self):
        """全データをPDF出力"""
        if not self.data_list:
            messagebox.showinfo("情報", "出力するデータがありません")
            return

        if not PDF_AVAILABLE:
            messagebox.showerror("エラー", "PDF出力にはreportlabが必要です。\n\npip install reportlab")
            return

        # 出力設定ダイアログを表示
        settings = self.show_export_dialog("pdf")
        if not settings["confirmed"]:
            return

        user_name = settings["user_name"]
        month = settings["month"]
        filename = settings["filename"]

        # タイトルを「氏名 ●月経費申請」形式に
        title = f"{user_name} {month}月経費申請"

        filepath = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile=f"{filename}.pdf"
        )
        if not filepath:
            return

        try:
            if self.generate_pdf(filepath, self.data_list, title, user_name):
                self.status_var.set(f"PDF出力完了: {len(self.data_list)}件")
                messagebox.showinfo("出力完了", f"{filepath}\n{len(self.data_list)}件出力しました")
        except Exception as e:
            messagebox.showerror("エラー", f"PDF出力エラー: {e}")

    def export_all_csv(self):
        """全データをCSV出力（新フォーマット）"""
        if not self.data_list:
            messagebox.showinfo("情報", "出力するデータがありません")
            return

        # 出力設定ダイアログを表示
        settings = self.show_export_dialog("csv")
        if not settings["confirmed"]:
            return

        user_name = settings["user_name"]
        filename = settings["filename"]

        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfile=f"{filename}.csv"
        )
        if not filepath:
            return

        try:
            # 出力用カラム（使用者を含む）
            columns = data_migrator.EXPORT_FORMAT_HEADERS

            # データに使用者を追加して出力
            export_data = []
            for d in self.data_list:
                row = dict(d)
                row["使用者"] = user_name
                export_data.append(row)

            with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=columns, extrasaction='ignore')
                writer.writeheader()
                writer.writerows(export_data)

            self.status_var.set(f"CSV出力完了: {len(self.data_list)}件")
            messagebox.showinfo("出力完了", f"{filepath}\n{len(self.data_list)}件出力しました")
        except Exception as e:
            messagebox.showerror("エラー", f"CSV出力エラー: {e}")

    def import_csv(self):
        """CSVインポート"""
        filepath = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if not filepath:
            return

        try:
            with open(filepath, "r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                count = 0
                for row in reader:
                    self.data_list.append(row)
                    count += 1
            self.save_all_data()
            self.update_summary()
            self.status_var.set(f"インポート完了: {count}件")
        except Exception as e:
            messagebox.showerror("エラー", f"インポートエラー: {e}")

    def show_help(self):
        """ヘルプ表示"""
        help_text = """【経費計上アプリ v4.0 の使い方】

1. 経費入力（税込入力方式）
   - 日付、勘定科目、内容を入力
   - 金額（税込）を入力
   - 税区分を8パターンから選択
   - 消費税額・税抜金額は自動計算
   - 領収書画像/PDFを添付可能
   - 「登録」ボタンで保存

※ 使用者（氏名）はPDF/CSV出力時に入力

2. 税区分（8パターン）
   - 10%・適格（インボイス）
   - 10%・区分記載（経過措置80%/50%）
   - 8%（軽減税率）・適格/区分記載
   - 非課税 / 不課税

3. 合計入力（交通費等の一括登録）
   - 「合計入力」にチェック
   - 合計金額を入力
   - 明細ExcelまたはCSVを添付

4. データ検索・フィルター
   - 「登録データ一覧」でキーワード検索
   - 勘定科目、期間でフィルタリング可能

5. 会計ソフト連携
   - メニュー「会計連携」から各形式で出力
   - 弥生会計 / freee / マネーフォワード対応
   - 8パターン税区分に完全対応
"""
        messagebox.showinfo("使い方", help_text)

    def show_about(self):
        """バージョン情報表示"""
        pdf_status = "利用可能" if PDF_AVAILABLE else "要インストール"
        messagebox.showinfo("バージョン情報",
                            f"経費計上アプリ v4.0\n\n"
                            f"【v4.0 新機能】\n"
                            f"- 税込入力方式に変更\n"
                            f"- 8パターン税区分（インボイス対応）\n"
                            f"- 消費税額・税抜金額の自動計算\n"
                            f"- 旧データ自動変換\n\n"
                            f"【既存機能】\n"
                            f"- 検索・フィルター機能\n"
                            f"- 領収書/Excel添付\n"
                            f"- 合計入力対応\n"
                            f"- データ編集機能\n"
                            f"- 会計ソフト連携（弥生/freee/MF）\n\n"
                            f"PDF出力: {pdf_status}\n\n"
                            f"(C) 2025")


def main():
    root = tk.Tk()
    app = KeihiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
