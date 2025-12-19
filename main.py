# -*- coding: utf-8 -*-
"""
経費計上アプリ（Expense App）v2.0
- モダンUIデザイン
- 消費税選択（10%/8%/非課税/不課税）
- インボイス番号入力
- 勘定科目選択対応
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import csv
import os

# Windows高DPI対応
try:
    from ctypes import windll
    windll.shcore.SetProcessDpiAwareness(1)
except:
    pass


class KeihiApp:
    def __init__(self, root):
        self.root = root
        self.root.title("経費計上アプリ v2.0")
        self.root.geometry("1300x800")
        self.root.minsize(1100, 700)

        # カラースキーム
        self.colors = {
            'primary': '#4F46E5',       # メインの青紫
            'primary_hover': '#4338CA', # ホバー時
            'secondary': '#10B981',     # 成功の緑
            'secondary_hover': '#059669',
            'danger': '#EF4444',        # エラー・削除の赤
            'danger_hover': '#DC2626',
            'warning': '#F59E0B',       # 警告のオレンジ
            'bg_card': '#FFFFFF',       # カード背景
            'bg_light': '#F9FAFB',      # 薄い背景
            'bg_window': '#E8EEF4',     # ウィンドウ背景
            'text_dark': '#1F2937',     # メインテキスト
            'text_medium': '#6B7280',   # サブテキスト
            'text_light': '#9CA3AF',    # 薄いテキスト
            'border': '#E5E7EB',        # ボーダー
            'accent': '#818CF8',        # アクセント
        }

        # ウィンドウ背景色設定
        self.root.configure(bg=self.colors['bg_window'])

        # データ保存先
        self.data_dir = "data"
        self.export_dir = "exports"
        self.csv_file = os.path.join(self.data_dir, "keihi_log.csv")

        # ディレクトリ作成
        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(self.export_dir, exist_ok=True)

        # 勘定科目リスト
        self.account_items = [
            "旅費交通費", "交際費", "会議費", "消耗品費", "通信費",
            "水道光熱費", "新聞図書費", "外注費", "広告宣伝費", "賃借料",
            "保険料", "修繕費", "諸会費", "福利厚生費", "租税公課",
            "支払手数料", "雑費"
        ]

        # 消費税区分
        self.tax_options = ["10%", "8%", "非課税", "不課税"]

        # プロジェクトリスト
        self.projects = ["プロジェクトA", "プロジェクトB", "プロジェクトC", "その他"]

        # 種別リスト
        self.categories = ["交通費", "宿泊費", "飲食費", "備品", "通信", "その他"]

        self.setup_styles()
        self.create_menu()
        self.create_widgets()
        self.load_data()

    def setup_styles(self):
        """カスタムスタイルの設定"""
        self.style = ttk.Style()
        self.style.theme_use('clam')

        # フォント設定
        default_font = ('Yu Gothic UI', 10)
        heading_font = ('Yu Gothic UI', 12, 'bold')
        large_font = ('Yu Gothic UI', 11)

        # フレームスタイル
        self.style.configure('Card.TFrame',
                             background=self.colors['bg_card'])
        self.style.configure('Window.TFrame',
                             background=self.colors['bg_window'])

        # ラベルスタイル
        self.style.configure('TLabel',
                             background=self.colors['bg_card'],
                             foreground=self.colors['text_dark'],
                             font=default_font)
        self.style.configure('Heading.TLabel',
                             background=self.colors['bg_card'],
                             foreground=self.colors['text_dark'],
                             font=heading_font)
        self.style.configure('Window.TLabel',
                             background=self.colors['bg_window'],
                             foreground=self.colors['text_dark'],
                             font=default_font)
        self.style.configure('Status.TLabel',
                             background=self.colors['bg_light'],
                             foreground=self.colors['text_medium'],
                             font=default_font,
                             padding=(10, 5))

        # LabelFrameスタイル
        self.style.configure('Card.TLabelframe',
                             background=self.colors['bg_card'],
                             foreground=self.colors['text_dark'],
                             font=heading_font)
        self.style.configure('Card.TLabelframe.Label',
                             background=self.colors['bg_card'],
                             foreground=self.colors['primary'],
                             font=heading_font)

        # ボタンスタイル - Primary
        self.style.configure('Primary.TButton',
                             background=self.colors['primary'],
                             foreground='white',
                             font=large_font,
                             padding=(20, 10))
        self.style.map('Primary.TButton',
                       background=[('active', self.colors['primary_hover']),
                                   ('pressed', self.colors['primary_hover'])])

        # ボタンスタイル - Success
        self.style.configure('Success.TButton',
                             background=self.colors['secondary'],
                             foreground='white',
                             font=large_font,
                             padding=(15, 8))
        self.style.map('Success.TButton',
                       background=[('active', self.colors['secondary_hover']),
                                   ('pressed', self.colors['secondary_hover'])])

        # ボタンスタイル - Danger
        self.style.configure('Danger.TButton',
                             background=self.colors['danger'],
                             foreground='white',
                             font=default_font,
                             padding=(10, 5))
        self.style.map('Danger.TButton',
                       background=[('active', self.colors['danger_hover']),
                                   ('pressed', self.colors['danger_hover'])])

        # ボタンスタイル - Default
        self.style.configure('TButton',
                             font=default_font,
                             padding=(10, 5))

        # Entryスタイル
        self.style.configure('TEntry',
                             font=default_font,
                             padding=5)

        # Comboboxスタイル
        self.style.configure('TCombobox',
                             font=default_font,
                             padding=5)

        # Treeviewスタイル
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
        file_menu.add_separator()
        file_menu.add_command(label="終了", command=self.root.quit)

        # 編集メニュー
        edit_menu = tk.Menu(menubar, tearoff=0,
                            bg=self.colors['bg_card'],
                            fg=self.colors['text_dark'],
                            font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="編集", menu=edit_menu)
        edit_menu.add_command(label="選択行を削除", command=self.delete_selected)
        edit_menu.add_command(label="全データをリセット", command=self.reset_all)

        # 出力メニュー
        export_menu = tk.Menu(menubar, tearoff=0,
                              bg=self.colors['bg_card'],
                              fg=self.colors['text_dark'],
                              font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="出力", menu=export_menu)
        export_menu.add_command(label="月別CSV出力...", command=self.show_month_export_dialog)
        export_menu.add_command(label="プロジェクト別CSV出力...", command=self.show_project_export_dialog)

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
        # メインコンテナ
        main_container = ttk.Frame(self.root, style='Window.TFrame', padding=15)
        main_container.pack(fill=tk.BOTH, expand=True)

        # ヘッダー
        self.create_header(main_container)

        # コンテンツエリア（左右分割）
        content_frame = ttk.Frame(main_container, style='Window.TFrame')
        content_frame.pack(fill=tk.BOTH, expand=True, pady=(15, 0))

        # 左側：入力エリア
        left_frame = ttk.Frame(content_frame, style='Window.TFrame')
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, padx=(0, 10))

        self.create_input_section(left_frame)
        self.create_summary_section(left_frame)

        # 右側：データ一覧
        right_frame = ttk.Frame(content_frame, style='Window.TFrame')
        right_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.create_data_list_section(right_frame)

        # ステータスバー
        self.create_status_bar()

    def create_header(self, parent):
        """ヘッダーの作成"""
        header_frame = ttk.Frame(parent, style='Card.TFrame', padding=15)
        header_frame.pack(fill=tk.X)

        # タイトル
        title_label = ttk.Label(header_frame,
                                text="経費計上アプリ",
                                style='Heading.TLabel',
                                font=('Yu Gothic UI', 18, 'bold'))
        title_label.pack(side=tk.LEFT)

        # サブタイトル
        subtitle_label = ttk.Label(header_frame,
                                   text="プロジェクト別経費管理・インボイス対応",
                                   style='TLabel',
                                   foreground=self.colors['text_medium'])
        subtitle_label.pack(side=tk.LEFT, padx=(15, 0))

        # 日付表示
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

        # グリッドレイアウト用の内部フレーム
        grid_frame = ttk.Frame(input_frame, style='Card.TFrame')
        grid_frame.pack(fill=tk.X)

        row = 0

        # 日付 & プロジェクト
        ttk.Label(grid_frame, text="日付:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(grid_frame, textvariable=self.date_var, width=15)
        self.date_entry.grid(row=row, column=1, sticky=tk.W, padx=(0, 20), pady=5)

        ttk.Label(grid_frame, text="プロジェクト:", style='TLabel').grid(row=row, column=2, sticky=tk.W, pady=5)
        self.project_var = tk.StringVar()
        self.project_combo = ttk.Combobox(grid_frame, textvariable=self.project_var,
                                          values=self.projects, width=18, state="readonly")
        self.project_combo.grid(row=row, column=3, sticky=tk.W, pady=5)
        self.project_combo.current(0)

        row += 1

        # 使用者 & 勘定科目
        ttk.Label(grid_frame, text="使用者:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.user_var = tk.StringVar()
        self.user_entry = ttk.Entry(grid_frame, textvariable=self.user_var, width=15)
        self.user_entry.grid(row=row, column=1, sticky=tk.W, padx=(0, 20), pady=5)

        ttk.Label(grid_frame, text="勘定科目:", style='TLabel').grid(row=row, column=2, sticky=tk.W, pady=5)
        self.account_var = tk.StringVar()
        self.account_combo = ttk.Combobox(grid_frame, textvariable=self.account_var,
                                          values=self.account_items, width=18, state="readonly")
        self.account_combo.grid(row=row, column=3, sticky=tk.W, pady=5)
        self.account_combo.current(0)

        row += 1

        # 種別 & 内容
        ttk.Label(grid_frame, text="種別:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.category_var = tk.StringVar()
        self.category_combo = ttk.Combobox(grid_frame, textvariable=self.category_var,
                                           values=self.categories, width=13, state="readonly")
        self.category_combo.grid(row=row, column=1, sticky=tk.W, padx=(0, 20), pady=5)
        self.category_combo.current(0)

        ttk.Label(grid_frame, text="内容:", style='TLabel').grid(row=row, column=2, sticky=tk.W, pady=5)
        self.content_var = tk.StringVar()
        self.content_entry = ttk.Entry(grid_frame, textvariable=self.content_var, width=20)
        self.content_entry.grid(row=row, column=3, sticky=tk.W, pady=5)

        row += 1

        # 金額セクション
        amount_frame = ttk.LabelFrame(input_frame,
                                      text=" 金額・消費税",
                                      style='Card.TLabelframe',
                                      padding=10)
        amount_frame.pack(fill=tk.X, pady=(10, 0))

        amount_grid = ttk.Frame(amount_frame, style='Card.TFrame')
        amount_grid.pack(fill=tk.X)

        # 金額(税抜) & 消費税区分
        ttk.Label(amount_grid, text="金額(税抜):", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=5)
        self.amount_var = tk.StringVar()
        self.amount_entry = ttk.Entry(amount_grid, textvariable=self.amount_var, width=12)
        self.amount_entry.grid(row=0, column=1, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円", style='TLabel').grid(row=0, column=2, sticky=tk.W, padx=(5, 20), pady=5)

        ttk.Label(amount_grid, text="消費税区分:", style='TLabel').grid(row=0, column=3, sticky=tk.W, pady=5)
        self.tax_var = tk.StringVar()
        self.tax_combo = ttk.Combobox(amount_grid, textvariable=self.tax_var,
                                      values=self.tax_options, width=10, state="readonly")
        self.tax_combo.grid(row=0, column=4, sticky=tk.W, pady=5)
        self.tax_combo.current(0)
        self.tax_combo.bind("<<ComboboxSelected>>", self.update_tax_amount)

        # 消費税額 & 税込金額（自動計算表示）
        ttk.Label(amount_grid, text="消費税額:", style='TLabel').grid(row=1, column=0, sticky=tk.W, pady=5)
        self.tax_amount_var = tk.StringVar(value="0")
        tax_amount_display = ttk.Label(amount_grid, textvariable=self.tax_amount_var,
                                       style='TLabel', width=10,
                                       background=self.colors['bg_light'],
                                       relief='sunken', anchor='e')
        tax_amount_display.grid(row=1, column=1, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円", style='TLabel').grid(row=1, column=2, sticky=tk.W, padx=(5, 20), pady=5)

        ttk.Label(amount_grid, text="税込金額:", style='TLabel',
                  font=('Yu Gothic UI', 10, 'bold')).grid(row=1, column=3, sticky=tk.W, pady=5)
        self.total_amount_var = tk.StringVar(value="0")
        total_display = ttk.Label(amount_grid, textvariable=self.total_amount_var,
                                  style='TLabel', width=12,
                                  font=('Yu Gothic UI', 12, 'bold'),
                                  foreground=self.colors['primary'],
                                  background=self.colors['bg_light'],
                                  relief='sunken', anchor='e')
        total_display.grid(row=1, column=4, sticky=tk.W, pady=5)
        ttk.Label(amount_grid, text="円", style='TLabel').grid(row=1, column=5, sticky=tk.W, padx=(5, 0), pady=5)

        # 金額入力時に自動計算
        self.amount_var.trace_add("write", lambda *args: self.update_tax_amount())

        # インボイスセクション
        invoice_frame = ttk.LabelFrame(input_frame,
                                       text=" インボイス情報",
                                       style='Card.TLabelframe',
                                       padding=10)
        invoice_frame.pack(fill=tk.X, pady=(10, 0))

        invoice_grid = ttk.Frame(invoice_frame, style='Card.TFrame')
        invoice_grid.pack(fill=tk.X)

        ttk.Label(invoice_grid, text="インボイス区分:", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=5)
        self.invoice_type_var = tk.StringVar()
        self.invoice_type_combo = ttk.Combobox(invoice_grid, textvariable=self.invoice_type_var,
                                               values=["適格請求書", "区分記載請求書", "適用なし"],
                                               width=15, state="readonly")
        self.invoice_type_combo.grid(row=0, column=1, sticky=tk.W, padx=(0, 20), pady=5)
        self.invoice_type_combo.current(0)

        ttk.Label(invoice_grid, text="インボイス番号:", style='TLabel').grid(row=0, column=2, sticky=tk.W, pady=5)
        self.invoice_num_var = tk.StringVar()
        self.invoice_entry = ttk.Entry(invoice_grid, textvariable=self.invoice_num_var, width=18)
        self.invoice_entry.grid(row=0, column=3, sticky=tk.W, pady=5)
        ttk.Label(invoice_grid, text="(T+13桁)", style='TLabel',
                  foreground=self.colors['text_light']).grid(row=0, column=4, sticky=tk.W, padx=(5, 0), pady=5)

        # 登録ボタン
        btn_frame = ttk.Frame(input_frame, style='Card.TFrame')
        btn_frame.pack(fill=tk.X, pady=(15, 0))

        register_btn = ttk.Button(btn_frame, text="登録",
                                  command=self.register_expense,
                                  style='Primary.TButton')
        register_btn.pack(side=tk.RIGHT)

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

        # 集計表示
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

    def create_data_list_section(self, parent):
        """データ一覧セクションの作成"""
        list_frame = ttk.LabelFrame(parent,
                                    text=" 登録データ一覧",
                                    style='Card.TLabelframe',
                                    padding=15)
        list_frame.pack(fill=tk.BOTH, expand=True)

        # ツールバー
        toolbar = ttk.Frame(list_frame, style='Card.TFrame')
        toolbar.pack(fill=tk.X, pady=(0, 10))

        ttk.Button(toolbar, text="選択削除",
                   command=self.delete_selected,
                   style='Danger.TButton').pack(side=tk.LEFT)

        ttk.Button(toolbar, text="月別出力",
                   command=self.show_month_export_dialog).pack(side=tk.RIGHT)
        ttk.Button(toolbar, text="プロジェクト別出力",
                   command=self.show_project_export_dialog).pack(side=tk.RIGHT, padx=(0, 10))

        # Treeview
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "税区分", "消費税", "税込金額", "インボイス区分", "番号")

        tree_container = ttk.Frame(list_frame, style='Card.TFrame')
        tree_container.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(tree_container, columns=columns, show="headings", height=18)

        # カラム設定
        col_widths = [90, 110, 70, 90, 60, 120, 80, 60, 70, 90, 90, 110]
        for col, width in zip(columns, col_widths):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, anchor=tk.CENTER if col != "内容" else tk.W)

        # スクロールバー
        v_scroll = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        # グリッド配置
        self.tree.grid(row=0, column=0, sticky='nsew')
        v_scroll.grid(row=0, column=1, sticky='ns')
        h_scroll.grid(row=1, column=0, sticky='ew')

        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

    def create_status_bar(self):
        """ステータスバーの作成"""
        self.status_var = tk.StringVar(value="準備完了")
        status_bar = ttk.Label(self.root, textvariable=self.status_var,
                               style='Status.TLabel', anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    # ========== 機能メソッド ==========

    def update_tax_amount(self, event=None):
        """消費税額と税込金額を自動計算"""
        try:
            amount = int(self.amount_var.get().replace(",", "")) if self.amount_var.get() else 0
            tax_type = self.tax_var.get()

            if tax_type == "10%":
                tax = int(amount * 0.10)
            elif tax_type == "8%":
                tax = int(amount * 0.08)
            else:
                tax = 0

            total = amount + tax
            self.tax_amount_var.set(f"{tax:,}")
            self.total_amount_var.set(f"{total:,}")
        except ValueError:
            self.tax_amount_var.set("0")
            self.total_amount_var.set("0")

    def clear_form(self):
        """入力フォームをクリア"""
        self.content_var.set("")
        self.amount_var.set("")
        self.invoice_num_var.set("")
        self.update_tax_amount()

    def register_expense(self):
        """経費を登録"""
        if not self.user_var.get().strip():
            messagebox.showwarning("入力エラー", "使用者を入力してください")
            return
        if not self.content_var.get().strip():
            messagebox.showwarning("入力エラー", "内容を入力してください")
            return
        if not self.amount_var.get().strip():
            messagebox.showwarning("入力エラー", "金額を入力してください")
            return

        try:
            amount = int(self.amount_var.get().replace(",", ""))
        except ValueError:
            messagebox.showwarning("入力エラー", "金額は数値で入力してください")
            return

        tax_type = self.tax_var.get()
        if tax_type == "10%":
            tax = int(amount * 0.10)
        elif tax_type == "8%":
            tax = int(amount * 0.08)
        else:
            tax = 0
        total = amount + tax

        data = {
            "日付": self.date_var.get(),
            "プロジェクト": self.project_var.get(),
            "使用者": self.user_var.get(),
            "勘定科目": self.account_var.get(),
            "種別": self.category_var.get(),
            "内容": self.content_var.get(),
            "税抜金額": amount,
            "消費税区分": tax_type,
            "消費税額": tax,
            "税込金額": total,
            "インボイス区分": self.invoice_type_var.get(),
            "インボイス番号": self.invoice_num_var.get()
        }

        self.save_to_csv(data)
        self.tree.insert("", 0, values=tuple(data.values()))
        self.clear_form()
        self.update_summary()
        self.status_var.set(f"登録完了: {data['内容']} - {total:,}円")

    def save_to_csv(self, data):
        """CSVファイルに保存"""
        file_exists = os.path.exists(self.csv_file)
        with open(self.csv_file, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=data.keys())
            if not file_exists:
                writer.writeheader()
            writer.writerow(data)

    def load_data(self):
        """CSVからデータを読み込み"""
        if not os.path.exists(self.csv_file):
            return

        try:
            with open(self.csv_file, "r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    self.tree.insert("", tk.END, values=tuple(row.values()))
            self.update_summary()
            self.status_var.set(f"データ読み込み完了: {len(self.tree.get_children())}件")
        except Exception as e:
            messagebox.showerror("エラー", f"データ読み込みエラー: {e}")

    def update_summary(self):
        """集計情報を更新"""
        items = self.tree.get_children()
        count = len(items)
        total = 0
        for item in items:
            values = self.tree.item(item)["values"]
            try:
                total += int(str(values[9]).replace(",", ""))
            except:
                pass
        self.total_count_var.set(f"{count:,}")
        self.total_sum_var.set(f"{total:,}")

    def delete_selected(self):
        """選択行を削除"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("選択エラー", "削除する行を選択してください")
            return

        if messagebox.askyesno("確認", f"{len(selected)}件のデータを削除しますか？"):
            for item in selected:
                self.tree.delete(item)
            self.save_all_data()
            self.update_summary()
            self.status_var.set(f"{len(selected)}件削除しました")

    def reset_all(self):
        """全データをリセット"""
        if messagebox.askyesno("確認", "全てのデータを削除しますか？\nこの操作は取り消せません。"):
            for item in self.tree.get_children():
                self.tree.delete(item)
            if os.path.exists(self.csv_file):
                os.remove(self.csv_file)
            self.update_summary()
            self.status_var.set("全データをリセットしました")

    def save_all_data(self):
        """現在の表示データを全てCSVに保存"""
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
        data_list = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            data_list.append(dict(zip(columns, values)))

        with open(self.csv_file, "w", newline="", encoding="utf-8-sig") as f:
            if data_list:
                writer = csv.DictWriter(f, fieldnames=columns)
                writer.writeheader()
                writer.writerows(data_list)

    # ========== エクスポート機能 ==========

    def show_month_export_dialog(self):
        """月別出力ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("月別CSV出力")
        dialog.geometry("300x150")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="出力する月を選択:").pack(pady=10)
        month_var = tk.StringVar()
        month_combo = ttk.Combobox(dialog, textvariable=month_var,
                                   values=[f"{i}月" for i in range(1, 13)],
                                   state="readonly", width=10)
        month_combo.pack(pady=5)
        month_combo.current(datetime.now().month - 1)

        def do_export():
            self.export_by_month(month_var.get())
            dialog.destroy()

        ttk.Button(dialog, text="出力", command=do_export,
                   style='Primary.TButton').pack(pady=15)

    def show_project_export_dialog(self):
        """プロジェクト別出力ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("プロジェクト別CSV出力")
        dialog.geometry("300x150")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="出力するプロジェクトを選択:").pack(pady=10)
        project_var = tk.StringVar()
        project_combo = ttk.Combobox(dialog, textvariable=project_var,
                                     values=self.projects,
                                     state="readonly", width=15)
        project_combo.pack(pady=5)
        project_combo.current(0)

        def do_export():
            self.export_by_project(project_var.get())
            dialog.destroy()

        ttk.Button(dialog, text="出力", command=do_export,
                   style='Primary.TButton').pack(pady=15)

    def export_by_month(self, month_str):
        """月別CSV出力"""
        month = month_str.replace("月", "")
        month_pattern = f"-{int(month):02d}-"

        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
        export_data = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if month_pattern in str(values[0]):
                export_data.append(dict(zip(columns, values)))

        if not export_data:
            messagebox.showinfo("情報", f"{month}月のデータがありません")
            return

        filename = os.path.join(self.export_dir, f"keihi_{datetime.now().year}_{int(month):02d}.csv")
        with open(filename, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(export_data)

        self.status_var.set(f"出力完了: {filename} ({len(export_data)}件)")
        messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")

    def export_by_project(self, project):
        """プロジェクト別CSV出力"""
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
        export_data = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if values[1] == project:
                export_data.append(dict(zip(columns, values)))

        if not export_data:
            messagebox.showinfo("情報", f"{project}のデータがありません")
            return

        safe_name = project.replace("/", "_").replace("\\", "_")
        filename = os.path.join(self.export_dir, f"keihi_{safe_name}.csv")
        with open(filename, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(export_data)

        self.status_var.set(f"出力完了: {filename} ({len(export_data)}件)")
        messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")

    def export_all_csv(self):
        """全データをCSV出力"""
        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfilename=f"keihi_all_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not filepath:
            return

        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
        data_list = []
        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            data_list.append(dict(zip(columns, values)))

        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(data_list)

        self.status_var.set(f"全データ出力完了: {len(data_list)}件")
        messagebox.showinfo("出力完了", f"{filepath}\n{len(data_list)}件出力しました")

    def import_csv(self):
        """CSVインポート"""
        filepath = filedialog.askopenfilename(
            filetypes=[("CSV files", "*.csv")]
        )
        if not filepath:
            return

        try:
            with open(filepath, "r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                count = 0
                for row in reader:
                    self.tree.insert("", tk.END, values=tuple(row.values()))
                    count += 1
            self.save_all_data()
            self.update_summary()
            self.status_var.set(f"インポート完了: {count}件")
        except Exception as e:
            messagebox.showerror("エラー", f"インポートエラー: {e}")

    # ========== ヘルプ機能 ==========

    def show_help(self):
        """ヘルプ表示"""
        help_text = """【経費計上アプリの使い方】

1. 経費入力
   - 日付、プロジェクト、使用者を入力
   - 勘定科目・種別を選択
   - 金額を入力（税抜）
   - 消費税区分を選択（10%/8%/非課税/不課税）
   - インボイス情報を入力（任意）
   - 「登録」ボタンで保存

2. データ管理
   - 一覧から行を選択して削除可能
   - 編集メニューから全リセット可能

3. CSV出力
   - 月別/プロジェクト別で出力可能
   - ファイルメニューから全データ出力可能

4. 消費税区分
   - 10%: 標準税率（令和元年10月〜）
   - 8%: 軽減税率（飲食料品等）
   - 非課税: 土地・有価証券等
   - 不課税: 給与・寄付金等
"""
        messagebox.showinfo("使い方", help_text)

    def show_about(self):
        """バージョン情報表示"""
        messagebox.showinfo("バージョン情報",
                            "経費計上アプリ v2.0\n\n"
                            "機能:\n"
                            "- 消費税区分選択（10%/8%/非課税/不課税）\n"
                            "- インボイス番号管理\n"
                            "- 勘定科目選択\n"
                            "- CSV出力（月別/プロジェクト別）\n\n"
                            "(C) 2024")


def main():
    root = tk.Tk()
    app = KeihiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
