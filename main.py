# -*- coding: utf-8 -*-
"""
経費計上アプリ（Expense App）v2.2
- モダンUIデザイン
- 消費税選択（10%/8%/非課税/不課税）
- インボイス番号入力（13桁のみ、Tは自動付与）
- 勘定科目選択対応
- データ一覧は別ウィンドウで表示
- CSV/PDF出力対応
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

# PDF出力用（オプション）
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    # 日本語フォント登録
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
        self.root.title("経費計上アプリ v2.2")
        self.root.geometry("550x650")
        self.root.minsize(500, 600)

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

        # データ保存先
        self.data_dir = "data"
        self.export_dir = "exports"
        self.csv_file = os.path.join(self.data_dir, "keihi_log.csv")

        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(self.export_dir, exist_ok=True)

        # 内部データリスト
        self.data_list = []

        # 勘定科目リスト
        self.account_items = [
            "旅費交通費", "交際費", "会議費", "消耗品費", "通信費",
            "水道光熱費", "新聞図書費", "外注費", "広告宣伝費", "賃借料",
            "保険料", "修繕費", "諸会費", "福利厚生費", "租税公課",
            "支払手数料", "雑費"
        ]

        self.tax_options = ["10%", "8%", "非課税", "不課税"]
        self.projects = ["プロジェクトA", "プロジェクトB", "プロジェクトC", "その他"]
        self.categories = ["交通費", "宿泊費", "飲食費", "備品", "通信", "その他"]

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

        # 出力メニュー
        export_menu = tk.Menu(menubar, tearoff=0,
                              bg=self.colors['bg_card'],
                              fg=self.colors['text_dark'],
                              font=('Yu Gothic UI', 10))
        menubar.add_cascade(label="出力", menu=export_menu)
        export_menu.add_command(label="月別出力...", command=self.show_month_export_dialog)
        export_menu.add_command(label="プロジェクト別出力...", command=self.show_project_export_dialog)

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

        # 日付 & プロジェクト
        ttk.Label(grid_frame, text="日付:", style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=5)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(grid_frame, textvariable=self.date_var, width=15)
        self.date_entry.grid(row=row, column=1, sticky=tk.W, padx=(0, 20), pady=5)

        ttk.Label(grid_frame, text="プロジェクト:", style='TLabel').grid(row=row, column=2, sticky=tk.W, pady=5)
        self.project_var = tk.StringVar()
        self.project_combo = ttk.Combobox(grid_frame, textvariable=self.project_var,
                                          values=self.projects, width=15, state="readonly")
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
                                          values=self.account_items, width=15, state="readonly")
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
        self.content_entry = ttk.Entry(grid_frame, textvariable=self.content_var, width=17)
        self.content_entry.grid(row=row, column=3, sticky=tk.W, pady=5)

        # 金額セクション
        amount_frame = ttk.LabelFrame(input_frame,
                                      text=" 金額・消費税",
                                      style='Card.TLabelframe',
                                      padding=10)
        amount_frame.pack(fill=tk.X, pady=(10, 0))

        amount_grid = ttk.Frame(amount_frame, style='Card.TFrame')
        amount_grid.pack(fill=tk.X)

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

        # T + 番号入力欄
        invoice_num_frame = ttk.Frame(invoice_grid, style='Card.TFrame')
        invoice_num_frame.grid(row=0, column=3, sticky=tk.W, pady=5)

        ttk.Label(invoice_num_frame, text="T", style='TLabel',
                  font=('Yu Gothic UI', 10, 'bold')).pack(side=tk.LEFT)
        self.invoice_num_var = tk.StringVar()
        self.invoice_entry = ttk.Entry(invoice_num_frame, textvariable=self.invoice_num_var, width=15)
        self.invoice_entry.pack(side=tk.LEFT, padx=(2, 0))

        ttk.Label(invoice_grid, text="(13桁)", style='TLabel',
                  foreground=self.colors['text_light']).grid(row=0, column=4, sticky=tk.W, padx=(5, 0), pady=5)

        # ボタン
        btn_frame = ttk.Frame(input_frame, style='Card.TFrame')
        btn_frame.pack(fill=tk.X, pady=(15, 0))

        ttk.Button(btn_frame, text="登録データ一覧",
                   command=self.show_data_list_window).pack(side=tk.LEFT)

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

    def show_data_list_window(self):
        """データ一覧ウィンドウを表示"""
        list_window = tk.Toplevel(self.root)
        list_window.title("登録データ一覧")
        list_window.geometry("1200x500")
        list_window.transient(self.root)

        toolbar = ttk.Frame(list_window, padding=10)
        toolbar.pack(fill=tk.X)

        ttk.Button(toolbar, text="選択削除",
                   command=lambda: self.delete_selected(tree, list_window),
                   style='Danger.TButton').pack(side=tk.LEFT)

        ttk.Button(toolbar, text="更新",
                   command=lambda: self.refresh_tree(tree)).pack(side=tk.LEFT, padx=(10, 0))

        ttk.Button(toolbar, text="PDF出力",
                   command=self.export_all_pdf).pack(side=tk.RIGHT)
        ttk.Button(toolbar, text="CSV出力",
                   command=self.export_all_csv).pack(side=tk.RIGHT, padx=(0, 10))

        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "税区分", "消費税", "税込金額", "インボイス区分", "番号")

        tree_container = ttk.Frame(list_window)
        tree_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        tree = ttk.Treeview(tree_container, columns=columns, show="headings", height=18)

        col_widths = [90, 110, 70, 90, 60, 150, 80, 60, 70, 90, 100, 140]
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

        self.refresh_tree(tree)

    def refresh_tree(self, tree):
        """Treeviewを更新"""
        for item in tree.get_children():
            tree.delete(item)
        for data in self.data_list:
            tree.insert("", tk.END, values=tuple(data.values()))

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

        invoice_num = self.invoice_num_var.get().strip()
        if invoice_num:
            invoice_num = ''.join(filter(str.isdigit, invoice_num))
            if len(invoice_num) != 13:
                messagebox.showwarning("入力エラー", "インボイス番号は13桁で入力してください")
                return
            invoice_num = f"T{invoice_num}"
        else:
            invoice_num = ""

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
            "インボイス番号": invoice_num
        }

        self.data_list.insert(0, data)
        self.save_to_csv(data)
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
        self.data_list = []
        if not os.path.exists(self.csv_file):
            return

        try:
            with open(self.csv_file, "r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    self.data_list.append(row)
            self.update_summary()
            self.status_var.set(f"データ読み込み完了: {len(self.data_list)}件")
        except Exception as e:
            messagebox.showerror("エラー", f"データ読み込みエラー: {e}")

    def update_summary(self):
        """集計情報を更新"""
        count = len(self.data_list)
        total = 0
        for data in self.data_list:
            try:
                total += int(str(data.get("税込金額", 0)).replace(",", ""))
            except:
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
            self.refresh_tree(tree)
            self.update_summary()
            self.status_var.set(f"{len(selected)}件削除しました")

    def reset_all(self):
        """全データをリセット"""
        if messagebox.askyesno("確認", "全てのデータを削除しますか？\nこの操作は取り消せません。"):
            self.data_list = []
            if os.path.exists(self.csv_file):
                os.remove(self.csv_file)
            self.update_summary()
            self.status_var.set("全データをリセットしました")

    def save_all_data(self):
        """現在のデータを全てCSVに保存"""
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")

        with open(self.csv_file, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(self.data_list)

    # ========== PDF出力機能 ==========

    def generate_pdf(self, filepath, data_list, title="経費一覧"):
        """PDFを生成"""
        if not PDF_AVAILABLE:
            messagebox.showerror("エラー", "PDF出力にはreportlabが必要です。\n\npip install reportlab\n\nを実行してください。")
            return False

        try:
            doc = SimpleDocTemplate(filepath, pagesize=landscape(A4),
                                    leftMargin=15*mm, rightMargin=15*mm,
                                    topMargin=15*mm, bottomMargin=15*mm)
            elements = []

            # タイトル
            title_style = ParagraphStyle(
                'Title',
                fontName=PDF_FONT,
                fontSize=16,
                alignment=1,
                spaceAfter=10*mm
            )
            elements.append(Paragraph(title, title_style))

            # 出力日時
            date_style = ParagraphStyle(
                'Date',
                fontName=PDF_FONT,
                fontSize=10,
                alignment=2,
                spaceAfter=5*mm
            )
            elements.append(Paragraph(f"出力日: {datetime.now().strftime('%Y年%m月%d日 %H:%M')}", date_style))

            # データがない場合
            if not data_list:
                no_data_style = ParagraphStyle('NoData', fontName=PDF_FONT, fontSize=12, alignment=1)
                elements.append(Paragraph("データがありません", no_data_style))
                doc.build(elements)
                return True

            # テーブルデータ
            headers = ["日付", "PJ", "使用者", "科目", "種別", "内容", "税抜", "税区分", "税額", "税込", "Invoice"]
            table_data = [headers]

            total_amount = 0
            for d in data_list:
                row = [
                    str(d.get("日付", ""))[:10],
                    str(d.get("プロジェクト", ""))[:8],
                    str(d.get("使用者", ""))[:6],
                    str(d.get("勘定科目", ""))[:6],
                    str(d.get("種別", ""))[:4],
                    str(d.get("内容", ""))[:12],
                    f"{int(str(d.get('税抜金額', 0)).replace(',', '')):,}",
                    str(d.get("消費税区分", "")),
                    f"{int(str(d.get('消費税額', 0)).replace(',', '')):,}",
                    f"{int(str(d.get('税込金額', 0)).replace(',', '')):,}",
                    str(d.get("インボイス番号", ""))[:15]
                ]
                table_data.append(row)
                try:
                    total_amount += int(str(d.get("税込金額", 0)).replace(",", ""))
                except:
                    pass

            # 合計行
            table_data.append(["", "", "", "", "", "合計", "", "", "", f"{total_amount:,}", ""])

            # テーブル作成
            col_widths = [22*mm, 20*mm, 18*mm, 18*mm, 14*mm, 35*mm, 22*mm, 18*mm, 18*mm, 25*mm, 38*mm]
            table = Table(table_data, colWidths=col_widths)

            table.setStyle(TableStyle([
                ('FONTNAME', (0, 0), (-1, -1), PDF_FONT),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4F46E5')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('ALIGN', (5, 1), (5, -1), 'LEFT'),
                ('ALIGN', (6, 1), (6, -1), 'RIGHT'),
                ('ALIGN', (8, 1), (8, -1), 'RIGHT'),
                ('ALIGN', (9, 1), (9, -1), 'RIGHT'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#E8EEF4')),
                ('FONTNAME', (0, -1), (-1, -1), PDF_FONT),
                ('FONTSIZE', (0, -1), (-1, -1), 9),
                ('ROWBACKGROUNDS', (0, 1), (-1, -2), [colors.white, colors.HexColor('#F9FAFB')]),
            ]))

            elements.append(table)
            elements.append(Spacer(1, 10*mm))

            # 件数
            count_style = ParagraphStyle('Count', fontName=PDF_FONT, fontSize=10, alignment=2)
            elements.append(Paragraph(f"合計: {len(data_list)}件 / {total_amount:,}円", count_style))

            doc.build(elements)
            return True

        except Exception as e:
            messagebox.showerror("エラー", f"PDF生成エラー: {e}")
            return False

    def export_all_pdf(self):
        """全データをPDF出力"""
        if not self.data_list:
            messagebox.showinfo("情報", "出力するデータがありません")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfilename=f"keihi_all_{datetime.now().strftime('%Y%m%d')}.pdf"
        )
        if not filepath:
            return

        if self.generate_pdf(filepath, self.data_list, "経費一覧（全データ）"):
            self.status_var.set(f"PDF出力完了: {len(self.data_list)}件")
            messagebox.showinfo("出力完了", f"{filepath}\n{len(self.data_list)}件出力しました")

    # ========== エクスポート機能 ==========

    def show_month_export_dialog(self):
        """月別出力ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("月別出力")
        dialog.geometry("320x200")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="出力する月を選択:").pack(pady=10)
        month_var = tk.StringVar()
        month_combo = ttk.Combobox(dialog, textvariable=month_var,
                                   values=[f"{i}月" for i in range(1, 13)],
                                   state="readonly", width=10)
        month_combo.pack(pady=5)
        month_combo.current(datetime.now().month - 1)

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=15)

        def do_csv():
            self.export_by_month(month_var.get(), "csv")
            dialog.destroy()

        def do_pdf():
            self.export_by_month(month_var.get(), "pdf")
            dialog.destroy()

        ttk.Button(btn_frame, text="CSV出力", command=do_csv).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="PDF出力", command=do_pdf, style='Primary.TButton').pack(side=tk.LEFT, padx=5)

    def show_project_export_dialog(self):
        """プロジェクト別出力ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("プロジェクト別出力")
        dialog.geometry("320x200")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="出力するプロジェクトを選択:").pack(pady=10)
        project_var = tk.StringVar()
        project_combo = ttk.Combobox(dialog, textvariable=project_var,
                                     values=self.projects,
                                     state="readonly", width=15)
        project_combo.pack(pady=5)
        project_combo.current(0)

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=15)

        def do_csv():
            self.export_by_project(project_var.get(), "csv")
            dialog.destroy()

        def do_pdf():
            self.export_by_project(project_var.get(), "pdf")
            dialog.destroy()

        ttk.Button(btn_frame, text="CSV出力", command=do_csv).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="PDF出力", command=do_pdf, style='Primary.TButton').pack(side=tk.LEFT, padx=5)

    def export_by_month(self, month_str, format_type="csv"):
        """月別出力"""
        month = month_str.replace("月", "")
        month_pattern = f"-{int(month):02d}-"

        export_data = [d for d in self.data_list if month_pattern in str(d.get("日付", ""))]

        if not export_data:
            messagebox.showinfo("情報", f"{month}月のデータがありません")
            return

        base_filename = f"keihi_{datetime.now().year}_{int(month):02d}"

        if format_type == "pdf":
            filename = os.path.join(self.export_dir, f"{base_filename}.pdf")
            if self.generate_pdf(filename, export_data, f"経費一覧（{month}月）"):
                self.status_var.set(f"PDF出力完了: {filename} ({len(export_data)}件)")
                messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")
        else:
            filename = os.path.join(self.export_dir, f"{base_filename}.csv")
            columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                       "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
            with open(filename, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=columns)
                writer.writeheader()
                writer.writerows(export_data)
            self.status_var.set(f"CSV出力完了: {filename} ({len(export_data)}件)")
            messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")

    def export_by_project(self, project, format_type="csv"):
        """プロジェクト別出力"""
        export_data = [d for d in self.data_list if d.get("プロジェクト") == project]

        if not export_data:
            messagebox.showinfo("情報", f"{project}のデータがありません")
            return

        safe_name = project.replace("/", "_").replace("\\", "_")
        base_filename = f"keihi_{safe_name}"

        if format_type == "pdf":
            filename = os.path.join(self.export_dir, f"{base_filename}.pdf")
            if self.generate_pdf(filename, export_data, f"経費一覧（{project}）"):
                self.status_var.set(f"PDF出力完了: {filename} ({len(export_data)}件)")
                messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")
        else:
            filename = os.path.join(self.export_dir, f"{base_filename}.csv")
            columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                       "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
            with open(filename, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=columns)
                writer.writeheader()
                writer.writerows(export_data)
            self.status_var.set(f"CSV出力完了: {filename} ({len(export_data)}件)")
            messagebox.showinfo("出力完了", f"{filename}\n{len(export_data)}件出力しました")

    def export_all_csv(self):
        """全データをCSV出力"""
        if not self.data_list:
            messagebox.showinfo("情報", "出力するデータがありません")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfilename=f"keihi_all_{datetime.now().strftime('%Y%m%d')}.csv"
        )
        if not filepath:
            return

        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")

        with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns)
            writer.writeheader()
            writer.writerows(self.data_list)

        self.status_var.set(f"CSV出力完了: {len(self.data_list)}件")
        messagebox.showinfo("出力完了", f"{filepath}\n{len(self.data_list)}件出力しました")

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
                    self.data_list.append(row)
                    count += 1
            self.save_all_data()
            self.update_summary()
            self.status_var.set(f"インポート完了: {count}件")
        except Exception as e:
            messagebox.showerror("エラー", f"インポートエラー: {e}")

    def show_help(self):
        """ヘルプ表示"""
        help_text = """【経費計上アプリの使い方】

1. 経費入力
   - 日付、プロジェクト、使用者を入力
   - 勘定科目・種別を選択
   - 金額を入力（税抜）
   - 消費税区分を選択
   - インボイス番号は13桁のみ入力（Tは自動付与）
   - 「登録」ボタンで保存

2. データ確認
   - 「登録データ一覧」ボタンで別ウィンドウ表示

3. 出力
   - CSV/PDF形式で出力可能
   - 月別/プロジェクト別で出力可能
"""
        messagebox.showinfo("使い方", help_text)

    def show_about(self):
        """バージョン情報表示"""
        pdf_status = "利用可能" if PDF_AVAILABLE else "要インストール (pip install reportlab)"
        messagebox.showinfo("バージョン情報",
                            f"経費計上アプリ v2.2\n\n"
                            f"機能:\n"
                            f"- 消費税区分選択（10%/8%/非課税/不課税）\n"
                            f"- インボイス番号管理（T自動付与）\n"
                            f"- 勘定科目選択\n"
                            f"- CSV/PDF出力\n\n"
                            f"PDF出力: {pdf_status}\n\n"
                            f"(C) 2024")


def main():
    root = tk.Tk()
    app = KeihiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
