# -*- coding: utf-8 -*-
"""
経費計上アプリ（keihi_app）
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
        self.root.title("経費計上アプリ")
        self.root.geometry("1200x700")
        self.root.minsize(1000, 600)

        # データ保存先
        self.data_dir = "data"
        self.export_dir = "exports"
        self.csv_file = os.path.join(self.data_dir, "keihi_log.csv")

        # ディレクトリ作成
        os.makedirs(self.data_dir, exist_ok=True)
        os.makedirs(self.export_dir, exist_ok=True)

        # 勘定科目リスト
        self.account_items = [
            "旅費交通費",
            "交際費",
            "会議費",
            "消耗品費",
            "通信費",
            "水道光熱費",
            "新聞図書費",
            "外注費",
            "広告宣伝費",
            "賃借料",
            "保険料",
            "修繕費",
            "諸会費",
            "福利厚生費",
            "租税公課",
            "支払手数料",
            "雑費"
        ]

        # 消費税区分
        self.tax_options = ["10%", "8%", "非課税", "不課税"]

        # プロジェクトリスト
        self.projects = ["プロジェクトA", "プロジェクトB", "プロジェクトC", "その他"]

        # 種別リスト
        self.categories = ["交通費", "宿泊費", "飲食費", "備品", "通信", "その他"]

        self.create_widgets()
        self.load_data()

    def create_widgets(self):
        # メインフレーム
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # === 入力エリア ===
        input_frame = ttk.LabelFrame(main_frame, text="経費入力", padding="10")
        input_frame.pack(fill=tk.X, pady=(0, 10))

        # 1行目
        row1 = ttk.Frame(input_frame)
        row1.pack(fill=tk.X, pady=5)

        # 日付
        ttk.Label(row1, text="日付:").pack(side=tk.LEFT, padx=(0, 5))
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(row1, textvariable=self.date_var, width=12)
        self.date_entry.pack(side=tk.LEFT, padx=(0, 15))

        # プロジェクト
        ttk.Label(row1, text="プロジェクト:").pack(side=tk.LEFT, padx=(0, 5))
        self.project_var = tk.StringVar()
        self.project_combo = ttk.Combobox(row1, textvariable=self.project_var,
                                          values=self.projects, width=15, state="readonly")
        self.project_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.project_combo.current(0)

        # 使用者
        ttk.Label(row1, text="使用者:").pack(side=tk.LEFT, padx=(0, 5))
        self.user_var = tk.StringVar()
        self.user_entry = ttk.Entry(row1, textvariable=self.user_var, width=15)
        self.user_entry.pack(side=tk.LEFT, padx=(0, 15))

        # 勘定科目
        ttk.Label(row1, text="勘定科目:").pack(side=tk.LEFT, padx=(0, 5))
        self.account_var = tk.StringVar()
        self.account_combo = ttk.Combobox(row1, textvariable=self.account_var,
                                          values=self.account_items, width=15, state="readonly")
        self.account_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.account_combo.current(0)

        # 2行目
        row2 = ttk.Frame(input_frame)
        row2.pack(fill=tk.X, pady=5)

        # 種別
        ttk.Label(row2, text="種別:").pack(side=tk.LEFT, padx=(0, 5))
        self.category_var = tk.StringVar()
        self.category_combo = ttk.Combobox(row2, textvariable=self.category_var,
                                           values=self.categories, width=12, state="readonly")
        self.category_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.category_combo.current(0)

        # 内容
        ttk.Label(row2, text="内容:").pack(side=tk.LEFT, padx=(0, 5))
        self.content_var = tk.StringVar()
        self.content_entry = ttk.Entry(row2, textvariable=self.content_var, width=30)
        self.content_entry.pack(side=tk.LEFT, padx=(0, 15))

        # 金額（税抜）
        ttk.Label(row2, text="金額(税抜):").pack(side=tk.LEFT, padx=(0, 5))
        self.amount_var = tk.StringVar()
        self.amount_entry = ttk.Entry(row2, textvariable=self.amount_var, width=12)
        self.amount_entry.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(row2, text="円").pack(side=tk.LEFT, padx=(0, 15))

        # 3行目（税関連）
        row3 = ttk.Frame(input_frame)
        row3.pack(fill=tk.X, pady=5)

        # 消費税区分
        ttk.Label(row3, text="消費税区分:").pack(side=tk.LEFT, padx=(0, 5))
        self.tax_var = tk.StringVar()
        self.tax_combo = ttk.Combobox(row3, textvariable=self.tax_var,
                                      values=self.tax_options, width=10, state="readonly")
        self.tax_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.tax_combo.current(0)
        self.tax_combo.bind("<<ComboboxSelected>>", self.update_tax_amount)

        # 消費税額（自動計算）
        ttk.Label(row3, text="消費税額:").pack(side=tk.LEFT, padx=(0, 5))
        self.tax_amount_var = tk.StringVar(value="0")
        self.tax_amount_label = ttk.Label(row3, textvariable=self.tax_amount_var,
                                          width=10, background="white", relief="sunken")
        self.tax_amount_label.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(row3, text="円").pack(side=tk.LEFT, padx=(0, 15))

        # 税込金額
        ttk.Label(row3, text="税込金額:").pack(side=tk.LEFT, padx=(0, 5))
        self.total_amount_var = tk.StringVar(value="0")
        self.total_amount_label = ttk.Label(row3, textvariable=self.total_amount_var,
                                            width=12, background="white", relief="sunken",
                                            font=("", 10, "bold"))
        self.total_amount_label.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(row3, text="円").pack(side=tk.LEFT, padx=(0, 15))

        # 金額入力時に自動計算
        self.amount_var.trace_add("write", lambda *args: self.update_tax_amount())

        # 4行目（インボイス）
        row4 = ttk.Frame(input_frame)
        row4.pack(fill=tk.X, pady=5)

        # インボイス区分
        ttk.Label(row4, text="インボイス区分:").pack(side=tk.LEFT, padx=(0, 5))
        self.invoice_type_var = tk.StringVar()
        self.invoice_type_combo = ttk.Combobox(row4, textvariable=self.invoice_type_var,
                                               values=["適格請求書", "区分記載請求書", "適用なし"],
                                               width=15, state="readonly")
        self.invoice_type_combo.pack(side=tk.LEFT, padx=(0, 15))
        self.invoice_type_combo.current(0)

        # インボイス番号
        ttk.Label(row4, text="インボイス番号:").pack(side=tk.LEFT, padx=(0, 5))
        self.invoice_num_var = tk.StringVar()
        self.invoice_entry = ttk.Entry(row4, textvariable=self.invoice_num_var, width=20)
        self.invoice_entry.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Label(row4, text="(T+13桁)").pack(side=tk.LEFT, padx=(0, 15))

        # 登録ボタン
        self.register_btn = ttk.Button(row4, text="登録", command=self.register_expense,
                                       style="Accent.TButton")
        self.register_btn.pack(side=tk.RIGHT, padx=5)

        # === データ表示エリア ===
        list_frame = ttk.LabelFrame(main_frame, text="登録データ一覧", padding="10")
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Treeview
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=15)

        # カラム設定
        col_widths = [85, 100, 80, 90, 70, 150, 80, 80, 70, 90, 100, 130]
        for col, width in zip(columns, col_widths):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, anchor=tk.CENTER if col != "内容" else tk.W)

        # スクロールバー
        v_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        h_scroll = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # === ボタンエリア ===
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X)

        # 左側ボタン
        left_btns = ttk.Frame(btn_frame)
        left_btns.pack(side=tk.LEFT)

        ttk.Button(left_btns, text="選択行を削除", command=self.delete_selected).pack(side=tk.LEFT, padx=5)
        ttk.Button(left_btns, text="全データリセット", command=self.reset_all).pack(side=tk.LEFT, padx=5)

        # 右側ボタン（出力系）
        right_btns = ttk.Frame(btn_frame)
        right_btns.pack(side=tk.RIGHT)

        ttk.Label(right_btns, text="出力:").pack(side=tk.LEFT, padx=5)

        # 月選択
        self.export_month_var = tk.StringVar()
        months = [f"{i}月" for i in range(1, 13)]
        self.month_combo = ttk.Combobox(right_btns, textvariable=self.export_month_var,
                                        values=months, width=6, state="readonly")
        self.month_combo.pack(side=tk.LEFT, padx=2)
        self.month_combo.current(datetime.now().month - 1)

        ttk.Button(right_btns, text="月別CSV出力", command=self.export_by_month).pack(side=tk.LEFT, padx=5)

        # プロジェクト選択
        self.export_project_var = tk.StringVar()
        self.export_project_combo = ttk.Combobox(right_btns, textvariable=self.export_project_var,
                                                  values=self.projects, width=12, state="readonly")
        self.export_project_combo.pack(side=tk.LEFT, padx=2)
        self.export_project_combo.current(0)

        ttk.Button(right_btns, text="プロジェクト別CSV出力",
                   command=self.export_by_project).pack(side=tk.LEFT, padx=5)

        # ステータスバー
        self.status_var = tk.StringVar(value="準備完了")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def update_tax_amount(self, event=None):
        """消費税額と税込金額を自動計算"""
        try:
            amount = int(self.amount_var.get().replace(",", "")) if self.amount_var.get() else 0
            tax_type = self.tax_var.get()

            if tax_type == "10%":
                tax = int(amount * 0.10)
            elif tax_type == "8%":
                tax = int(amount * 0.08)
            else:  # 非課税、不課税
                tax = 0

            total = amount + tax
            self.tax_amount_var.set(f"{tax:,}")
            self.total_amount_var.set(f"{total:,}")
        except ValueError:
            self.tax_amount_var.set("0")
            self.total_amount_var.set("0")

    def register_expense(self):
        """経費を登録"""
        # 入力チェック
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

        # 消費税計算
        tax_type = self.tax_var.get()
        if tax_type == "10%":
            tax = int(amount * 0.10)
        elif tax_type == "8%":
            tax = int(amount * 0.08)
        else:
            tax = 0
        total = amount + tax

        # データ作成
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

        # CSVに保存
        self.save_to_csv(data)

        # 表示を更新
        self.tree.insert("", 0, values=tuple(data.values()))

        # 入力欄クリア
        self.content_var.set("")
        self.amount_var.set("")
        self.invoice_num_var.set("")
        self.update_tax_amount()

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
            self.status_var.set(f"データ読み込み完了: {len(self.tree.get_children())}件")
        except Exception as e:
            messagebox.showerror("エラー", f"データ読み込みエラー: {e}")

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
            self.status_var.set(f"{len(selected)}件削除しました")

    def reset_all(self):
        """全データをリセット"""
        if messagebox.askyesno("確認", "全てのデータを削除しますか？\nこの操作は取り消せません。"):
            for item in self.tree.get_children():
                self.tree.delete(item)
            if os.path.exists(self.csv_file):
                os.remove(self.csv_file)
            self.status_var.set("全データをリセットしました")

    def save_all_data(self):
        """現在の表示データを全てCSVに保存"""
        data_list = []
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")

        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            data_list.append(dict(zip(columns, values)))

        with open(self.csv_file, "w", newline="", encoding="utf-8-sig") as f:
            if data_list:
                writer = csv.DictWriter(f, fieldnames=columns)
                writer.writeheader()
                writer.writerows(data_list)

    def export_by_month(self):
        """月別CSV出力"""
        month = self.export_month_var.get().replace("月", "")
        month_str = f"-{int(month):02d}-"

        export_data = []
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")

        for item in self.tree.get_children():
            values = self.tree.item(item)["values"]
            if month_str in str(values[0]):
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

    def export_by_project(self):
        """プロジェクト別CSV出力"""
        project = self.export_project_var.get()

        export_data = []
        columns = ("日付", "プロジェクト", "使用者", "勘定科目", "種別", "内容",
                   "税抜金額", "消費税区分", "消費税額", "税込金額", "インボイス区分", "インボイス番号")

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


def main():
    root = tk.Tk()
    app = KeihiApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
