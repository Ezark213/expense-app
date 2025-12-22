# -*- coding: utf-8 -*-
"""
data_migrator.py - データ移行モジュール

責務:
- 旧フォーマットCSVの検出
- 新フォーマットへの変換
- バックアップ作成

Version: 1.0
"""

import os
import shutil
import csv
from datetime import datetime
from typing import List, Dict, Tuple, Optional

import tax_calculator


# 旧フォーマットのヘッダー（v3.1以前）
OLD_FORMAT_HEADERS = [
    "日付", "使用者", "勘定科目", "種別", "内容",
    "税抜金額", "消費税区分", "消費税額", "税込金額",
    "インボイス区分", "インボイス番号", "合計入力", "添付資料"
]

# 新フォーマットのヘッダー（v4.0）- 使用者は出力時に入力
NEW_FORMAT_HEADERS = [
    "日付", "勘定科目", "内容",
    "金額(税込)", "税区分", "消費税額", "税抜金額",
    "インボイス番号", "合計入力", "添付資料"
]

# CSV出力用ヘッダー（使用者を含む）
EXPORT_FORMAT_HEADERS = [
    "日付", "使用者", "勘定科目", "内容",
    "金額(税込)", "税区分", "消費税額", "税抜金額",
    "インボイス番号", "合計入力", "添付資料"
]

# 旧税区分 + インボイス区分 → 新税区分 マッピング
TAX_MAPPING = {
    ("10%", "適格請求書"): "10%・適格（インボイス）",
    ("10%", "区分記載請求書"): "10%・区分記載（経過措置80%）",
    ("10%", "適用なし"): "10%・区分記載（経過措置50%）",
    ("10%", ""): "10%・適格（インボイス）",  # デフォルト
    ("8%", "適格請求書"): "8%（軽減税率）・適格（インボイス）",
    ("8%", "区分記載請求書"): "8%（軽減税率）・区分記載（経過措置80%）",
    ("8%", "適用なし"): "8%（軽減税率）・区分記載（経過措置50%）",
    ("8%", ""): "8%（軽減税率）・適格（インボイス）",  # デフォルト
    ("非課税", "適格請求書"): "非課税",
    ("非課税", "区分記載請求書"): "非課税",
    ("非課税", "適用なし"): "非課税",
    ("非課税", ""): "非課税",
    ("不課税", "適格請求書"): "不課税",
    ("不課税", "区分記載請求書"): "不課税",
    ("不課税", "適用なし"): "不課税",
    ("不課税", ""): "不課税",
}


def detect_format(headers: List[str]) -> str:
    """
    CSVヘッダーからフォーマットを判定

    Args:
        headers: CSVのヘッダー行

    Returns:
        "old" - 旧フォーマット（v3.1以前）
        "new" - 新フォーマット（v4.0）

    Raises:
        ValueError: 不明なフォーマットの場合
    """
    # BOMを除去してチェック
    clean_headers = [h.replace('\ufeff', '').strip() for h in headers]

    if "税抜金額" in clean_headers and "インボイス区分" in clean_headers:
        return "old"
    elif "金額(税込)" in clean_headers and "税区分" in clean_headers:
        return "new"
    elif "税抜金額" in clean_headers:
        # インボイス区分がない古い形式も旧フォーマットとして扱う
        return "old"
    else:
        raise ValueError(f"不明なCSVフォーマットです: {clean_headers}")


def map_to_new_category(old_tax_type: str, old_invoice_type: str) -> str:
    """
    旧税区分とインボイス区分から新税区分にマッピング

    Args:
        old_tax_type: 旧消費税区分（10%, 8%, 非課税, 不課税）
        old_invoice_type: 旧インボイス区分（適格請求書, 区分記載請求書, 適用なし）

    Returns:
        新税区分
    """
    key = (old_tax_type, old_invoice_type)
    if key in TAX_MAPPING:
        return TAX_MAPPING[key]

    # デフォルトマッピング
    if old_tax_type == "10%":
        return "10%・適格（インボイス）"
    elif old_tax_type == "8%":
        return "8%（軽減税率）・適格（インボイス）"
    elif old_tax_type == "非課税":
        return "非課税"
    elif old_tax_type == "不課税":
        return "不課税"
    else:
        return "10%・適格（インボイス）"


def convert_old_to_new(old_data: Dict) -> Dict:
    """
    旧フォーマットデータを新フォーマットに変換

    Args:
        old_data: 旧フォーマットの1行データ

    Returns:
        新フォーマットのデータ
    """
    old_tax_type = old_data.get("消費税区分", "10%")
    old_invoice_type = old_data.get("インボイス区分", "適格請求書")

    # 税込金額を取得
    try:
        old_total = int(str(old_data.get("税込金額", 0)).replace(",", ""))
    except (ValueError, TypeError):
        old_total = 0

    # 新税区分を決定
    new_tax_category = map_to_new_category(old_tax_type, old_invoice_type)

    # 消費税額を再計算（新フォーマットの計算式）
    try:
        result = tax_calculator.calculate(old_total, new_tax_category)
        new_tax_amount = result.tax_amount
        new_net_amount = result.net_amount
    except (ValueError, Exception):
        # 計算エラーの場合は旧データをそのまま使用
        try:
            new_tax_amount = int(str(old_data.get("消費税額", 0)).replace(",", ""))
        except (ValueError, TypeError):
            new_tax_amount = 0
        new_net_amount = old_total - new_tax_amount

    # 添付資料パスの互換性対応
    attach_path = old_data.get("添付資料") or old_data.get("領収書", "")

    return {
        "日付": old_data.get("日付", ""),
        "勘定科目": old_data.get("勘定科目", ""),
        "内容": old_data.get("内容", ""),
        "金額(税込)": old_total,
        "税区分": new_tax_category,
        "消費税額": new_tax_amount,
        "税抜金額": new_net_amount,
        "インボイス番号": old_data.get("インボイス番号", ""),
        "合計入力": old_data.get("合計入力", ""),
        "添付資料": attach_path
    }


def create_backup(csv_path: str, backup_dir: str = "data/backup") -> Optional[str]:
    """
    CSVファイルのバックアップを作成

    Args:
        csv_path: バックアップ対象のCSVパス
        backup_dir: バックアップ保存先ディレクトリ

    Returns:
        バックアップファイルのパス（失敗時はNone）
    """
    if not os.path.exists(csv_path):
        return None

    os.makedirs(backup_dir, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"keihi_log_{timestamp}.bak"
    backup_path = os.path.join(backup_dir, backup_name)

    try:
        shutil.copy2(csv_path, backup_path)
        # 古いバックアップを削除（最新5世代のみ保持）
        _cleanup_old_backups(backup_dir, keep_count=5)
        return backup_path
    except Exception:
        return None


def _cleanup_old_backups(backup_dir: str, keep_count: int = 5):
    """
    古いバックアップを削除（最新N件のみ保持）

    Args:
        backup_dir: バックアップディレクトリ
        keep_count: 保持する世代数
    """
    if not os.path.exists(backup_dir):
        return

    backup_files = []
    for f in os.listdir(backup_dir):
        if f.endswith(".bak"):
            path = os.path.join(backup_dir, f)
            backup_files.append((path, os.path.getmtime(path)))

    # 更新日時でソート（新しい順）
    backup_files.sort(key=lambda x: x[1], reverse=True)

    # 古いファイルを削除
    for path, _ in backup_files[keep_count:]:
        try:
            os.remove(path)
        except Exception:
            pass


def load_and_migrate(csv_path: str) -> Tuple[List[Dict], bool]:
    """
    CSVを読み込み、必要に応じて新フォーマットに変換

    Args:
        csv_path: CSVファイルパス

    Returns:
        (data_list, was_migrated): データリストと移行フラグのタプル
    """
    if not os.path.exists(csv_path):
        return [], False

    data_list = []
    was_migrated = False

    with open(csv_path, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None:
            return [], False

        format_type = detect_format(reader.fieldnames)

        for row in reader:
            if format_type == "old":
                # 旧フォーマット → 新フォーマットに変換
                converted = convert_old_to_new(row)
                data_list.append(converted)
                was_migrated = True
            else:
                # 新フォーマットはそのまま使用
                data_list.append(row)

    return data_list, was_migrated


def save_new_format(csv_path: str, data_list: List[Dict], create_backup_file: bool = True) -> bool:
    """
    新フォーマットでCSVを保存

    Args:
        csv_path: 保存先パス
        data_list: データリスト
        create_backup_file: バックアップを作成するか

    Returns:
        成功したらTrue
    """
    if create_backup_file:
        create_backup(csv_path)

    try:
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=NEW_FORMAT_HEADERS)
            writer.writeheader()
            writer.writerows(data_list)
        return True
    except Exception:
        return False


# テスト用
if __name__ == "__main__":
    print("=== データ移行モジュールテスト ===")

    # 旧データのテスト変換
    test_old_data = {
        "日付": "2025-12-22",
        "勘定科目": "旅費交通費",
        "内容": "テスト出張",
        "税抜金額": "10000",
        "消費税区分": "10%",
        "消費税額": "1000",
        "税込金額": "11000",
        "インボイス区分": "適格請求書",
        "インボイス番号": "T1234567890123",
        "合計入力": "",
        "添付資料": ""
    }

    print("\n旧データ:")
    for k, v in test_old_data.items():
        print(f"  {k}: {v}")

    new_data = convert_old_to_new(test_old_data)

    print("\n変換後（新データ）:")
    for k, v in new_data.items():
        print(f"  {k}: {v}")

    # マッピングテスト
    print("\n=== マッピングテスト ===")
    test_cases = [
        ("10%", "適格請求書", "10%・適格（インボイス）"),
        ("10%", "区分記載請求書", "10%・区分記載（経過措置80%）"),
        ("8%", "適格請求書", "8%（軽減税率）・適格（インボイス）"),
        ("非課税", "", "非課税"),
    ]

    for old_tax, old_invoice, expected in test_cases:
        result = map_to_new_category(old_tax, old_invoice)
        status = "OK" if result == expected else "NG"
        print(f"[{status}] {old_tax} + {old_invoice} → {result}")
