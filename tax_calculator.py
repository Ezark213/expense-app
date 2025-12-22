# -*- coding: utf-8 -*-
"""
tax_calculator.py - 消費税計算モジュール

責務:
- 8パターンの消費税計算
- Decimal型による高精度計算
- 端数処理（切り捨て）

Version: 1.0
"""

from decimal import Decimal, ROUND_DOWN
from typing import Dict, NamedTuple, List
from enum import Enum


class TaxCategory(Enum):
    """税区分の列挙型"""
    TAX_10_INVOICE = "10%・適格（インボイス）"
    TAX_10_KEIKA80 = "10%・区分記載（経過措置80%）"
    TAX_10_KEIKA50 = "10%・区分記載（経過措置50%）"
    TAX_8_INVOICE = "8%（軽減税率）・適格（インボイス）"
    TAX_8_KEIKA80 = "8%（軽減税率）・区分記載（経過措置80%）"
    TAX_8_KEIKA50 = "8%（軽減税率）・区分記載（経過措置50%）"
    TAX_EXEMPT = "非課税"
    TAX_NONE = "不課税"


class TaxResult(NamedTuple):
    """計算結果を格納する型"""
    total_amount: int       # 税込金額（入力値）
    tax_amount: int         # 消費税額（計算結果）
    net_amount: int         # 税抜金額（計算結果）
    tax_category: str       # 税区分
    tax_rate: Decimal       # 適用税率
    deduction_rate: Decimal # 控除割合


# 税区分設定テーブル
TAX_CONFIG: Dict[TaxCategory, Dict] = {
    TaxCategory.TAX_10_INVOICE: {
        'divisor': Decimal('110'),
        'multiplier': Decimal('10'),
        'rate': Decimal('0.10'),
        'deduction': Decimal('1.0'),
    },
    TaxCategory.TAX_10_KEIKA80: {
        'divisor': Decimal('110'),
        'multiplier': Decimal('8'),
        'rate': Decimal('0.10'),
        'deduction': Decimal('0.8'),
    },
    TaxCategory.TAX_10_KEIKA50: {
        'divisor': Decimal('110'),
        'multiplier': Decimal('5'),
        'rate': Decimal('0.10'),
        'deduction': Decimal('0.5'),
    },
    TaxCategory.TAX_8_INVOICE: {
        'divisor': Decimal('108'),
        'multiplier': Decimal('8'),
        'rate': Decimal('0.08'),
        'deduction': Decimal('1.0'),
    },
    TaxCategory.TAX_8_KEIKA80: {
        'divisor': Decimal('108'),
        'multiplier': Decimal('6.4'),
        'rate': Decimal('0.08'),
        'deduction': Decimal('0.8'),
    },
    TaxCategory.TAX_8_KEIKA50: {
        'divisor': Decimal('108'),
        'multiplier': Decimal('4'),
        'rate': Decimal('0.08'),
        'deduction': Decimal('0.5'),
    },
    TaxCategory.TAX_EXEMPT: {
        'divisor': None,
        'multiplier': Decimal('0'),
        'rate': Decimal('0'),
        'deduction': Decimal('0'),
    },
    TaxCategory.TAX_NONE: {
        'divisor': None,
        'multiplier': Decimal('0'),
        'rate': Decimal('0'),
        'deduction': Decimal('0'),
    },
}


def _get_category_enum(tax_category: str) -> TaxCategory:
    """
    税区分文字列からEnumを取得

    Args:
        tax_category: 税区分の表示名

    Returns:
        TaxCategory enum

    Raises:
        ValueError: 無効な税区分の場合
    """
    for cat in TaxCategory:
        if cat.value == tax_category:
            return cat
    raise ValueError(f"無効な税区分です: {tax_category}")


def _calculate_tax(total: int, category: TaxCategory) -> int:
    """
    消費税額を計算（内部関数）

    計算式: 税込金額 ÷ divisor × multiplier（端数切り捨て）

    Args:
        total: 税込金額
        category: 税区分Enum

    Returns:
        消費税額（整数）
    """
    config = TAX_CONFIG[category]

    if config['divisor'] is None:
        return 0

    total_dec = Decimal(str(total))
    tax_dec = (total_dec / config['divisor']) * config['multiplier']

    # 端数切り捨て
    return int(tax_dec.quantize(Decimal('1'), rounding=ROUND_DOWN))


def calculate(total_amount: int, tax_category: str) -> TaxResult:
    """
    税込金額と税区分から消費税額・税抜金額を計算

    Args:
        total_amount: 税込金額（正の整数）
        tax_category: 税区分（8パターンのいずれか）

    Returns:
        TaxResult: 計算結果

    Raises:
        ValueError: 無効な税区分または金額の場合

    Example:
        >>> result = calculate(1100, "10%・適格（インボイス）")
        >>> result.tax_amount
        100
        >>> result.net_amount
        1000
    """
    if total_amount < 0:
        raise ValueError("金額は0以上で入力してください")

    category = _get_category_enum(tax_category)
    config = TAX_CONFIG[category]

    tax_amount = _calculate_tax(total_amount, category)
    net_amount = total_amount - tax_amount

    return TaxResult(
        total_amount=total_amount,
        tax_amount=tax_amount,
        net_amount=net_amount,
        tax_category=tax_category,
        tax_rate=config['rate'],
        deduction_rate=config['deduction']
    )


def get_tax_categories() -> List[str]:
    """
    利用可能な税区分の一覧を取得

    Returns:
        list: 税区分の表示名リスト（ドロップダウン用）
    """
    return [cat.value for cat in TaxCategory]


def get_category_info(tax_category: str) -> Dict:
    """
    税区分の詳細情報を取得

    Args:
        tax_category: 税区分

    Returns:
        dict: {
            'rate': Decimal,       # 税率（0.10, 0.08, 0）
            'deduction': Decimal,  # 控除割合（1.0, 0.8, 0.5）
            'divisor': int         # 除数（110, 108, None）
        }
    """
    category = _get_category_enum(tax_category)
    config = TAX_CONFIG[category]
    return {
        'rate': config['rate'],
        'deduction': config['deduction'],
        'divisor': config['divisor']
    }


# テスト用
if __name__ == "__main__":
    # 計算検証
    test_cases = [
        (1100, "10%・適格（インボイス）", 100, 1000),
        (1100, "10%・区分記載（経過措置80%）", 80, 1020),
        (1100, "10%・区分記載（経過措置50%）", 50, 1050),
        (1100, "8%（軽減税率）・適格（インボイス）", 81, 1019),
        (1100, "8%（軽減税率）・区分記載（経過措置80%）", 65, 1035),
        (1100, "8%（軽減税率）・区分記載（経過措置50%）", 40, 1060),
        (1100, "非課税", 0, 1100),
        (1100, "不課税", 0, 1100),
        (1099, "10%・適格（インボイス）", 99, 1000),
        (999, "8%（軽減税率）・適格（インボイス）", 74, 925),
    ]

    print("=== 消費税計算テスト ===")
    all_passed = True
    for total, category, expected_tax, expected_net in test_cases:
        result = calculate(total, category)
        passed = result.tax_amount == expected_tax and result.net_amount == expected_net
        status = "OK" if passed else "NG"
        if not passed:
            all_passed = False
        print(f"[{status}] {total}円 / {category}")
        print(f"     税額: {result.tax_amount} (期待: {expected_tax})")
        print(f"     税抜: {result.net_amount} (期待: {expected_net})")

    print(f"\n結果: {'全テスト合格' if all_passed else 'テスト失敗あり'}")
