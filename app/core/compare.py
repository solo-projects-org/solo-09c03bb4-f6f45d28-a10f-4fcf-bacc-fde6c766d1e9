"""新旧合计引用核对引擎。

核对对象是归一化后的明细键集合 {(水厂号, 月份, 指标)}：
合计项公式里的矩形按批展开成坐标，再经各工作簿自己的索引翻译成键集合，
最后在“键”这一统一空间里做差集，避免两套局部 id 混用。
"""

from __future__ import annotations

from dataclasses import dataclass, field

from .formula import RectRange
from .layout import iter_batches
from .workbook import KeyIndex, WorkbookBundle

# 状态
OK = "一致"
MISSING = "漏计"
EXTRA = "多计"
BOTH = "漏计+多计"
REVIEW = "待复核"
OLD_ONLY = "新版缺项"

DEFAULT_BATCH = 20000
# 页面上每个清单最多展示的明细键，完整清单走 CSV 下载
MAX_WEB_KEYS = 200


@dataclass
class ItemResult:
    number: str
    status: str = REVIEW
    old_row: int | None = None
    new_row: int | None = None
    old_formula: str | None = None
    new_formula: str | None = None
    old_count: int = 0
    new_count: int = 0
    missing_keys: list = field(default_factory=list)   # 旧引用、新未引用（新版漏计）
    extra_keys: list = field(default_factory=list)     # 新引用、旧未引用（新版多计）
    review_reasons: list = field(default_factory=list)
    range_error: str | None = None


@dataclass
class CompareReport:
    old_detail_sheet: str
    new_detail_sheet: str
    old_orientation: str
    new_orientation: str
    item_results: list  # list[ItemResult]
    old_stats: dict
    new_stats: dict
    global_warnings: list

    @property
    def summary(self) -> dict:
        counts = {OK: 0, MISSING: 0, EXTRA: 0, BOTH: 0, REVIEW: 0, OLD_ONLY: 0}
        for item in self.item_results:
            counts[item.status] = counts.get(item.status, 0) + 1
        return counts


def collect_range_keys(
    rect: RectRange, layout, index: KeyIndex, batch_size: int = DEFAULT_BATCH
) -> tuple[set, list]:
    """把引用矩形分批展开为明细键集合。

    空值格同样计入（坐标在数据区内即有键）；落在明细标签区域之外的格子
    记录为范围错误。返回 (键集合, 越界坐标列表)。
    """
    keys: set = set()
    out_of_range: list = []
    for batch in iter_batches(rect.coords(), batch_size):
        for row, col in batch:
            if row > layout.max_row or col > layout.max_col:
                out_of_range.append((row, col))
                continue
            item_id = index.id_of_coord(row, col)
            if item_id is None:
                out_of_range.append((row, col))
            else:
                keys.add(index.key_of_id(item_id))
    return keys, out_of_range


def compare_bundles(
    old: WorkbookBundle, new: WorkbookBundle, batch_size: int = DEFAULT_BATCH
) -> CompareReport:
    old_by_number = {item.number: item for item in old.items}
    new_by_number = {item.number: item for item in new.items}
    warnings: list[str] = []

    if old.index.duplicate_keys:
        warnings.append(
            f"旧版明细存在 {len(old.index.duplicate_keys)} 个不唯一明细键"
            "（水厂号+月份+指标重复），相关合计项标记待复核"
        )
    if new.index.duplicate_keys:
        warnings.append(
            f"新版明细存在 {len(new.index.duplicate_keys)} 个不唯一明细键"
            "（水厂号+月份+指标重复），相关合计项标记待复核"
        )
    if old.index.non_numeric:
        warnings.append(f"旧版明细有 {len(old.index.non_numeric)} 个非数值格（不影响引用核对）")
    if new.index.non_numeric:
        warnings.append(f"新版明细有 {len(new.index.non_numeric)} 个非数值格（不影响引用核对）")

    results: list[ItemResult] = []
    all_numbers = list(old_by_number)  # 以旧版编号顺序为主线
    for number in new_by_number:
        if number not in old_by_number:
            all_numbers.append(number)

    for number in all_numbers:
        old_item = old_by_number.get(number)
        new_item = new_by_number.get(number)

        if new_item is None:
            results.append(ItemResult(
                number=number, status=OLD_ONLY,
                old_row=old_item.row, old_formula=old_item.formula,
                review_reasons=["新版合计页缺少该编号合计项"],
            ))
            continue
        if old_item is None:
            results.append(ItemResult(
                number=number, status=REVIEW,
                new_row=new_item.row, new_formula=new_item.formula,
                review_reasons=["旧版合计页缺少该编号合计项，无法配对核对"],
            ))
            continue

        result = ItemResult(
            number=number,
            old_row=old_item.row,
            new_row=new_item.row,
            old_formula=old_item.formula,
            new_formula=new_item.formula,
        )

        # 公式无法识别 -> 待复核
        if old_item.error:
            result.review_reasons.append(f"旧版公式无法识别：{old_item.error}")
        if new_item.error:
            result.review_reasons.append(f"新版公式无法识别：{new_item.error}")

        old_keys: set = set()
        new_keys: set = set()
        if old_item.parsed is not None:
            old_keys, old_bad = collect_range_keys(
                old_item.parsed, old.layout, old.index, batch_size
            )
            if old_bad:
                result.review_reasons.append(
                    f"旧版引用范围有 {len(old_bad)} 个格子落在明细标签区域之外"
                )
        if new_item.parsed is not None:
            new_keys, new_bad = collect_range_keys(
                new_item.parsed, new.layout, new.index, batch_size
            )
            if new_bad:
                result.review_reasons.append(
                    f"新版引用范围有 {len(new_bad)} 个格子落在明细标签区域之外"
                )

        result.old_count = len(old_keys)
        result.new_count = len(new_keys)
        result.missing_keys = sorted(old_keys - new_keys)
        result.extra_keys = sorted(new_keys - old_keys)

        # 明细键不唯一 -> 触及该键的合计项待复核
        touched_dup_old = old_keys & old.index.duplicate_keys
        touched_dup_new = new_keys & new.index.duplicate_keys
        if touched_dup_old:
            result.review_reasons.append(
                f"旧版引用触及 {len(touched_dup_old)} 个不唯一明细键"
            )
        if touched_dup_new:
            result.review_reasons.append(
                f"新版引用触及 {len(touched_dup_new)} 个不唯一明细键"
            )

        if result.review_reasons:
            result.status = REVIEW
        elif result.missing_keys and result.extra_keys:
            result.status = BOTH
        elif result.missing_keys:
            result.status = MISSING
        elif result.extra_keys:
            result.status = EXTRA
        else:
            result.status = OK
        results.append(result)

    def stats(bundle: WorkbookBundle) -> dict:
        return {
            "detail_sheet": bundle.detail_sheet,
            "summary_sheet": bundle.summary_sheet,
            "orientation": bundle.orientation,
            "unique_keys": len(bundle.index.key_to_id),
            "data_cells": bundle.index.data_cells,
            "blank_cells": bundle.index.blank_cells,
            "duplicate_keys": len(bundle.index.duplicate_keys),
            "non_numeric": len(bundle.index.non_numeric),
            "summary_items": len(bundle.items),
        }

    return CompareReport(
        old_detail_sheet=old.detail_sheet,
        new_detail_sheet=new.detail_sheet,
        old_orientation=old.orientation,
        new_orientation=new.orientation,
        item_results=results,
        old_stats=stats(old),
        new_stats=stats(new),
        global_warnings=warnings,
    )


def keys_for_web(result: ItemResult):
    """页面展示用：漏计/多计键（截断到 MAX_WEB_KEYS）。"""
    return {
        "missing": result.missing_keys[:MAX_WEB_KEYS],
        "missing_truncated": len(result.missing_keys) > MAX_WEB_KEYS,
        "extra": result.extra_keys[:MAX_WEB_KEYS],
        "extra_truncated": len(result.extra_keys) > MAX_WEB_KEYS,
    }
