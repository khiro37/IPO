"""확약비율의 내부 단위는 0~1이며, 화면에 표시할 때만 퍼센트로 변환한다."""
from decimal import Decimal, ROUND_HALF_UP

import pandas as pd


LOCKUPS = {"의무확약비율(전)": "의무확약비율_전", "의무확약비율(후)": "의무확약비율_후"}


def format_lockup(value):
    if pd.isna(value) or value == "":
        return ""
    ratio = Decimal(str(value))
    if not 0 <= ratio <= 1:
        return ""
    if 0 < ratio < Decimal("0.0001"):
        return "<0.01%"
    return str((ratio * 100).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)) + "%"


def original_ratios(raw):
    """전체와 미확약 수량이 모두 있으면 차감해 재계산하고, 없으면 저장된 비율을 쓴다."""
    result = pd.DataFrame(index=raw.index)
    for column, prefix in zip(LOCKUPS, ("의무보유확약_", "의무보유확약_후_")):
        def numbers(name):
            return pd.to_numeric(raw.get(name, pd.Series(index=raw.index, dtype=float)), errors="coerce")
        total, free = numbers(prefix + "계"), numbers(prefix + "미확약")
        stored = numbers(LOCKUPS[column])
        valid = total.gt(0) & free.ge(0) & free.le(total)
        result[column] = ((total - free) / total.where(valid)).where(valid, stored.where(stored.between(0, 1)))
    return result
