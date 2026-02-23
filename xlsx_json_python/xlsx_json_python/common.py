from collections import Counter
from dataclasses import dataclass, field
from typing import Optional


@dataclass
class CompressPrimitiveList:
    max_count: int
    default: Optional[float] = field(default=None)
    overrides: Optional[dict[str, float]] = field(default=None)  # index -> value


def compress_primitive_list(values: list[float]) -> CompressPrimitiveList:
    # 最頻値を default にする
    counter = Counter(values)
    default, _ = counter.most_common(1)[0]

    overrides: dict[int, float] = {}
    for i, v in enumerate(values):
        if v != default:
            overrides[i] = v

    return CompressPrimitiveList(
        max_count=len(values),
        default=default,
        overrides=overrides,
    )
