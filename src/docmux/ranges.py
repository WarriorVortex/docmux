from __future__ import annotations


def filter_indices(spec: str | None, total: int) -> list[int]:
    if total <= 0:
        return []
    if spec is None:
        return list(range(1, total + 1))
    selected: set[int] = set()
    for token in spec.split(","):
        token = token.strip()
        if not token:
            continue
        if "-" in token:
            start_text, _, end_text = token.partition("-")
            start = int(start_text)
            end = int(end_text) if end_text else total
        else:
            start = end = int(token)
        if start > end:
            start, end = end, start
        for index in range(start, end + 1):
            if 1 <= index <= total:
                selected.add(index)
    return sorted(selected)
