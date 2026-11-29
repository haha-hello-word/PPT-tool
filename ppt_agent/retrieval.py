"""Local lexical evidence retrieval for a small course-material collection."""

import re


def _tokens(text: str) -> set[str]:
    tokens = set(re.findall(r"[a-z0-9]+|[\u3400-\u9fff]", text.casefold()))
    tokens.update(re.findall(r"(?=([\u3400-\u9fff]{2}))", text))
    return tokens


def rank_passages(query: str, materials: list[dict], limit: int = 12) -> list[dict]:
    if not 1 <= limit <= 30:
        raise ValueError("证据结果数须为 1 至 30")
    terms = _tokens(query)
    candidates = []
    for material in materials:
        for line in material["lines"]:
            score = sum(len(token) for token in _tokens(line["text"]) & terms)
            if score > 0:
                candidates.append((score, {
                    "material_id": material["material_id"], "sha256": material["sha256"], **line,
                }))
    return [value for _, value in sorted(candidates, key=lambda entry: -entry[0])[:limit]]
