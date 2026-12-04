"""Generic sequence alignment shared by the Excel and Word engines.

``align`` turns two sequences into a list of aligned pairs ``(i, j)`` where
either side may be ``None`` (inserted / removed item).  Exact matches are found
with :class:`difflib.SequenceMatcher` on hashable keys; inside each
"replace" region items are additionally paired by a similarity function so
that an edited row / paragraph shows up as *modified* instead of
removed + added.
"""

from __future__ import annotations

from difflib import SequenceMatcher
from typing import Callable, Hashable, Sequence, TypeVar

T = TypeVar("T")

Pair = tuple[int | None, int | None]

# Above this many candidate comparisons inside one replace region we stop doing
# the O(n*m) similarity DP and fall back to positional pairing.
_DP_LIMIT = 250_000


def text_similarity(a: str, b: str) -> float:
    """Similarity ratio in [0, 1] for two strings (cheap upper bounds first)."""
    if a == b:
        return 1.0
    if not a or not b:
        return 0.0
    sm = SequenceMatcher(None, a, b, autojunk=False)
    if sm.real_quick_ratio() < 0.2 or sm.quick_ratio() < 0.2:
        return sm.quick_ratio()
    return sm.ratio()


def align(
    left: Sequence[T],
    right: Sequence[T],
    key: Callable[[T], Hashable] = lambda x: x,  # type: ignore[assignment,return-value]
    similarity: Callable[[T, T], float] | None = None,
    threshold: float = 0.5,
    pair_equal_gaps: bool = False,
) -> list[Pair]:
    """Align two sequences.

    Returns pairs in display order.  ``(i, j)`` with both set means the items
    correspond (equal or modified); ``(i, None)`` is removed from left,
    ``(None, j)`` is added on right.  Within an unpaired gap removals are
    emitted before additions, like a unified diff.  With ``pair_equal_gaps``
    a gap holding the same number of items on both sides is paired line by
    line instead (shown as modified, the way Beyond Compare does).
    """
    lk = [key(x) for x in left]
    rk = [key(x) for x in right]
    sm = SequenceMatcher(None, lk, rk, autojunk=False)
    out: list[Pair] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            out.extend(zip(range(i1, i2), range(j1, j2)))
        elif tag == "delete":
            out.extend((i, None) for i in range(i1, i2))
        elif tag == "insert":
            out.extend((None, j) for j in range(j1, j2))
        else:  # replace
            out.extend(_pair_region(left, right, range(i1, i2), range(j1, j2), similarity,
                                    threshold, pair_equal_gaps))
    return out


def _pair_region(left, right, li: range, rj: range, similarity, threshold,
                 pair_equal: bool = False) -> list[Pair]:
    n, m = len(li), len(rj)
    flush = (lambda a, b: _flush(a, b, pair_equal))
    if similarity is None:
        return flush([i for i in li], [j for j in rj])
    if n * m > _DP_LIMIT:
        return _positional(left, right, li, rj, similarity, threshold, flush)

    # DP maximising total similarity of an order-preserving pairing.
    sim = [[0.0] * m for _ in range(n)]
    for a in range(n):
        la = left[li[a]]
        row = sim[a]
        for b in range(m):
            s = similarity(la, right[rj[b]])
            row[b] = s if s >= threshold else 0.0
    score = [[0.0] * (m + 1) for _ in range(n + 1)]
    for a in range(n - 1, -1, -1):
        for b in range(m - 1, -1, -1):
            best = max(score[a + 1][b], score[a][b + 1])
            if sim[a][b] > 0:
                best = max(best, sim[a][b] + score[a + 1][b + 1])
            score[a][b] = best

    out: list[Pair] = []
    pend_l: list[int] = []
    pend_r: list[int] = []
    a = b = 0
    while a < n and b < m:
        if sim[a][b] > 0 and score[a][b] == sim[a][b] + score[a + 1][b + 1]:
            out.extend(flush(pend_l, pend_r))
            pend_l, pend_r = [], []
            out.append((li[a], rj[b]))
            a += 1
            b += 1
        elif score[a][b] == score[a + 1][b]:
            pend_l.append(li[a])
            a += 1
        else:
            pend_r.append(rj[b])
            b += 1
    pend_l.extend(li[a:])
    pend_r.extend(rj[b:])
    out.extend(flush(pend_l, pend_r))
    return out


def _positional(left, right, li, rj, similarity, threshold, flush=None) -> list[Pair]:
    flush = flush or _flush
    out: list[Pair] = []
    pend_l: list[int] = []
    pend_r: list[int] = []
    for k in range(max(len(li), len(rj))):
        i = li[k] if k < len(li) else None
        j = rj[k] if k < len(rj) else None
        if i is not None and j is not None and similarity(left[i], right[j]) >= threshold:
            out.extend(flush(pend_l, pend_r))
            pend_l, pend_r = [], []
            out.append((i, j))
        else:
            if i is not None:
                pend_l.append(i)
            if j is not None:
                pend_r.append(j)
    out.extend(flush(pend_l, pend_r))
    return out


def _flush(pend_l: list[int], pend_r: list[int], pair_equal: bool = False) -> list[Pair]:
    if pair_equal and pend_l and len(pend_l) == len(pend_r):
        return list(zip(pend_l, pend_r))
    return [(i, None) for i in pend_l] + [(None, j) for j in pend_r]
