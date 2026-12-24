"""
Offline Multi-Sheet Excel Agent (No API keys or internet required).
Reads all sheets from any uploaded .xlsx file, indexes values + BM25 tokens,
and answers natural-language questions like "who:s the product owner from tower Pulse".
"""

from __future__ import annotations

from collections import Counter, OrderedDict, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from difflib import SequenceMatcher
from io import BytesIO
import math
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook


STOPWORDS = {
    "a", "an", "and", "are", "as", "at", "be", "been", "by", "can", "could",
    "detail", "details", "did", "do", "does", "each", "excel", "file", "find",
    "for", "from", "get", "give", "has", "have", "how", "i", "in", "info",
    "information", "is", "it", "its", "list", "many", "me", "my", "name",
    "names", "of", "on", "or", "our", "please", "provide", "record", "records",
    "return", "row", "rows", "search", "sheet", "sheets", "show", "tell",
    "that", "the", "their", "them", "there", "these", "this", "those", "to",
    "us", "using", "uses", "use", "was", "we", "were", "what", "whats",
    "where", "which", "who", "whom", "whos", "whose", "with", "workbook",
    "would", "you", "all", "any", "about", "managed", "manage", "manages",
    "owned", "owns", "own", "leading", "leads", "lead", "running", "runs",
    "under", "assigned", "responsible", "total", "number", "count", "unique",
    "distinct", "every", "per", "breakdown", "distribution", "group",
}

NEGATION_WORDS = {"not", "no", "except", "excluding", "without", "non"}

COLUMN_SYNONYMS = {
    "product owner": ["po", "pos", "product owner", "product owners"],
    "project manager": ["pm", "pms", "project manager", "project managers", "manager", "managers"],
    "tech lead": ["tl", "tls", "tech lead", "tech leads", "technical lead"],
    "application name": ["app", "apps", "application", "applications", "app name", "system", "systems"],
    "app id": ["app id", "appid", "id", "ids"],
    "tower": ["tower", "towers", "domain", "domains"],
    "department": ["dept", "department", "departments", "team", "teams"],
    "environment": ["env", "environment", "environments"],
    "tech stack": ["stack", "tech stack", "tech", "technology", "technologies"],
    "status": ["status", "statuses", "state"],
}

CONTRACTION_FIXES = [
    (re.compile(r"\bwho\s*[:'’]\s*s\b", re.I), "who is"),
    (re.compile(r"\bwhos\b", re.I), "who is"),
    (re.compile(r"\bwhat\s*[:'’]\s*s\b", re.I), "what is"),
    (re.compile(r"\bwhats\b", re.I), "what is"),
    (re.compile(r"\bwhere\s*[:'’]\s*s\b", re.I), "where is"),
    (re.compile(r"\bisn\s*[:'’]\s*t\b", re.I), "is not"),
    (re.compile(r"\baren\s*[:'’]\s*t\b", re.I), "are not"),
    (re.compile(r"\bdoesn\s*[:'’]\s*t\b", re.I), "does not"),
]

TOKEN_RE = re.compile(r"[a-z0-9]+(?:[-/.][a-z0-9]+)*")
SUBVAL_SPLIT_RE = re.compile(r"\s*[/,;|]\s*")


def clean_cell(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, bool):
        return "Yes" if val else "No"
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else f"{val:.4f}".rstrip("0").rstrip(".")
    return re.sub(r"\s+", " ", str(val)).strip()


def normalize_text(text: str) -> str:
    out = text.strip()
    for pat, repl in CONTRACTION_FIXES:
        out = pat.sub(repl, out)
    out = re.sub(r"[,?!;:\"'()\[\]{}]", " ", out)
    return re.sub(r"\s+", " ", out).strip().lower()


def tokenize(text: str) -> list[str]:
    tokens: list[str] = []
    for tok in TOKEN_RE.findall(text.lower()):
        tokens.append(tok)
        if any(sep in tok for sep in ("-", "/", ".")):
            tokens.extend(p for p in re.split(r"[-/.]+", tok) if p and p != tok)
    return tokens


def singularize(word: str) -> str:
    if len(word) <= 3:
        return word
    if word.endswith("ies"):
        return word[:-3] + "y"
    if word.endswith("es") and word[-3] in ("s", "x", "z", "h"):
        return word[:-2]
    if word.endswith("s") and not word.endswith("ss"):
        return word[:-1]
    return word


def overlaps(a: tuple[int, int], b: tuple[int, int]) -> bool:
    return a[0] < b[1] and b[0] < a[1]


@dataclass
class RowRecord:
    idx: int
    sheet: str
    row_number: int
    data: dict[str, str]
    tokens: list[str]


@dataclass
class FilterRule:
    column: str
    value: str
    match_type: str
    negate: bool
    span: tuple[int, int]
    score: float


class ExcelAgent:
    """Self-contained offline Excel extractor and question-answering agent."""

    def __init__(self) -> None:
        self.filename: str = ""
        self.sheets: list[dict[str, Any]] = []
        self.columns: list[str] = []
        self.records: list[RowRecord] = []
        self.col_values: dict[str, list[str]] = defaultdict(list)
        self.col_subvalues: dict[str, list[str]] = defaultdict(list)
        self.alias_to_col: dict[str, str] = {}
        self.sorted_aliases: list[str] = []
        self.doc_tfs: list[Counter[str]] = []
        self.doc_lens: list[int] = []
        self.avg_len: float = 1.0
        self.idf: dict[str, float] = {}

    def load_path(self, path: Path) -> None:
        self.load_bytes(path.read_bytes(), path.name)

    def load_bytes(self, content: bytes, filename: str) -> None:
        wb = load_workbook(BytesIO(content), data_only=True)

        self.filename = filename
        self.sheets = []
        self.columns = []
        self.records = []
        self.col_values = defaultdict(list)
        self.col_subvalues = defaultdict(list)

        seen_cols: set[str] = set()
        val_sets: dict[str, dict[str, str]] = defaultdict(dict)
        subval_sets: dict[str, dict[str, str]] = defaultdict(dict)
        idx = 0

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            # Propagate merged cells so grouped labels apply to every row
            merged: dict[tuple[int, int], Any] = {}
            for rng in ws.merged_cells.ranges:
                top_val = ws.cell(rng.min_row, rng.min_col).value
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        merged[(r, c)] = top_val

            max_r, max_c = ws.max_row or 0, ws.max_column or 0
            if max_r == 0 or max_c == 0:
                self.sheets.append({"name": sheet_name, "rows": 0, "cols": 0})
                continue

            grid = [
                [clean_cell(merged.get((r, c), ws.cell(r, c).value)) for c in range(1, max_c + 1)]
                for r in range(1, max_r + 1)
            ]

            header_idx = self._find_header_row(grid)
            raw_headers = grid[header_idx]
            active_cols = [
                i for i, h in enumerate(raw_headers)
                if h or any(row[i] for row in grid[header_idx + 1:])
            ]

            headers: list[str] = []
            used_names: dict[str, int] = {}
            for i in active_cols:
                base = raw_headers[i] or f"Column_{i + 1}"
                cnt = used_names.get(base, 0)
                used_names[base] = cnt + 1
                col_name = base if cnt == 0 else f"{base} ({cnt + 1})"
                headers.append(col_name)
                if col_name not in seen_cols:
                    seen_cols.add(col_name)
                    self.columns.append(col_name)

            sheet_rows = 0
            for r_i in range(header_idx + 1, len(grid)):
                row_vals = grid[r_i]
                row_dict = {col: row_vals[c_i] for col, c_i in zip(headers, active_cols)}
                if not any(row_dict.values()):
                    continue

                parts = [f"sheet {sheet_name}"]
                for col, val in row_dict.items():
                    if val:
                        parts.append(f"{col} {val}")
                        val_sets[col].setdefault(val.lower(), val)
                        if any(sep in val for sep in ("/", ",", ";", "|")):
                            for sub in SUBVAL_SPLIT_RE.split(val):
                                if len(sub.strip()) >= 2:
                                    subval_sets[col].setdefault(sub.strip().lower(), sub.strip())

                self.records.append(
                    RowRecord(
                        idx=idx,
                        sheet=sheet_name,
                        row_number=r_i + 1,
                        data=row_dict,
                        tokens=tokenize(" ".join(parts)),
                    )
                )
                idx += 1
                sheet_rows += 1

            self.sheets.append({"name": sheet_name, "rows": sheet_rows, "cols": len(headers)})

        for col in self.columns:
            self.col_values[col] = list(val_sets[col].values())
            self.col_subvalues[col] = list(subval_sets[col].values())

        self._build_aliases()
        self._build_bm25()

    @staticmethod
    def _find_header_row(grid: list[list[str]]) -> int:
        best_idx, best_score = 0, -1.0
        for i in range(min(len(grid), 10)):
            non_empty = [c for c in grid[i] if c]
            if len(non_empty) < 2:
                continue
            alpha = sum(1 for c in non_empty if any(ch.isalpha() for ch in c))
            score = len(non_empty) * 3 + alpha * 2 + len(set(c.lower() for c in non_empty)) - i * 0.5
            if score > best_score:
                best_score, best_idx = score, i
        return best_idx

    def _build_aliases(self) -> None:
        aliases: dict[str, str] = {}
        acronyms: dict[str, list[str]] = defaultdict(list)

        for col in self.columns:
            low = col.lower().strip()
            aliases[low] = col
            words = low.split()
            if words:
                sing = " ".join(words[:-1] + [singularize(words[-1])])
                aliases.setdefault(sing, col)
                aliases.setdefault(sing + "s", col)
            if len(words) >= 2:
                acr = "".join(w[0] for w in words if w and w[0].isalnum())
                if len(acr) >= 2:
                    acronyms[acr].append(col)
            for key, syns in COLUMN_SYNONYMS.items():
                if key in low or low in key:
                    for syn in syns:
                        aliases.setdefault(syn, col)

        reserved = {"in", "is", "it", "of", "on", "or", "to", "as", "at", "by", "do", "no", "an"}
        for acr, cols in acronyms.items():
            if len(cols) == 1 and acr not in reserved:
                aliases.setdefault(acr, cols[0])

        self.alias_to_col = aliases
        self.sorted_aliases = sorted(aliases.keys(), key=len, reverse=True)

    def _build_bm25(self) -> None:
        n = len(self.records)
        if n == 0:
            self.doc_tfs, self.doc_lens, self.avg_len, self.idf = [], [], 1.0, {}
            return
        df: Counter[str] = Counter()
        self.doc_tfs = []
        self.doc_lens = []
        for rec in self.records:
            tf = Counter(rec.tokens)
            self.doc_tfs.append(tf)
            self.doc_lens.append(len(rec.tokens))
            for term in tf:
                df[term] += 1
        self.avg_len = sum(self.doc_lens) / n
        self.idf = {t: math.log((n - f + 0.5) / (f + 0.5) + 1.0) for t, f in df.items()}

    def _bm25_search(self, query_tokens: list[str], top_k: int = 10) -> list[RowRecord]:
        if not query_tokens or not self.records:
            return []
        scored: list[tuple[RowRecord, float]] = []
        for rec in self.records:
            tf_map = self.doc_tfs[rec.idx]
            dlen = self.doc_lens[rec.idx]
            score = 0.0
            for tok in query_tokens:
                tf = tf_map.get(tok, 0)
                if tf:
                    idf = self.idf.get(tok, 0.5)
                    score += idf * (tf * 2.5) / (tf + 1.5 * (0.25 + 0.75 * dlen / self.avg_len))
            if score > 0:
                scored.append((rec, score))
        scored.sort(key=lambda x: x[1], reverse=True)
        if not scored:
            return []
        top_score = scored[0][1]
        return [rec for rec, sc in scored[:top_k] if sc >= top_score * 0.55]

    def get_info(self) -> dict[str, Any]:
        return {
            "filename": self.filename,
            "sheet_count": len(self.sheets),
            "total_rows": len(self.records),
            "columns": self.columns,
            "sheets": self.sheets,
            "suggestions": self.generate_suggestions(),
        }

    def generate_suggestions(self) -> list[str]:
        tips: list[str] = []
        cols_low = {c.lower(): c for c in self.columns}
        if "product owner" in cols_low and "tower" in cols_low and self.col_values.get(cols_low["tower"]):
            tips.append(f"Who's the product owner from tower {self.col_values[cols_low['tower']][0]}?")
        if "project manager" in cols_low and "application name" in cols_low and self.col_values.get(cols_low["application name"]):
            apps = self.col_values[cols_low["application name"]]
            tips.append(f"Who is the project manager of {apps[min(2, len(apps) - 1)]}?")
        if "status" in cols_low:
            tips.append("Count applications by status")
        if "product owner" in cols_low and self.col_values.get(cols_low["product owner"]):
            tips.append(f"Which applications does {self.col_values[cols_low['product owner']][0]} own?")
        if len(tips) < 3 and self.sheets:
            tips.append("What sheets and columns are in this workbook?")
            if self.records and self.columns:
                sample_val = self.records[0].data.get(self.columns[0], "")
                if sample_val:
                    tips.append(f"Show details for {sample_val}")
        return list(OrderedDict.fromkeys(tips))[:4]

    def ask(self, raw_prompt: str) -> dict[str, Any]:
        if not raw_prompt or not raw_prompt.strip():
            return {"answer": "Please ask a question about the uploaded Excel file.", "matched_rows": [], "total_matches": 0}
        if not self.records:
            return {"answer": "No data rows found in this Excel file. Please upload a populated .xlsx workbook.", "matched_rows": [], "total_matches": 0}

        q = normalize_text(raw_prompt)
        intent = self._detect_intent(q)

        if intent == "schema":
            lines = [f"**{self.filename}** has **{len(self.sheets)} sheet(s)** and **{len(self.records)} rows**:"]
            for s in self.sheets:
                lines.append(f"- **{s['name']}** ({s['rows']} rows, {s['cols']} columns)")
            lines.append(f"- **Columns:** {', '.join(self.columns)}")
            return {"answer": "\n".join(lines), "matched_rows": [], "total_matches": len(self.records)}

        col_mentions = self._find_col_mentions(q)
        filters = self._extract_filters(q, col_mentions)
        filter_cols = {f.column for f in filters if f.column != "__sheet__"}
        targets = self._resolve_targets(q, col_mentions, filters, filter_cols)

        if intent == "group_by":
            return self._answer_group_by(q, col_mentions, filters, targets)

        records = self._retrieve(q, filters, targets, intent)

        if intent == "count":
            return self._answer_count(records, targets, filters)

        return self._answer_lookup(records, targets, filters)

    def _detect_intent(self, q: str) -> str:
        if re.search(r"\b(?:what|which|list|show|how many)\s+(?:all\s+)?(?:sheets|columns)\b|\bsummar(?:ize|y)\s+(?:the\s+)?(?:excel|workbook|file)\b|\boverview\b", q):
            return "schema"
        if re.search(r"\b(?:count|breakdown|distribution|group|how many)\b.*\b(?:by|per)\s+[a-z]|\bby\s+(?:tower|status|environment|department|sheet)\b", q):
            return "group_by"
        if re.search(r"\b(?:how many|count|number of|total)\b", q):
            return "count"
        if re.search(r"\b(?:list|show|get)\s+(?:me\s+)?(?:all|unique|distinct)\b|\bwho are (?:all )?the\b", q):
            return "list"
        return "lookup"

    def _find_col_mentions(self, q: str) -> list[tuple[str, tuple[int, int]]]:
        mentions: list[tuple[str, tuple[int, int]]] = []
        used: list[tuple[int, int]] = []
        for alias in self.sorted_aliases:
            for m in re.finditer(rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])", q):
                span = (m.start(), m.end())
                if not any(overlaps(span, u) for u in used):
                    mentions.append((self.alias_to_col[alias], span))
                    used.append(span)
        mentions.sort(key=lambda item: item[1][0])
        return mentions

    def _extract_filters(self, q: str, col_mentions: list[tuple[str, tuple[int, int]]]) -> list[FilterRule]:
        def col_hint(start: int) -> str | None:
            for col, sp in reversed(col_mentions):
                between = q[sp[1]:start].strip()
                if 0 <= start - sp[1] <= 12 and between in ("", "is", "are", "of", "for", "named", "in", "not", "is not"):
                    return col
            if re.search(r"\b(?:sheet|tab)\s*$", q[:start].strip()):
                return "__sheet__"
            return None

        def is_negated(start: int) -> bool:
            words = q[:start].strip().split()
            return any(w in NEGATION_WORDS for w in words[-3:])

        entries: list[tuple[str, str, str]] = []
        for col, vals in self.col_values.items():
            entries.extend((col, v, "exact") for v in vals if len(v) >= 2)
        entries.extend(("__sheet__", s["name"], "sheet") for s in self.sheets)
        for col, subs in self.col_subvalues.items():
            entries.extend((col, sv, "subvalue") for sv in subs if len(sv) >= 2)
        entries.sort(key=lambda x: len(x[1]), reverse=True)

        candidates: list[FilterRule] = []
        for col, val, mtype in entries:
            val_norm = normalize_text(val)
            if not val_norm or val_norm in STOPWORDS:
                continue
            for m in re.finditer(rf"(?<![a-z0-9]){re.escape(val_norm)}(?![a-z0-9])", q):
                span = (m.start(), m.end())
                hint = col_hint(span[0])
                score = len(val_norm) * 2.0 + (5.0 if mtype == "exact" else 3.0 if mtype == "sheet" else 2.0)
                if hint == col:
                    score += 15.0
                if val_norm in self.alias_to_col and hint != col:
                    score -= 10.0
                if score > 0:
                    candidates.append(FilterRule(col, val, mtype, is_negated(span[0]), span, score))

        candidates.sort(key=lambda c: (c.score, c.span[1] - c.span[0]), reverse=True)
        selected: list[FilterRule] = []
        used: list[tuple[int, int]] = []
        for cand in candidates:
            if not any(overlaps(cand.span, u) for u in used):
                selected.append(cand)
                used.append(cand.span)

        # Fuzzy fallback for typos (e.g. "tower Pulze")
        col_spans = [sp for _, sp in col_mentions]
        words = list(re.finditer(r"[a-z0-9]+(?:[-/.][a-z0-9]+)*", q))
        for n in (2, 1):
            for i in range(len(words) - n + 1):
                span = (words[i].start(), words[i + n - 1].end())
                if any(overlaps(span, u) for u in used) or any(overlaps(span, cs) for cs in col_spans):
                    continue
                phrase = q[span[0]:span[1]]
                pwords = phrase.split()
                if len(phrase) < 4 or all(w in STOPWORDS for w in pwords) or (n > 1 and (pwords[0] in STOPWORDS or pwords[-1] in STOPWORDS)):
                    continue
                hint = col_hint(span[0])
                search_cols = [hint] if hint in self.col_values else self.columns
                best: FilterRule | None = None
                best_ratio = 0.0
                for col in search_cols:
                    for val in self.col_values.get(col, []):
                        ratio = SequenceMatcher(None, phrase, normalize_text(val)).ratio()
                        if ratio >= (0.80 if hint == col else 0.85) and ratio > best_ratio:
                            best_ratio = ratio
                            best = FilterRule(col, val, "fuzzy", is_negated(span[0]), span, ratio)
                if best:
                    selected.append(best)
                    used.append(span)

        deduped: list[FilterRule] = []
        seen: set[tuple[str, str, bool]] = set()
        for f in sorted(selected, key=lambda x: x.span[0]):
            key = (f.column, f.value.lower(), f.negate)
            if key not in seen:
                seen.add(key)
                deduped.append(f)
        return deduped

    def _resolve_targets(
        self,
        q: str,
        col_mentions: list[tuple[str, tuple[int, int]]],
        filters: list[FilterRule],
        filter_cols: set[str],
    ) -> list[str]:
        targets: list[str] = []
        f_spans = [f.span for f in filters]
        for col, sp in col_mentions:
            if any(overlaps(sp, fsp) for fsp in f_spans):
                continue
            is_label = any(
                f.column == col and (
                    (0 <= f.span[0] - sp[1] <= 12 and q[sp[1]:f.span[0]].strip() in ("", "is", "are", "of", "for", "named", "in", "not", "is not"))
                    or sp[0] > f.span[1]
                )
                for f in filters
            )
            if is_label:
                continue
            if col in filter_cols and any(c not in filter_cols for c, _ in col_mentions):
                continue
            if col not in targets:
                targets.append(col)

        if not targets and re.search(r"\bwho\b", q):
            for role, kw in (("Product Owner", r"\b(?:own|owns|owner)\b"), ("Project Manager", r"\b(?:manage|manages|managed)\b"), ("Tech Lead", r"\b(?:lead|leads)\b")):
                if role in self.columns and role not in filter_cols and re.search(kw, q):
                    targets.append(role)
                    break
        return targets

    def _apply_filters(self, filters: list[FilterRule]) -> list[RowRecord]:
        if not filters:
            return list(self.records)
        grouped: dict[str, list[FilterRule]] = defaultdict(list)
        for f in filters:
            grouped[f.column].append(f)

        def matches(rec: RowRecord, f: FilterRule) -> bool:
            if f.column == "__sheet__":
                ok = rec.sheet.lower() == f.value.lower()
            else:
                cell = rec.data.get(f.column, "").lower()
                val = f.value.lower()
                ok = (val in cell) if f.match_type == "subvalue" else (cell == val or (len(val) >= 4 and val in cell))
            return (not ok) if f.negate else ok

        out: list[RowRecord] = []
        for rec in self.records:
            valid = True
            for conds in grouped.values():
                pos = [c for c in conds if not c.negate]
                neg = [c for c in conds if c.negate]
                if (pos and not any(matches(rec, c) for c in pos)) or (neg and not all(matches(rec, c) for c in neg)):
                    valid = False
                    break
            if valid:
                out.append(rec)
        return out

    def _retrieve(self, q: str, filters: list[FilterRule], targets: list[str], intent: str) -> list[RowRecord]:
        if filters:
            hits = self._apply_filters(filters)
            if hits:
                return hits
        elif intent in ("count", "list") or re.search(r"\b(?:all\s+(?:data|rows|records|apps|applications)|everything)\b", q):
            return list(self.records)

        target_toks = {t for tc in targets for t in tokenize(tc)}
        q_toks = [t for t in tokenize(q) if t not in STOPWORDS]
        search_toks = [t for t in q_toks if t not in target_toks] or q_toks
        return self._bm25_search(search_toks, top_k=10)

    def _primary_col(self, records: list[RowRecord], exclude: set[str]) -> str | None:
        avail = list(records[0].data.keys()) if records else self.columns
        for pref in ("application name", "app name", "service name", "project name", "application", "service", "name", "title", "app id", "id"):
            for col in avail:
                if col not in exclude and col.lower().strip() == pref:
                    return col
        role_words = ("manager", "owner", "lead", "architect")
        for pref in ("application", "service", "system", "title", "name", "id"):
            for col in avail:
                if col not in exclude and pref in col.lower() and not any(rw in col.lower() for rw in role_words):
                    return col
        return None

    @staticmethod
    def _filter_label(filters: list[FilterRule]) -> str:
        return ", ".join(
            f"{'Sheet' if f.column == '__sheet__' else f.column} = {'not ' if f.negate else ''}{f.value}"
            for f in filters
        )

    @staticmethod
    def _serialize_rows(records: list[RowRecord], limit: int = 30) -> list[dict[str, Any]]:
        return [{"sheet": r.sheet, "row": r.row_number, "data": r.data} for r in records[:limit]]

    def _answer_group_by(self, q: str, col_mentions: list[tuple[str, tuple[int, int]]], filters: list[FilterRule], targets: list[str]) -> dict[str, Any]:
        group_col = None
        m = re.search(r"\b(?:by|per)\s+([a-z0-9 ]+)", q)
        if m:
            after = m.group(1).strip()
            if after.startswith("sheet"):
                group_col = "__sheet__"
            else:
                for alias in self.sorted_aliases:
                    if after.startswith(alias):
                        group_col = self.alias_to_col[alias]
                        break
        group_col = group_col or (targets[-1] if targets else (col_mentions[-1][0] if col_mentions else "__sheet__"))

        records = self._apply_filters(filters) if filters else list(self.records)
        counts: dict[str, int] = defaultdict(int)
        for rec in records:
            key = rec.sheet if group_col == "__sheet__" else (rec.data.get(group_col) or "(Blank)")
            counts[key] += 1

        label = "Sheet" if group_col == "__sheet__" else group_col
        lines = [f"Breakdown by **{label}** (**{len(records)} total**):"]
        for k, cnt in sorted(counts.items(), key=lambda x: (-x[1], x[0])):
            lines.append(f"- **{k}**: {cnt}")
        return {"answer": "\n".join(lines), "matched_rows": self._serialize_rows(records, 20), "total_matches": len(records)}

    def _answer_count(self, records: list[RowRecord], targets: list[str], filters: list[FilterRule]) -> dict[str, Any]:
        scope = f" for **{self._filter_label(filters)}**" if filters else ""
        if targets:
            col = targets[0]
            uniq = list(OrderedDict.fromkeys(r.data.get(col, "") for r in records if r.data.get(col)))
            if len(uniq) != len(records):
                ans = f"There are **{len(uniq)} unique {col}(s)** across **{len(records)} record(s)**{scope}: {', '.join(uniq)}."
            else:
                ans = f"There are **{len(records)} {col}(s)**{scope}."
        else:
            ans = f"There are **{len(records)} matching record(s)**{scope}."
        return {"answer": ans, "matched_rows": self._serialize_rows(records, 25), "total_matches": len(records)}

    def _answer_lookup(self, records: list[RowRecord], targets: list[str], filters: list[FilterRule]) -> dict[str, Any]:
        if not records:
            return {
                "answer": f"No matching records found in **{self.filename}**. Try searching by a sheet/tower name ({', '.join(s['name'] for s in self.sheets[:5])}), application name, or person.",
                "matched_rows": [],
                "total_matches": 0,
            }

        scope = self._filter_label(filters) if filters else "your query"
        primary_col = self._primary_col(records, exclude=set())

        if len(targets) == 1:
            tcol = targets[0]
            is_primary = (primary_col == tcol)
            label_col = self._primary_col(records, exclude={tcol})
            grouped: OrderedDict[str, list[str]] = OrderedDict()

            for rec in records:
                val = rec.data.get(tcol, "").strip() or "(Blank)"
                if is_primary:
                    bits = [f"Sheet: {rec.sheet}"]
                    for extra in ("Tech Stack", "Status", "Product Owner"):
                        if extra in rec.data and rec.data[extra] and extra != tcol:
                            bits.append(f"{extra}: {rec.data[extra]}")
                            if len(bits) >= 3:
                                break
                    item = " | ".join(bits)
                else:
                    item = rec.data.get(label_col, "") if label_col else f"Row {rec.row_number}"
                grouped.setdefault(val, [])
                if item and item not in grouped[val]:
                    grouped[val].append(item)

            uniq = list(grouped.keys())
            if len(uniq) == 1 and len(records) == 1:
                r = records[0]
                ctx = scope if is_primary else (r.data.get(label_col, scope) if label_col else scope)
                ans = f"The **{tcol}** for **{ctx}** (Sheet: `{r.sheet}`, Row {r.row_number}) is **{uniq[0]}**."
            elif len(uniq) == 1:
                ans = f"The **{tcol}** for **{scope}** is **{uniq[0]}** ({len(records)} matching records)."
            elif is_primary:
                lines = [f"Found **{len(uniq)} {tcol}(s)** matching **{scope}**:"]
                lines.extend(f"- **{v}** ({items[0]})" for v, items in list(grouped.items())[:20])
                ans = "\n".join(lines)
            else:
                lines = [f"Found **{len(uniq)} unique {tcol}(s)** across **{len(records)} record(s)** for **{scope}**:"]
                for v, items in list(grouped.items())[:20]:
                    lines.append(f"- **{v}** — {', '.join(items[:6])}")
                ans = "\n".join(lines)

        elif len(targets) > 1:
            lines = [f"Results for **{', '.join(targets)}** ({scope}):"]
            for r in records[:15]:
                title = r.data.get(primary_col, f"{r.sheet} Row {r.row_number}") if primary_col else f"{r.sheet} Row {r.row_number}"
                vals = " | ".join(f"**{tc}**: {r.data.get(tc, '-')}" for tc in targets)
                lines.append(f"- **{title}** — {vals}")
            ans = "\n".join(lines)

        elif len(records) == 1:
            r = records[0]
            title = r.data.get(primary_col, f"Row {r.row_number}") if primary_col else f"Row {r.row_number}"
            lines = [f"Details for **{title}** (Sheet: `{r.sheet}`, Row {r.row_number}):"]
            lines.extend(f"- **{k}**: {v}" for k, v in r.data.items() if v)
            ans = "\n".join(lines)

        else:
            lines = [f"Found **{len(records)} matching record(s)** for **{scope}**:"]
            for r in records[:10]:
                title = r.data.get(primary_col, f"Row {r.row_number}") if primary_col else f"Row {r.row_number}"
                extras = [f"{k}: {v}" for k, v in r.data.items() if k != primary_col and v][:2]
                lines.append(f"- **{title}** ({r.sheet}) — {' | '.join(extras)}")
            ans = "\n".join(lines)

        return {"answer": ans, "matched_rows": self._serialize_rows(records), "total_matches": len(records)}
