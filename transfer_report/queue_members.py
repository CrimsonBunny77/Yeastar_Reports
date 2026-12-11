"""Direct queue members (Queue overflow report, Summary by agent).

The members file has a QUEUE column ('Queue 1 - Reception <801>', or just the queue number) and an AGENT column
(the person's name). It carries names, not extensions, so members are matched to the CDR's agents by name.
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import BinaryIO

import pandas as pd

from .errors import MappingError
from .mapping import normalise_extension

MEMBER_COLS = ["Queue Number", "Agent"]
QUEUE_HEADERS = ("queue", "queuename", "queuenumber", "quenumber", "que")
AGENT_HEADERS = ("agent", "agentname", "member", "name")


def name_key(name) -> str:
    """Spelling-tolerant key for matching names: accents, case, punctuation and word order are ignored."""
    text = unicodedata.normalize("NFKD", "" if name is None or (isinstance(name, float) and pd.isna(name)) else str(name))
    text = "".join(ch for ch in text if not unicodedata.combining(ch)).casefold()
    return " ".join(sorted(re.sub(r"[^a-z0-9]+", " ", text).split()))


def _queue_number(value) -> str:
    text = "" if value is None or (isinstance(value, float) and pd.isna(value)) else str(value).strip()
    inner = re.search(r"<([^<>]*)>\s*$", text)
    return normalise_extension(pd.Series([inner.group(1) if inner else text])).iloc[0]


def load_queue_members(source: Path | str | BinaryIO) -> tuple[pd.DataFrame, list[str]]:
    """Return (DataFrame[Queue Number, Agent], warnings): one row per direct member of each queue."""
    if isinstance(source, (str, Path)) and not Path(source).exists():
        raise MappingError(f"The queue members file '{Path(source).name}' was not found. "
                           "Place it next to app.py or upload one in the sidebar.")
    try:
        sheets = pd.read_excel(source, sheet_name=None, dtype=str, engine="openpyxl")
    except Exception as exc:  # noqa: BLE001
        raise MappingError("The queue members file could not be read. Make sure it is a valid .xlsx file.") from exc

    frame = None
    for df in sheets.values():
        df.columns = [str(c).strip() for c in df.columns]
        keys = {c: re.sub(r"[^a-z0-9]", "", c.lower()) for c in df.columns}
        q = next((c for h in QUEUE_HEADERS for c, k in keys.items() if k == h), None)
        a = next((c for h in AGENT_HEADERS for c, k in keys.items() if k == h and c != q), None)
        if q is not None and a is not None:
            frame = pd.DataFrame({"Queue Number": df[q].map(_queue_number), "Agent": df[a].fillna("").str.strip()})
            break
    if frame is None:
        raise MappingError("The queue members file needs a QUEUE column and an AGENT column.")

    warnings: list[str] = []
    blank = (frame["Queue Number"] == "") | (frame["Agent"] == "")
    if blank.any():
        warnings.append(f"{int(blank.sum())} row(s) in the queue members file have no queue or no agent and were ignored.")
    frame = frame[~blank]
    dup = frame.assign(_k=frame["Agent"].map(name_key)).duplicated(["Queue Number", "_k"])
    if dup.any():
        warnings.append(f"{int(dup.sum())} repeated member row(s) in the queue members file were ignored.")
    frame = frame[~dup.reindex(frame.index, fill_value=False)]
    if frame.empty:
        raise MappingError("The queue members file contains no usable rows.")
    return frame.reset_index(drop=True), warnings
