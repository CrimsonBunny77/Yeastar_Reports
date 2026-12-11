"""Overflow departments: calls that reach an extension after a transfer from certain departments.

In department_mapping.xlsx a row with a ``Transfers From`` value (e.g. "Reception, Customer Care") says: this extension
also works for this department, but only on calls that came to it after a transfer made by one of those departments.
Every other call of the extension stays with its normal department, so nothing is counted twice.

  * Call reports (call list, extension stats, performance detail): an inbound leg on the extension counts for the
    overflow department when its call contains a transfer made by an extension that was in one of the listed
    departments at the time of the transfer, whoever the transfer was to (so a call passed on through another
    extension still counts).
  * Transfer report: a transfer from one of the listed departments straight to the extension is a transfer to the
    overflow department (indirect hops are not transfers to the extension, so they are not included there).
"""
from __future__ import annotations

import pandas as pd

from .loader import parse_times, read_cdr_file
from .mapping import department_at, normalise_extension


def overflow_call_ids(name: str, data: bytes, mapping: pd.DataFrame, rules: dict, dayfirst: bool) -> dict[str, set]:
    """{overflow department: IDs of the calls in this file that contain a transfer by one of its source departments}."""
    if not rules:
        return {}
    frame = read_cdr_file(name, data, dayfirst).frame
    if frame.empty:
        return {d: set() for d in rules}
    source = department_at(mapping, normalise_extension(frame["TransferFrom"]), parse_times(frame["Time"], dayfirst))
    return {d: set(frame.loc[source.isin(r["sources"]), "ID"]) for d, r in rules.items()}


def merge_flagged(a: dict[str, set], b: dict[str, set]) -> dict[str, set]:
    return {d: set(a.get(d, ())) | set(b.get(d, ())) for d in set(a) | set(b)}


def apply_overflow(dept: pd.Series, ext: pd.Series, call_id: pd.Series, flagged: dict[str, set], rules: dict,
                   eligible: pd.Series | None = None) -> pd.Series:
    """``dept`` with the overflow department put in for rows on an overflow extension in a flagged call.
    ``eligible`` (optional) limits this to some rows, e.g. inbound legs only."""
    out = dept
    for d, rule in rules.items():
        hit = ext.isin(rule["exts"]) & call_id.isin(flagged.get(d, set()))
        if eligible is not None:
            hit = hit & eligible
        if hit.any():  # otherwise leave the column exactly as it was
            out = out.astype(object).mask(hit, d)
    return out


def transfer_overflow(to_dept: pd.Series, to_ext: pd.Series, from_dept: pd.Series, rules: dict) -> pd.Series:
    """Transfer report: the To Department with direct transfers from a source department moved to the overflow one."""
    out = to_dept
    for d, rule in rules.items():
        hit = to_ext.isin(rule["exts"]) & from_dept.isin(rule["sources"])
        if hit.any():
            out = out.astype(object).mask(hit, d)
    return out
