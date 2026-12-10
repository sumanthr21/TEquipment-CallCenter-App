"""Column layout of the 'Call centre' sheet.

A Month | B Name | C Date | D Week | E Conversation Link | F Email Type | G Query Type | H Type | I Comments | J Status
K..M depend on the agent's EOD layout, exactly as the master already stores them:
  EOD with the True/False column (Ashok, Guru, Santha):  K = 1/0 flag, L = customer, M = sales order
  EOD without it (Indhu):                                 K = customer, L = sales order
"""
from __future__ import annotations

import config
from xlsx_append import append_rows


def append_callcentre(master_bytes: bytes, rows) -> bytes:
    data = []
    for r in rows:
        row = {"A": r.month_label, "B": r.name, "C": r.date, "D": r.week_label, "E": r.link,
               "F": r.email_type, "G": r.query_type, "H": r.type_, "I": r.comments, "J": r.status}
        if r.has_flag_col:
            row.update({"K": r.flag, "L": r.customer, "M": r.so})
        else:
            row.update({"K": r.customer, "L": r.so})
        data.append(row)
    return append_rows(master_bytes, config.DATA_SHEET, data, "ABCDEFGHIJKLM",
                       style_alias={"K": "J", "L": "J", "M": "J"})
