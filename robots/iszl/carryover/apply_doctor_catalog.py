#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Прогон файла простановки через справочник врачей.

- СНИЛС, которых нет в поиске ИСЗЛ → замена на СНИЛС из справочника
- строки без замены (no_replacement) можно выкинуть (--drop-unresolved)
- на выходе упрощённый файл: ЕНП, МКБ, ldwID, pID, pdwID, СНИЛС врача (цифры), Год плана
  (без ФИО/вариантов — робот ставит только по СНИЛС)

Пример:
  py apply_doctor_catalog.py --carry data/iszl_carryover_gp3_20261130.xlsx --catalog data/doctor_catalog_gp3_20261130.xlsx --out data/iszl_carryover_gp3_20261130_ready.xlsx
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

import pandas as pd

DATA = Path(__file__).resolve().parent / "data"


def snils_digits(v: object) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\D", "", str(v).strip())


def apply(
    carry_path: Path,
    catalog_path: Path,
    out_path: Path,
    *,
    drop_unresolved: bool = True,
) -> Path:
    carry = pd.read_excel(carry_path, sheet_name="carryover", dtype=str)
    cat = pd.read_excel(catalog_path, sheet_name="Справочник", dtype=str)

    # нормализуем имена колонок справочника
    rename = {}
    for c in cat.columns:
        cl = str(c).strip().lower()
        if "исходн" in cl and "снилс" in cl:
            rename[c] = "snils_src"
        elif "снилс для" in cl or (cl.startswith("снилс") and "простанов" in cl):
            rename[c] = "snils_use"
        elif "фио для" in cl:
            rename[c] = "fio_use"
        elif "действие" in cl:
            rename[c] = "action"
        elif "примечание" in cl:
            rename[c] = "note"
        elif "фио исход" in cl:
            rename[c] = "fio_src"
    cat = cat.rename(columns=rename)
    if "snils_src" not in cat.columns:
        # fallback english
        if "snils_src" not in cat.columns and "СНИЛС исходный" in cat.columns:
            cat = cat.rename(columns={"СНИЛС исходный": "snils_src"})
    cat["snils_src"] = cat["snils_src"].map(snils_digits)
    if "snils_use" in cat.columns:
        cat["snils_use"] = cat["snils_use"].map(snils_digits)
    else:
        cat["snils_use"] = ""
    if "action" not in cat.columns:
        cat["action"] = ""
    if "fio_use" not in cat.columns:
        cat["fio_use"] = ""
    if "note" not in cat.columns:
        cat["note"] = ""

    mapping = cat.set_index("snils_src")[["snils_use", "fio_use", "action", "note"]].to_dict(
        "index"
    )

    carry = carry.copy()
    carry["_ss"] = carry["СНИЛС врача (цифры)"].map(snils_digits)

    actions = []
    snils_new = []
    fio_new = []
    notes = []
    for ss in carry["_ss"]:
        info = mapping.get(ss)
        if not info:
            actions.append("unmapped")
            snils_new.append(ss)
            fio_new.append("")
            notes.append("нет в справочнике")
            continue
        act = str(info.get("action") or "")
        use = snils_digits(info.get("snils_use"))
        if act == "no_replacement" or not use:
            actions.append("no_replacement")
            snils_new.append("")
            fio_new.append("")
            notes.append(str(info.get("note") or "нет замены"))
        elif act == "replace":
            actions.append("replace")
            snils_new.append(use)
            fio_new.append(str(info.get("fio_use") or ""))
            notes.append(f"{ss} → {use}")
        else:
            actions.append("ok")
            snils_new.append(use or ss)
            fio_new.append(str(info.get("fio_use") or ""))
            notes.append("")

    carry["СНИЛС врача (цифры)"] = snils_new
    carry["ФИО врача ДН"] = fio_new
    # разбор ФИО для FAM/IM/OT если есть
    fams, ims, ots = [], [], []
    for fio in fio_new:
        parts = [p for p in str(fio).split() if p]
        fams.append(parts[0] if parts else "")
        ims.append(parts[1] if len(parts) > 1 else "")
        ots.append(" ".join(parts[2:]) if len(parts) > 2 else "")
    if "FAM_D" in carry.columns:
        carry["FAM_D"] = fams
        carry["IM_D"] = ims
        carry["OT_D"] = ots
    carry["catalog_action"] = actions
    carry["catalog_note"] = notes

    before = len(carry)
    if drop_unresolved:
        carry = carry[carry["СНИЛС врача (цифры)"].astype(str).str.len() >= 11].copy()
    dropped = before - len(carry)

    # упрощённый лист под робота (только нужное)
    ready_cols = [
        c
        for c in [
            "ЕНП",
            "МКБ",
            "ldwID",
            "pID",
            "pdwID",
            "СНИЛС врача (цифры)",
            "Год плана",
            "Годы источника",
            "Группа 168н",
            "Причина",
        ]
        if c in carry.columns
    ]
    ready = carry[ready_cols].copy()

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as w:
        ready.to_excel(w, sheet_name="carryover", index=False)
        ws = w.sheets["carryover"]
        for col_idx in range(1, len(ready_cols) + 1):
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row=row_idx, column=col_idx).number_format = "@"
        carry.to_excel(w, sheet_name="полный с пометками", index=False)
        pd.DataFrame(
            {
                "Параметр": [
                    "Исходный файл",
                    "Справочник",
                    "Строк до",
                    "Строк после",
                    "Отброшено (нет замены)",
                    "ok",
                    "replace",
                    "Сформирован",
                ],
                "Значение": [
                    str(carry_path),
                    str(catalog_path),
                    str(before),
                    str(len(carry)),
                    str(dropped),
                    str(int((carry["catalog_action"] == "ok").sum()))
                    if len(carry)
                    else "0",
                    str(int((carry["catalog_action"] == "replace").sum()))
                    if len(carry)
                    else "0",
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ],
            }
        ).to_excel(w, sheet_name="Методика", index=False)

    print(
        f"Готово: {out_path} | было {before} → {len(carry)} "
        f"(отброшено {dropped})"
    )
    return out_path


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--carry", type=Path, required=True)
    ap.add_argument("--catalog", type=Path, required=True)
    ap.add_argument("--out", type=Path, default=None)
    ap.add_argument(
        "--keep-unresolved",
        action="store_true",
        help="Не удалять строки без замены",
    )
    args = ap.parse_args()
    out = args.out or args.carry.with_name(args.carry.stem + "_ready.xlsx")
    apply(
        args.carry,
        args.catalog,
        out,
        drop_unresolved=not args.keep_unresolved,
    )


if __name__ == "__main__":
    main()
