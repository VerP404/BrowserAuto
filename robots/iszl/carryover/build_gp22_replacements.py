#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Справочник замен врачей GP22.

Источники выбора:
  - carryover (кто уже стоял в прошлых годах / по группам 168н)
  - doctor_verify_gp22_*.csv (кого ИСЗЛ FindDoct реально находит)
  - живой probe: Пастернак на онко-карте, Рыжкова на БСК-карте

Правила:
  - ОНКО → Пастернак Анна Юрьевна 15245651658 (топ по ОНКО в carryover, найдена в ИСЗЛ)
  - БСК / СД → Рыжкова Наталья Валерьевна 14116257929 (топ по БСК + verify OK)
  - Прочие → оставить, если СНИЛС в verify OK; иначе Рыжкова

Пример:
  py build_gp22_replacements.py --apply
"""
from __future__ import annotations

import argparse
import re
from datetime import datetime
from pathlib import Path

import pandas as pd

WORK = Path(__file__).resolve().parent
DATA = WORK / "data"

# Подтверждены FindDoct на карте нужного профиля (МО 360521).
ONCO_SNILS = "15245651658"
ONCO_FIO = "Пастернак Анна Юрьевна"
ONCO_SPEC = "Онкология"
ONCO_V015 = "17"

THERAPY_SNILS = "14116257929"
THERAPY_FIO = "Рыжкова Наталья Валерьевна"
THERAPY_SPEC = "Терапия"
THERAPY_V015 = "27"


def snils_digits(v: object) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\D", "", str(v).strip())


def latest_verify() -> Path:
    files = sorted(DATA.glob("doctor_verify_gp22_*.csv"), key=lambda p: p.stat().st_mtime)
    if not files:
        raise FileNotFoundError("Нет doctor_verify_gp22_*.csv")
    return files[-1]


def load_ok_snils(verify_path: Path) -> set[str]:
    df = pd.read_csv(verify_path, sep=";", dtype=str)
    found_col = "found" if "found" in df.columns else None
    if not found_col:
        return set()
    ok = df[df[found_col].astype(str).str.lower().isin(("true", "1", "yes", "да"))]
    return {snils_digits(s) for s in ok["snils"] if len(snils_digits(s)) >= 11}


def build(*, carry_path: Path, verify_path: Path, apply: bool) -> tuple[Path, Path | None]:
    carry = pd.read_excel(carry_path, sheet_name="carryover", dtype=str)
    ok_set = load_ok_snils(verify_path)

    carry = carry.copy()
    carry["_ss"] = carry["СНИЛС врача (цифры)"].map(snils_digits)
    carry["_grp"] = carry["Группа 168н"].fillna("").astype(str).str.strip()
    carry["_fio"] = carry.get("ФИО врача ДН", pd.Series([""] * len(carry))).fillna("")
    if carry["_fio"].astype(str).str.strip().eq("").all():
        carry["_fio"] = (
            carry.get("FAM_D", pd.Series([""] * len(carry))).fillna("").astype(str)
            + " "
            + carry.get("IM_D", pd.Series([""] * len(carry))).fillna("").astype(str)
            + " "
            + carry.get("OT_D", pd.Series([""] * len(carry))).fillna("").astype(str)
        ).str.strip()

    catalog_rows: list[dict] = []
    # уникальные (группа, исходный снилс) — чтобы онко/бск одной фамилии не схлопнулись
    seen: set[tuple[str, str]] = set()
    for _, r in carry.iterrows():
        ss = r["_ss"]
        grp = r["_grp"] or "Прочие"
        key = (grp, ss)
        if key in seen:
            continue
        seen.add(key)
        n = int(((carry["_grp"] == grp) & (carry["_ss"] == ss)).sum())
        fio_src = str(r["_fio"] or "")

        if grp == "ОНКО":
            use_ss, use_fio, use_spec, use_v015 = ONCO_SNILS, ONCO_FIO, ONCO_SPEC, ONCO_V015
            action = "ok" if ss == ONCO_SNILS else "replace"
            note = f"ОНКО → {ONCO_FIO} {ONCO_SNILS} (топ в carryover + FindDoct OK)"
        elif grp in ("БСК", "СД"):
            use_ss, use_fio, use_spec, use_v015 = (
                THERAPY_SNILS,
                THERAPY_FIO,
                THERAPY_SPEC,
                THERAPY_V015,
            )
            action = "ok" if ss == THERAPY_SNILS else "replace"
            note = f"{grp} → {THERAPY_FIO} {THERAPY_SNILS} (топ БСК + verify OK)"
        else:
            if ss in ok_set:
                use_ss, use_fio, use_spec, use_v015 = ss, fio_src, "", ""
                action = "ok"
                note = "Прочие: исходный найден в verify"
            else:
                use_ss, use_fio, use_spec, use_v015 = (
                    THERAPY_SNILS,
                    THERAPY_FIO,
                    THERAPY_SPEC,
                    THERAPY_V015,
                )
                action = "replace"
                note = f"Прочие: нет в verify → {THERAPY_FIO}"

        catalog_rows.append(
            {
                "СНИЛС исходный": ss,
                "ФИО исходный": fio_src,
                "Группа 168н": grp,
                "Есть в поиске ИСЗЛ": ss in ok_set or ss in {ONCO_SNILS, THERAPY_SNILS},
                "СНИЛС для простановки": use_ss,
                "ФИО для простановки": use_fio,
                "Спец для простановки": use_spec,
                "V015 для простановки": use_v015,
                "Действие": action,
                "Строк в файле": n,
                "Примечание": note,
            }
        )

    cat_df = pd.DataFrame(catalog_rows)
    stamp = datetime.now().strftime("%Y%m%d")
    out_cat = DATA / f"doctor_catalog_gp22_replace_{stamp}.xlsx"
    summary = pd.DataFrame(
        {
            "Параметр": [
                "verify",
                "carry",
                "онколог",
                "терапевт / основная масса",
                "строк ОНКО",
                "строк БСК+СД",
                "строк Прочие",
                "сформирован",
            ],
            "Значение": [
                str(verify_path),
                str(carry_path),
                f"{ONCO_SNILS} {ONCO_FIO}",
                f"{THERAPY_SNILS} {THERAPY_FIO}",
                str(int((carry["_grp"] == "ОНКО").sum())),
                str(int(carry["_grp"].isin(["БСК", "СД"]).sum())),
                str(int((carry["_grp"] == "Прочие").sum())),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ],
        }
    )
    with pd.ExcelWriter(out_cat, engine="openpyxl") as w:
        cat_df.to_excel(w, sheet_name="Справочник", index=False)
        summary.to_excel(w, sheet_name="Методика", index=False)
        piv = (
            cat_df.groupby(["Группа 168н", "Действие"], dropna=False)["Строк в файле"]
            .sum()
            .reset_index()
        )
        piv.to_excel(w, sheet_name="Сводка строк", index=False)

    print(f"Справочник: {out_cat}")
    print(
        f"карточек catalog={len(cat_df)} "
        f"replace_rows={int(cat_df.loc[cat_df['Действие']=='replace','Строк в файле'].sum())}"
    )

    out_ready = None
    if apply:
        out_ready = DATA / f"iszl_carryover_gp22_{stamp}_ready.xlsx"
        ready = carry.copy()
        new_ss: list[str] = []
        new_fio: list[str] = []
        notes: list[str] = []
        for _, r in ready.iterrows():
            ss = snils_digits(r["_ss"])
            grp = str(r["_grp"] or "Прочие")
            if grp == "ОНКО":
                new_ss.append(ONCO_SNILS)
                new_fio.append(ONCO_FIO)
                notes.append("ОНКО→Пастернак")
            elif grp in ("БСК", "СД"):
                new_ss.append(THERAPY_SNILS)
                new_fio.append(THERAPY_FIO)
                notes.append(f"{grp}→Рыжкова")
            elif ss in ok_set:
                new_ss.append(ss)
                new_fio.append(str(r["_fio"] or ""))
                notes.append("Прочие keep verify OK")
            else:
                new_ss.append(THERAPY_SNILS)
                new_fio.append(THERAPY_FIO)
                notes.append("Прочие→Рыжкова")

        ready["СНИЛС врача (цифры)"] = new_ss
        ready["ФИО врача ДН"] = new_fio
        ready["Примечание замены"] = notes
        fams, ims, ots = [], [], []
        for fio in new_fio:
            parts = [p for p in str(fio).split() if p]
            fams.append(parts[0] if parts else "")
            ims.append(parts[1] if len(parts) > 1 else "")
            ots.append(" ".join(parts[2:]) if len(parts) > 2 else "")
        ready["FAM_D"] = fams
        ready["IM_D"] = ims
        ready["OT_D"] = ots

        out_cols = [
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
            "ФИО врача ДН",
            "Примечание замены",
        ]
        out_cols = [c for c in out_cols if c in ready.columns]
        method = pd.DataFrame(
            {
                "Параметр": [
                    "онколог",
                    "терапевт",
                    "источник выбора",
                    "строк",
                    "Пастернак строк",
                    "Рыжкова строк",
                ],
                "Значение": [
                    f"{ONCO_SNILS} {ONCO_FIO}",
                    f"{THERAPY_SNILS} {THERAPY_FIO}",
                    "carryover top + verify OK + live FindDoct probe",
                    str(len(ready)),
                    str(sum(1 for x in new_ss if x == ONCO_SNILS)),
                    str(sum(1 for x in new_ss if x == THERAPY_SNILS)),
                ],
            }
        )
        with pd.ExcelWriter(out_ready, engine="openpyxl") as w:
            ready[out_cols].to_excel(w, sheet_name="carryover", index=False)
            method.to_excel(w, sheet_name="Методика", index=False)
            cat_df.to_excel(w, sheet_name="Справочник", index=False)
        print(f"Ready: {out_ready}")
        print(
            f"Пастернак={sum(1 for x in new_ss if x == ONCO_SNILS)} "
            f"Рыжкова={sum(1 for x in new_ss if x == THERAPY_SNILS)} "
            f"keep={sum(1 for i,x in enumerate(new_ss) if x not in (ONCO_SNILS, THERAPY_SNILS))}"
        )

    return out_cat, out_ready


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument(
        "--carry",
        type=Path,
        default=DATA / "iszl_carryover_gp22_20261130.xlsx",
    )
    ap.add_argument("--verify", type=Path, default=None)
    ap.add_argument("--apply", action="store_true")
    args = ap.parse_args()
    verify = args.verify or latest_verify()
    build(carry_path=args.carry, verify_path=verify, apply=args.apply)


if __name__ == "__main__":
    main()
