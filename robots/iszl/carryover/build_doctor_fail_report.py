#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Сводка врачей, которые не прошли в carryover, + кандидаты на замену той же спец."""
from __future__ import annotations

import csv
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd

DATA = Path(__file__).resolve().parent / "data"
ISZL_DIR = Path(r"D:/Projects/MosaicMedProject/scripts/дн исзл/выгрузки/2026_11_26")
OUT = DATA / "doctors_fail_replace_20261126.xlsx"


def pick(df: pd.DataFrame, *names: str) -> str | None:
    lower = {str(c).strip().lower(): c for c in df.columns}
    for n in names:
        if n.lower() in lower:
            return lower[n.lower()]
    return None


def is_doctor_fail(msg: str) -> bool:
    return "Пробовали:" in (msg or "")


def main() -> None:
    rows: list[dict] = []
    for f in sorted(DATA.glob("carryover_result_*.csv")):
        with f.open(encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                r["_file"] = f.name
                rows.append(r)
    print(f"result rows: {len(rows)}")

    fail = [
        r
        for r in rows
        if r.get("status") == "error" and is_doctor_fail(r.get("message") or "")
    ]
    ok = [r for r in rows if r.get("status") in ("ok", "skip")]
    print(f"doctor fail rows: {len(fail)}, ok/skip: {len(ok)}")

    inputs = []
    for name in (
        "iszl_carryover_remaining_20261126.xlsx",
        "iszl_carryover_from_report_20261126.xlsx",
    ):
        p = DATA / name
        if p.exists():
            inputs.append(pd.read_excel(p, dtype=str))
    inp = pd.concat(inputs, ignore_index=True) if inputs else pd.DataFrame()

    key = None
    c_fio = c_ss = c_fam = c_im = c_ot = None
    if len(inp):
        c_enp = pick(inp, "ЕНП", "enp")
        c_ldw = pick(inp, "ldwID", "ldw_id")
        c_fio = pick(inp, "ФИО врача ДН")
        c_ss = pick(inp, "СНИЛС врача (цифры)", "СНИЛС врача")
        c_fam, c_im, c_ot = pick(inp, "FAM_D"), pick(inp, "IM_D"), pick(inp, "OT_D")
        inp["_ldw"] = inp[c_ldw].astype(str).str.strip()
        key = inp.drop_duplicates("_ldw", keep="first").set_index("_ldw")
        print(f"input rows: {len(inp)}, uniq ldw: {len(key)}")

    frames = []
    usecols = {"ldwID", "SS_D", "SPEC_D", "SpecV015", "FAM_D", "IM_D", "OT_D", "ENP"}
    for f in sorted(ISZL_DIR.glob("Report_*.csv")):
        df = pd.read_csv(
            f,
            sep=";",
            encoding="cp1251",
            dtype=str,
            usecols=lambda c: c in usecols,
        )
        frames.append(df)
    iszl = pd.concat(frames, ignore_index=True)
    iszl["ldwID"] = (
        iszl["ldwID"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    )
    iszl["SS_D"] = (
        iszl["SS_D"]
        .astype(str)
        .str.replace("`", "", regex=False)
        .str.replace(r"\D", "", regex=True)
    )

    spec_by_ldw: dict[str, tuple[str, str]] = {}
    spec_by_ss: dict[str, tuple[str, str, str]] = {}
    for _, r in iszl.iterrows():
        ldw = str(r.get("ldwID") or "").strip()
        spec = str(r.get("SPEC_D") or "").strip()
        v015 = str(r.get("SpecV015") or "").strip()
        if ldw and ldw != "nan" and ldw not in spec_by_ldw and (spec or v015):
            spec_by_ldw[ldw] = (spec, v015)
        ss = str(r.get("SS_D") or "").strip()
        if ss and ss not in spec_by_ss and (spec or v015):
            fio = " ".join(
                x
                for x in (
                    str(r.get("FAM_D") or "").strip(),
                    str(r.get("IM_D") or "").strip(),
                    str(r.get("OT_D") or "").strip(),
                )
                if x and x != "nan"
            )
            spec_by_ss[ss] = (spec, v015, fio)
    print(f"spec_by_ldw={len(spec_by_ldw)}, spec_by_ss={len(spec_by_ss)}")

    fail_docs: dict[str, dict] = defaultdict(
        lambda: {
            "count": 0,
            "enps": [],
            "ldws": [],
            "tried": "",
            "spec": "",
            "v015": "",
            "fio": "",
            "snils": "",
        }
    )

    for r in fail:
        enp = (r.get("enp") or "").strip()
        ldw = (r.get("ldw_id") or "").strip()
        msg = r.get("message") or ""
        fio = ""
        snils = ""
        if key is not None and ldw in key.index:
            row = key.loc[ldw]
            if isinstance(row, pd.DataFrame):
                row = row.iloc[0]
            fio = str(row[c_fio] if c_fio else "").strip()
            snils = str(row[c_ss] if c_ss else "").strip()
            if (not fio or fio == "nan") and c_fam:
                parts = []
                for c in (c_fam, c_im, c_ot):
                    if not c:
                        continue
                    v = str(row.get(c, "")).strip()
                    if v and v != "nan":
                        parts.append(v)
                fio = " ".join(parts)
        if not fio:
            m = re.search(r"['\"]([^'\"\d][^'\"]{3,})['\"]", msg)
            if m:
                fio = m.group(1).strip()
        sns = re.findall(r"\d{11}", msg)
        if sns and not snils:
            snils = sns[0]
        if snils == "nan":
            snils = ""
        if fio == "nan":
            fio = ""

        spec, v015 = spec_by_ldw.get(ldw, ("", ""))
        if not spec and snils and snils in spec_by_ss:
            spec, v015, fio2 = spec_by_ss[snils]
            fio = fio or fio2

        doc_key = snils or fio or f"ldw:{ldw}"
        d = fail_docs[doc_key]
        d["count"] += 1
        d["fio"] = d["fio"] or fio
        d["snils"] = d["snils"] or snils
        d["spec"] = d["spec"] or spec
        d["v015"] = d["v015"] or v015
        if not d["tried"] and "Пробовали:" in msg:
            d["tried"] = msg[msg.find("Пробовали:") :][:240]
        if enp and len(d["enps"]) < 8:
            d["enps"].append(enp)
        if ldw and len(d["ldws"]) < 8:
            d["ldws"].append(ldw)

    ok_docs: dict[str, dict] = defaultdict(
        lambda: {"count": 0, "fio": "", "snils": "", "spec": "", "v015": ""}
    )
    for r in ok:
        ldw = (r.get("ldw_id") or "").strip()
        snils_used = (r.get("snils_used") or "").strip()
        fio = ""
        snils = snils_used if re.fullmatch(r"\d{11}", snils_used or "") else ""
        if key is not None and ldw in key.index:
            row = key.loc[ldw]
            if isinstance(row, pd.DataFrame):
                row = row.iloc[0]
            fio = str(row[c_fio] if c_fio else "").strip()
            if not snils:
                snils = str(row[c_ss] if c_ss else "").strip()
            if not fio and snils_used and not re.fullmatch(r"\d{11}", snils_used):
                fio = snils_used
        spec, v015 = spec_by_ldw.get(ldw, ("", ""))
        if snils and snils in spec_by_ss:
            s2, v2, f2 = spec_by_ss[snils]
            spec = spec or s2
            v015 = v015 or v2
            fio = fio or f2
        doc_key = snils or fio or ldw
        d = ok_docs[doc_key]
        d["count"] += 1
        d["fio"] = d["fio"] or fio
        d["snils"] = d["snils"] or snils
        d["spec"] = d["spec"] or spec
        d["v015"] = d["v015"] or v015

    fail_df = pd.DataFrame(
        [
            {
                "СНИЛС врача": v["snils"],
                "ФИО врача ДН": v["fio"],
                "Специальность SPEC_D": v["spec"],
                "Код спец SpecV015": v["v015"],
                "Ошибок (строк)": v["count"],
                "Примеры ЕНП": ", ".join(v["enps"]),
                "Примеры ldwID": ", ".join(v["ldws"]),
                "Что пробовали": v["tried"],
            }
            for v in fail_docs.values()
        ]
    ).sort_values(
        ["Специальность SPEC_D", "Ошибок (строк)"], ascending=[True, False]
    )

    ok_df = pd.DataFrame(
        [
            {
                "СНИЛС врача": v["snils"],
                "ФИО врача ДН": v["fio"],
                "Специальность SPEC_D": v["spec"],
                "Код спец SpecV015": v["v015"],
                "Успешных (ok/skip)": v["count"],
            }
            for v in ok_docs.values()
        ]
    ).sort_values(
        ["Специальность SPEC_D", "Успешных (ok/skip)"], ascending=[True, False]
    )

    ok_by_v015: dict[str, list] = defaultdict(list)
    ok_by_spec: dict[str, list] = defaultdict(list)
    for _, r in ok_df.iterrows():
        if r["Код спец SpecV015"]:
            ok_by_v015[str(r["Код спец SpecV015"])].append(r)
        if r["Специальность SPEC_D"]:
            ok_by_spec[str(r["Специальность SPEC_D"])].append(r)

    sug_rows = []
    for _, r in fail_df.iterrows():
        v015 = str(r["Код спец SpecV015"] or "")
        spec = str(r["Специальность SPEC_D"] or "")
        pool = ok_by_v015.get(v015) or ok_by_spec.get(spec) or []
        cands = []
        for c in pool[:6]:
            if c["СНИЛС врача"] and c["СНИЛС врача"] == r["СНИЛС врача"]:
                continue
            if c["ФИО врача ДН"] and c["ФИО врача ДН"] == r["ФИО врача ДН"]:
                continue
            cands.append(
                f"{c['ФИО врача ДН']} | {c['СНИЛС врача']} | ok={c['Успешных (ok/skip)']}"
            )
        row = r.to_dict()
        row["Кандидаты на замену (та же спец)"] = (
            " || ".join(cands)
            if cands
            else "(нет успешных с той же спец в этом прогоне — подставьте вручную)"
        )
        sug_rows.append(row)
    sug_df = pd.DataFrame(sug_rows)

    with pd.ExcelWriter(OUT, engine="openpyxl") as w:
        sug_df.to_excel(w, sheet_name="Не проходят + замена", index=False)
        fail_df.to_excel(w, sheet_name="Не проходят", index=False)
        ok_df.to_excel(w, sheet_name="Проходят", index=False)
        pd.DataFrame(
            {
                "Параметр": [
                    "Doctor fail строк",
                    "Уник. врачей fail",
                    "Ok/skip строк",
                    "Уник. врачей ok",
                    "Специальность",
                    "Файл",
                ],
                "Значение": [
                    len(fail),
                    len(fail_df),
                    len(ok),
                    len(ok_df),
                    "SPEC_D + SpecV015 из ИСЗЛ; замена сначала по SpecV015, иначе по SPEC_D",
                    str(OUT),
                ],
            }
        ).to_excel(w, sheet_name="Методика", index=False)

    print(f"OUT: {OUT}")
    print(f"fail unique doctors: {len(fail_df)}, ok unique: {len(ok_df)}")
    if len(fail_df):
        print(fail_df.head(12).to_string(index=False))


if __name__ == "__main__":
    main()
