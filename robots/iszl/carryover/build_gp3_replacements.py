#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Справочник замен врачей GP3 по результатам verify + правилам:

- ОНКО → любой найденный онколог (из verify OK)
- БСК / СД → Голландцев 14804383159 (терапия / лечебное дело)
- Прочие с профилем терапия/леч.дело/ОВП (V015 1/16/27) → Голландцев
- Прочие остальные → лучший кандидат той же SpecV015 из отчётов ИСЗЛ
  (не из списка NO verify), иначе fallback по SPEC_D, иначе Голландцев

Пишет:
  data/doctor_catalog_gp3_replace_YYYYMMDD.xlsx
  data/iszl_carryover_gp3_YYYYMMDD_ready.xlsx  (если --apply)

Пример:
  py build_gp3_replacements.py
  py build_gp3_replacements.py --apply
"""
from __future__ import annotations

import argparse
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd

WORK = Path(__file__).resolve().parent
DATA = WORK / "data"
MED = Path(r"D:/Projects/MosaicMedProject/scripts") / "дн исзл"

HOLLANDSEV = "14804383159"
HOLLANDSEV_FIO = "Голландцев Алексей Андреевич"
HOLLANDSEV_SPEC = "Лечебное дело"
HOLLANDSEV_V015 = "1"
# Подтверждён вручную в ИСЗЛ (поиск по СНИЛС, МО 360025).
# Автопроверка через «выбранного пациента» недостоверна — список врачей зависит от карточки.
FORCE_OK_SNILS = {
    HOLLANDSEV: {
        "fio": HOLLANDSEV_FIO,
        "fam": "Голландцев",
        "im": "Алексей",
        "ot": "Андреевич",
        "spec": HOLLANDSEV_SPEC,
        "v015": HOLLANDSEV_V015,
    }
}

# терапия / леч.дело / ОВП → Голландцев
THERAPY_V015 = {"1", "16", "27"}
THERAPY_SPEC_SUB = ("лечебн", "терап", "общая врачеб", "семейная")


def snils_digits(v: object) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\D", "", str(v).strip())


def split_fio(fio: str) -> tuple[str, str, str]:
    parts = [p for p in str(fio or "").split() if p]
    return (
        parts[0] if parts else "",
        parts[1] if len(parts) > 1 else "",
        " ".join(parts[2:]) if len(parts) > 2 else "",
    )


def iszl_dir() -> Path:
    base = MED / "выгрузки"
    dirs = sorted(
        (p for p in base.iterdir() if p.is_dir() and list(p.glob("Report_*.csv"))),
        key=lambda p: p.name,
    )
    if not dirs:
        raise FileNotFoundError(base)
    return dirs[-1]


def load_doctor_pool(iszl: Path) -> dict[str, dict]:
    docs: dict[str, dict] = {}
    for f in sorted(iszl.glob("Report_*.csv")):
        df = pd.read_csv(
            f,
            sep=";",
            encoding="cp1251",
            dtype=str,
            usecols=lambda c: c
            in {"SS_D", "FAM_D", "IM_D", "OT_D", "SPEC_D", "SpecV015"},
        )
        for _, r in df.iterrows():
            ss = snils_digits(str(r.get("SS_D") or "").replace("`", ""))
            if len(ss) < 11:
                continue
            fam = str(r.get("FAM_D") or "").replace("`", "").strip()
            im = str(r.get("IM_D") or "").replace("`", "").strip()
            ot = str(r.get("OT_D") or "").replace("`", "").strip()
            spec = str(r.get("SPEC_D") or "").strip()
            v015 = str(r.get("SpecV015") or "").strip()
            if v015.lower() == "nan":
                v015 = ""
            if spec.lower() == "nan":
                spec = ""
            if ss not in docs:
                docs[ss] = {
                    "snils": ss,
                    "fam": fam,
                    "im": im,
                    "ot": ot,
                    "fio": " ".join(x for x in (fam, im, ot) if x),
                    "spec": spec,
                    "v015": v015,
                    "n": 0,
                }
            d = docs[ss]
            d["n"] += 1
            if fam and not d["fam"]:
                d["fam"], d["im"], d["ot"] = fam, im, ot
                d["fio"] = " ".join(x for x in (fam, im, ot) if x)
            if spec and not d["spec"]:
                d["spec"] = spec
            if v015 and not d["v015"]:
                d["v015"] = v015
    return docs


def latest_verify() -> Path:
    """Основной прогон по gp3_doc (много строк), не короткий probe замен."""
    files = sorted(DATA.glob("doctor_verify_gp3_*.xlsx"))
    if not files:
        raise FileNotFoundError("Нет doctor_verify_gp3_*.xlsx")
    best = None
    best_n = -1
    for f in files:
        try:
            df = pd.read_excel(f, sheet_name="Проверка", dtype=str)
            n = len(df)
        except Exception:
            continue
        if n > best_n:
            best_n = n
            best = f
    if best is None:
        raise FileNotFoundError("Не удалось прочитать doctor_verify_gp3_*.xlsx")
    return best


def latest_carry() -> Path:
    files = sorted(DATA.glob("iszl_carryover_gp3_*.xlsx"))
    files = [f for f in files if "_ready" not in f.name]
    if not files:
        raise FileNotFoundError("Нет iszl_carryover_gp3_*.xlsx")
    return files[-1]


def is_therapy_profile(v015: str, spec: str) -> bool:
    if v015 in THERAPY_V015:
        return True
    sl = (spec or "").lower()
    return any(k in sl for k in THERAPY_SPEC_SUB)


def build(
    *,
    verify_path: Path | None = None,
    carry_path: Path | None = None,
    apply: bool = False,
) -> tuple[Path, Path | None]:
    verify_path = verify_path or latest_verify()
    carry_path = carry_path or latest_carry()
    iszl = iszl_dir()
    pool = load_doctor_pool(iszl)

    ver = pd.read_excel(verify_path, sheet_name="Проверка", dtype=str)
    ver["found"] = ver["found"].astype(str).str.lower().isin(["true", "1", "yes"])
    ver["snils"] = ver["snils"].map(snils_digits)
    ok_rows = ver[ver["found"]].copy()
    no_set = set(ver.loc[~ver["found"], "snils"])
    ok_set = set(ok_rows["snils"])

    onco = []
    for _, r in ok_rows.iterrows():
        spec = str(r.get("spec") or "")
        v015 = str(r.get("v015") or "")
        if v015 == "17" or "онкол" in spec.lower():
            onco.append(
                {
                    "snils": r["snils"],
                    "fio": str(r.get("fio") or ""),
                    "fam": str(r.get("fam") or ""),
                    "im": str(r.get("im") or ""),
                    "ot": str(r.get("ot") or ""),
                    "spec": spec or "Онкология",
                    "v015": v015 or "17",
                }
            )
    if not onco:
        raise RuntimeError("В verify нет ни одного онколога OK")
    onco_use = onco[0]  # любой из найденных

    holland = pool.get(HOLLANDSEV) or {
        "snils": HOLLANDSEV,
        "fio": HOLLANDSEV_FIO,
        "fam": "Голландцев",
        "im": "Алексей",
        "ot": "Андреевич",
        "spec": HOLLANDSEV_SPEC,
        "v015": HOLLANDSEV_V015,
        "n": 0,
    }

    # кандидаты по V015 / SPEC:
    # - не из NO verify (если только они проверены через карточку пациента — список шумный)
    # - FORCE_OK всегда в пуле
    # - для терапии предпочитаем Голландцева
    by_v015: dict[str, list[dict]] = defaultdict(list)
    by_spec: dict[str, list[dict]] = defaultdict(list)
    for ss, d in pool.items():
        if ss in no_set and ss not in FORCE_OK_SNILS and ss not in ok_set:
            # оставляем в пуле только если нет альтернатив позже; пока пропускаем NO
            continue
        by_v015[d["v015"]].append(d)
        if d["spec"]:
            by_spec[d["spec"]].append(d)
    # принудительно добавить Голландцева в терапию/леч.дело
    h = {
        "snils": HOLLANDSEV,
        "fio": HOLLANDSEV_FIO,
        "fam": "Голландцев",
        "im": "Алексей",
        "ot": "Андреевич",
        "spec": HOLLANDSEV_SPEC,
        "v015": HOLLANDSEV_V015,
        "n": 10**9,
    }
    for v015 in THERAPY_V015 | {HOLLANDSEV_V015, "27", "16", "1"}:
        by_v015[v015] = [h] + [c for c in by_v015.get(v015, []) if c["snils"] != HOLLANDSEV]
    by_spec[HOLLANDSEV_SPEC] = [h] + [
        c for c in by_spec.get(HOLLANDSEV_SPEC, []) if c["snils"] != HOLLANDSEV
    ]
    by_spec["Терапия"] = [h] + [
        c for c in by_spec.get("Терапия", []) if c["snils"] != HOLLANDSEV
    ]
    for k in by_v015:
        by_v015[k].sort(key=lambda x: -x["n"])
    for k in by_spec:
        by_spec[k].sort(key=lambda x: -x["n"])

    carry = pd.read_excel(carry_path, sheet_name="carryover", dtype=str)
    carry["_ss"] = carry["СНИЛС врача (цифры)"].map(snils_digits)
    # доминирующая группа и спец по СНИЛС
    def mode_or_first(s: pd.Series) -> str:
        s = s.dropna().astype(str)
        s = s[s.str.lower() != "nan"]
        if s.empty:
            return ""
        return s.value_counts().index[0]

    snils_meta = (
        carry.groupby("_ss", as_index=False)
        .agg(
            group=("Группа 168н", mode_or_first),
            fam=("FAM_D", "first"),
            fio=("ФИО врача ДН", "first"),
            rows=("ЕНП", "count"),
        )
        .rename(columns={"_ss": "snils_src"})
    )
    found_map = ver.set_index("snils")["found"].to_dict()
    fio_found = ver.set_index("snils")["fio"].to_dict()
    spec_found = ver.set_index("snils")["spec"].to_dict()
    v015_found = ver.set_index("snils")["v015"].to_dict()

    catalog = []
    for _, row in snils_meta.iterrows():
        ss = row["snils_src"]
        grp = str(row["group"] or "")
        src = pool.get(ss) or {}
        v015_src = src.get("v015") or ""
        spec_src = src.get("spec") or ""
        fio_src = src.get("fio") or str(row["fio"] or "")
        found = bool(found_map.get(ss)) or ss in FORCE_OK_SNILS

        if found:
            catalog.append(
                {
                    "СНИЛС исходный": ss,
                    "ФИО исходный": fio_src or fio_found.get(ss, ""),
                    "Группа 168н": grp,
                    "Спец исходная": spec_src or spec_found.get(ss, ""),
                    "V015 исходный": v015_src or v015_found.get(ss, ""),
                    "Есть в поиске ИСЗЛ": True,
                    "СНИЛС для простановки": ss,
                    "ФИО для простановки": fio_found.get(ss) or fio_src,
                    "Спец для простановки": spec_found.get(ss) or spec_src,
                    "V015 для простановки": v015_found.get(ss) or v015_src,
                    "Действие": "ok",
                    "Строк в файле": int(row["rows"]),
                    "Примечание": "найден в поиске ИСЗЛ",
                }
            )
            continue

        # правила замены
        action = "replace"
        note = ""
        use = None

        if grp == "ОНКО" or v015_src == "17" or "онкол" in spec_src.lower():
            use = onco_use
            note = f"ОНКО → {use['snils']} (из verify OK)"
        elif grp in ("БСК", "СД"):
            use = {
                "snils": HOLLANDSEV,
                "fio": holland.get("fio") or HOLLANDSEV_FIO,
                "fam": holland.get("fam") or "Голландцев",
                "im": holland.get("im") or "Алексей",
                "ot": holland.get("ot") or "Андреевич",
                "spec": holland.get("spec") or HOLLANDSEV_SPEC,
                "v015": holland.get("v015") or HOLLANDSEV_V015,
            }
            note = f"{grp} → Голландцев {HOLLANDSEV}"
        elif is_therapy_profile(v015_src, spec_src):
            use = {
                "snils": HOLLANDSEV,
                "fio": holland.get("fio") or HOLLANDSEV_FIO,
                "fam": holland.get("fam") or "Голландцев",
                "im": holland.get("im") or "Алексей",
                "ot": holland.get("ot") or "Андреевич",
                "spec": holland.get("spec") or HOLLANDSEV_SPEC,
                "v015": holland.get("v015") or HOLLANDSEV_V015,
            }
            note = f"Прочие терапия/леч.дело (V015={v015_src}) → Голландцев"
        else:
            # по профилю SpecV015
            cands = list(by_v015.get(v015_src) or [])
            if not cands and spec_src:
                cands = list(by_spec.get(spec_src) or [])
            # не себя
            cands = [c for c in cands if c["snils"] != ss]
            if cands:
                use = cands[0]
                note = (
                    f"Прочие по профилю V015={v015_src or '—'} "
                    f"spec={spec_src or '—'} → {use['snils']} ({use.get('fio')})"
                )
            else:
                # крайний fallback
                use = {
                    "snils": HOLLANDSEV,
                    "fio": holland.get("fio") or HOLLANDSEV_FIO,
                    "fam": holland.get("fam") or "Голландцев",
                    "im": holland.get("im") or "Алексей",
                    "ot": holland.get("ot") or "Андреевич",
                    "spec": holland.get("spec") or HOLLANDSEV_SPEC,
                    "v015": holland.get("v015") or HOLLANDSEV_V015,
                }
                note = (
                    f"Прочие: нет кандидата V015={v015_src} "
                    f"spec={spec_src} → fallback Голландцев"
                )

        catalog.append(
            {
                "СНИЛС исходный": ss,
                "ФИО исходный": fio_src,
                "Группа 168н": grp,
                "Спец исходная": spec_src,
                "V015 исходный": v015_src,
                "Есть в поиске ИСЗЛ": False,
                "СНИЛС для простановки": use["snils"],
                "ФИО для простановки": use.get("fio")
                or " ".join(
                    x
                    for x in (use.get("fam"), use.get("im"), use.get("ot"))
                    if x
                ),
                "Спец для простановки": use.get("spec") or "",
                "V015 для простановки": use.get("v015") or "",
                "Действие": action,
                "Строк в файле": int(row["rows"]),
                "Примечание": note,
            }
        )

    cat_df = pd.DataFrame(catalog)
    stamp = datetime.now().strftime("%Y%m%d")
    out_cat = DATA / f"doctor_catalog_gp3_replace_{stamp}.xlsx"

    # кандидаты которых ещё не проверяли (для ручной/следующей проверки)
    need_probe = sorted(
        {
            snils_digits(r["СНИЛС для простановки"])
            for _, r in cat_df.iterrows()
            if r["Действие"] == "replace"
            and snils_digits(r["СНИЛС для простановки"]) not in ok_set
        }
    )

    summary = pd.DataFrame(
        {
            "Параметр": [
                "verify",
                "carry",
                "iszl",
                "уник СНИЛС",
                "ok",
                "replace",
                "онко замена на",
                "БСК/СД/терапия на",
                "нужно допроверить в ИСЗЛ",
                "сформирован",
            ],
            "Значение": [
                str(verify_path),
                str(carry_path),
                str(iszl),
                str(len(cat_df)),
                str(int((cat_df["Действие"] == "ok").sum())),
                str(int((cat_df["Действие"] == "replace").sum())),
                f"{onco_use['snils']} {onco_use['fio']}",
                f"{HOLLANDSEV} {HOLLANDSEV_FIO}",
                ", ".join(need_probe) if need_probe else "—",
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ],
        }
    )

    probe_df = pd.DataFrame(
        [
            {
                "СНИЛС": ss,
                "ФИО": (pool.get(ss) or {}).get("fio")
                or (HOLLANDSEV_FIO if ss == HOLLANDSEV else ""),
                "SPEC_D": (pool.get(ss) or {}).get("spec")
                or (HOLLANDSEV_SPEC if ss == HOLLANDSEV else ""),
                "SpecV015": (pool.get(ss) or {}).get("v015")
                or (HOLLANDSEV_V015 if ss == HOLLANDSEV else ""),
                "В отчётах": (pool.get(ss) or {}).get("n") or 0,
            }
            for ss in need_probe
        ]
    )

    with pd.ExcelWriter(out_cat, engine="openpyxl") as w:
        cat_df.to_excel(w, sheet_name="Справочник", index=False)
        probe_df.to_excel(w, sheet_name="Допроверить", index=False)
        summary.to_excel(w, sheet_name="Методика", index=False)
        # сводка по действиям/группам
        piv = (
            cat_df.groupby(["Группа 168н", "Действие"], dropna=False)["Строк в файле"]
            .sum()
            .reset_index()
        )
        piv.to_excel(w, sheet_name="Сводка строк", index=False)

    print(f"Справочник: {out_cat}")
    print(
        f"ok={int((cat_df['Действие']=='ok').sum())} "
        f"replace={int((cat_df['Действие']=='replace').sum())} "
        f"строк replace={int(cat_df.loc[cat_df['Действие']=='replace','Строк в файле'].sum())}"
    )
    print(f"Допроверить в ИСЗЛ ({len(need_probe)}): {need_probe}")

    out_ready = None
    if apply:
        from apply_doctor_catalog import apply as apply_cat

        out_ready = carry_path.with_name(carry_path.stem + "_ready.xlsx")
        apply_cat(carry_path, out_cat, out_ready, drop_unresolved=True)
        print(f"Ready: {out_ready}")

    return out_cat, out_ready


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--verify", type=Path, default=None)
    ap.add_argument("--carry", type=Path, default=None)
    ap.add_argument("--apply", action="store_true")
    args = ap.parse_args()
    build(verify_path=args.verify, carry_path=args.carry, apply=args.apply)


if __name__ == "__main__":
    main()
