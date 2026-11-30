#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Справочник врачей для carryover.

1) Берёт уникальные СНИЛС из файла простановки (колонка «СНИЛС врача (цифры)»).
2) Проверяет каждый в ИСЗЛ поиском врача на форме «Планирование ДН».
3) Для отсутствующих подбирает замену той же специальности (SpecV015 / SPEC_D)
   из врачей ИСЗЛ этой МО, тоже с проверкой поиском.
4) Пишет catalog_gp3/gp22.xlsx.

Пример:
  py build_doctor_catalog.py --org gp3 --file data/iszl_carryover_gp3_20261130.xlsx
  py build_doctor_catalog.py --org gp22 --file data/iszl_carryover_gp22_20261130.xlsx
"""
from __future__ import annotations

import argparse
import os
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from time import sleep, time

import pandas as pd
from loguru import logger
from openpyxl import Workbook
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

WORK_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = WORK_DIR.parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(WORK_DIR) not in sys.path:
    sys.path.insert(0, str(WORK_DIR))

from browser_auto.config import load_credentials
from browser_auto.driver import GeckoBrowser
from browser_auto.auth import is_iszl_logged_in, login_iszl
from browser_auto.ocr import ensure_tesseract

# переиспользуем куски carryover
from add_carryover_plan import (  # noqa: E402
    click_id,
    ensure_main_frame,
    open_planning_dn_page,
    read_captcha,
    search_by_enp,
    select_row_by_ids,
    wait_blockui_gone,
    _wait,
)

DATA = WORK_DIR / "data"
MED_SCRIPTS = Path(r"D:/Projects/MosaicMedProject/scripts") / "дн исзл"


def snils_digits(v: object) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\D", "", str(v).strip())


def load_env_for_org(org: str) -> None:
    """GP3 — carryover/credentials.env или BrowserAuto/.env; GP22 — gp22/.env."""
    if org == "gp22":
        env_path = MED_SCRIPTS / "gp22" / ".env"
        load_credentials(env_path)
        # явный приоритет
        if env_path.is_file():
            for line in env_path.read_text(encoding="utf-8").splitlines():
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                os.environ[k.strip()] = v.strip().strip('"').strip("'")
    else:
        load_credentials(WORK_DIR / "credentials.env")


@dataclass
class DoctorInfo:
    snils: str
    fio: str = ""
    fam: str = ""
    im: str = ""
    ot: str = ""
    spec: str = ""
    v015: str = ""
    in_reports: int = 0
    searchable: bool | None = None  # None = ещё не проверяли
    search_fio: str = ""
    search_spec: str = ""


@dataclass
class CatalogRow:
    snils_src: str
    fio_src: str
    spec_src: str
    v015_src: str
    searchable: bool
    snils_use: str
    fio_use: str
    spec_use: str
    v015_use: str
    action: str  # ok / replace / no_replacement
    rows_affected: int = 0
    note: str = ""


def iszl_dir_for_org(org: str) -> Path:
    if org == "gp22":
        base = MED_SCRIPTS / "gp22" / "выгрузки"
    else:
        base = MED_SCRIPTS / "выгрузки"
    dirs = sorted(
        (p for p in base.iterdir() if p.is_dir() and list(p.glob("Report_*.csv"))),
        key=lambda p: p.name,
    )
    if not dirs:
        raise FileNotFoundError(f"Нет выгрузок ИСЗЛ для {org} в {base}")
    return dirs[-1]


def load_doctors_from_reports(iszl_dir: Path) -> dict[str, DoctorInfo]:
    docs: dict[str, DoctorInfo] = {}
    for f in sorted(iszl_dir.glob("Report_*.csv")):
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
            fam = str(r.get("FAM_D") or "").strip().replace("`", "")
            im = str(r.get("IM_D") or "").strip().replace("`", "")
            ot = str(r.get("OT_D") or "").strip().replace("`", "")
            fio = " ".join(x for x in (fam, im, ot) if x and x.lower() != "nan")
            spec = str(r.get("SPEC_D") or "").strip()
            v015 = str(r.get("SpecV015") or "").strip()
            if ss not in docs:
                docs[ss] = DoctorInfo(
                    snils=ss, fio=fio, fam=fam, im=im, ot=ot, spec=spec, v015=v015
                )
            d = docs[ss]
            d.in_reports += 1
            if not d.spec and spec:
                d.spec = spec
            if not d.v015 and v015:
                d.v015 = v015
            if not d.fio and fio:
                d.fio, d.fam, d.im, d.ot = fio, fam, im, ot
    logger.info("Врачи из отчётов ИСЗЛ: {}", len(docs))
    return docs


def load_carryover_snils(path: Path) -> tuple[pd.DataFrame, list[str], dict[str, int]]:
    df = pd.read_excel(path, sheet_name="carryover", dtype=str)
    col = "СНИЛС врача (цифры)"
    if col not in df.columns:
        raise ValueError(f"Нет колонки {col} в {path}")
    df["_ss"] = df[col].map(snils_digits)
    counts = df[df["_ss"].str.len() >= 11]["_ss"].value_counts().to_dict()
    uniq = sorted(counts.keys())
    logger.info("Файл {}: строк {}, уник. СНИЛС {}", path.name, len(df), len(uniq))
    return df, uniq, counts


def pick_seed_row(df: pd.DataFrame) -> dict[str, str]:
    """Строка для открытия формы редактирования (нужен поиск врача)."""
    row = df.iloc[0]
    return {
        "enp": str(row.get("ЕНП") or "").strip(),
        "ldw": str(row.get("ldwID") or "").strip(),
        "pid": str(row.get("pID") or "").strip(),
    }


def open_doctor_search_form(driver: WebDriver, seed: dict[str, str]) -> None:
    search_by_enp(driver, seed["enp"], captcha_attempts=8)
    select_row_by_ids(driver, ldw_id=seed["ldw"], pid=seed["pid"])
    _wait(driver, 5).until(EC.presence_of_element_located((By.ID, "tbWEditFindDoct")))
    # режим поиска: Врач (Ф.И.О.) — по СНИЛС тоже работает
    mode_els = driver.find_elements(By.ID, "cmbFindDoctSpec")
    if mode_els:
        try:
            Select(mode_els[0]).select_by_value("0")
        except Exception:
            pass


def clear_doctor_search(driver: WebDriver) -> None:
    field = driver.find_element(By.ID, "tbWEditFindDoct")
    field.clear()
    # сброс крестиком если есть
    for xid in ("ibtnWEditFindDoctClear", "lbtnWEditFindDoctClear"):
        if driver.find_elements(By.ID, xid):
            try:
                click_id(driver, xid)
            except Exception:
                pass


def read_search_hits(driver: WebDriver) -> list[dict[str, str]]:
    """Строки результата поиска врача."""
    hits = []
    # ждём появление грида
    end = time() + 2.5
    while time() < end:
        if driver.find_elements(By.CSS_SELECTOR, "[id^='gvWEditDoct_']"):
            break
        sleep(0.1)

    # СНИЛС в результатах
    ss_els = driver.find_elements(By.CSS_SELECTOR, "[id^='gvWEditDoct_lbSS_']")
    if not ss_els:
        # альтернативные id
        ss_els = driver.find_elements(By.CSS_SELECTOR, "[id*='gvWEditDoct'][id*='SS']")
    for el in ss_els:
        eid = el.get_attribute("id") or ""
        m = re.search(r"_(\d+)$", eid)
        idx = m.group(1) if m else ""
        ss = snils_digits(el.text)
        if not ss:
            continue
        fam = im = ot = spec = ""
        for pref, attr in (
            (f"gvWEditDoct_lbFAM_{idx}", "fam"),
            (f"gvWEditDoct_lbIM_{idx}", "im"),
            (f"gvWEditDoct_lbOT_{idx}", "ot"),
            (f"gvWEditDoct_lbSpec_{idx}", "spec"),
            (f"gvWEditDoct_lblSpec_{idx}", "spec"),
            (f"gvWEditDoct_lbSPECIALITY_{idx}", "spec"),
        ):
            els = driver.find_elements(By.ID, pref)
            if not els:
                continue
            txt = (els[0].text or "").strip()
            if attr == "fam":
                fam = txt
            elif attr == "im":
                im = txt
            elif attr == "ot":
                ot = txt
            else:
                spec = txt
        # fallback: ячейки строки
        if not (fam or spec):
            try:
                tr = el.find_element(By.XPATH, "./ancestor::tr[1]")
                cells = [c.text.strip() for c in tr.find_elements(By.TAG_NAME, "td")]
                # типичный порядок: №, V015, спец, фам, имя, отч, снилс, МО
                if len(cells) >= 7:
                    spec = spec or cells[2]
                    fam = fam or cells[3]
                    im = im or cells[4]
                    ot = ot or cells[5]
            except Exception:
                pass
        fio = " ".join(x for x in (fam, im, ot) if x)
        hits.append({"snils": ss, "fio": fio, "fam": fam, "im": im, "ot": ot, "spec": spec})
    return hits


def probe_doctor(driver: WebDriver, snils: str) -> tuple[bool, list[dict[str, str]]]:
    clear_doctor_search(driver)
    field = driver.find_element(By.ID, "tbWEditFindDoct")
    field.clear()
    field.send_keys(snils)
    click_id(driver, "ibtnWEditFindDoct")
    sleep(0.2)
    wait_blockui_gone(driver, timeout=4)
    hits = read_search_hits(driver)
    # совпадение по СНИЛС (или любой hit если UI вернул строки)
    matched = [h for h in hits if h["snils"] == snils or snils_digits(h["snils"]) == snils]
    if matched:
        return True, matched
    # иногда грид без id СНИЛС — есть кнопка добавить
    add = driver.find_elements(By.ID, "gvWEditDoct_ibtAdd_0")
    if add:
        try:
            if add[0].is_displayed():
                return True, hits or [{"snils": snils, "fio": "", "spec": ""}]
        except StaleElementReferenceException:
            pass
    return False, hits


def candidates_for_spec(
    docs: dict[str, DoctorInfo],
    *,
    v015: str,
    spec: str,
    exclude: set[str],
) -> list[DoctorInfo]:
    pool = []
    for d in docs.values():
        if d.snils in exclude:
            continue
        if v015 and d.v015 == v015:
            pool.append(d)
        elif not v015 and spec and d.spec == spec:
            pool.append(d)
    pool.sort(key=lambda x: -x.in_reports)
    return pool


def verify_list(
    driver: WebDriver,
    snils_list: list[str],
    docs: dict[str, DoctorInfo],
    cache: dict[str, tuple[bool, list[dict]]],
) -> None:
    for i, ss in enumerate(snils_list, 1):
        if ss in cache:
            continue
        ok, hits = probe_doctor(driver, ss)
        cache[ss] = (ok, hits)
        if ss in docs:
            docs[ss].searchable = ok
            if hits:
                docs[ss].search_fio = hits[0].get("fio") or docs[ss].search_fio
                docs[ss].search_spec = hits[0].get("spec") or docs[ss].search_spec
        else:
            docs[ss] = DoctorInfo(
                snils=ss,
                searchable=ok,
                search_fio=(hits[0].get("fio") if hits else ""),
                search_spec=(hits[0].get("spec") if hits else ""),
            )
        mark = "OK" if ok else "NO"
        logger.info("[{}/{}] {} {} | hits={}", i, len(snils_list), mark, ss, len(hits))


def build_catalog(
    *,
    org: str,
    carry_path: Path,
    max_replace_probes: int = 8,
) -> Path:
    load_env_for_org(org)
    ensure_tesseract()

    df, uniq, counts = load_carryover_snils(carry_path)
    iszl_dir = iszl_dir_for_org(org)
    docs = load_doctors_from_reports(iszl_dir)

    # дополним fio/spec из файла простановки
    for _, r in df.iterrows():
        ss = snils_digits(r.get("СНИЛС врача (цифры)"))
        if len(ss) < 11:
            continue
        if ss not in docs:
            docs[ss] = DoctorInfo(snils=ss)
        d = docs[ss]
        fio = str(r.get("ФИО врача ДН") or "").strip()
        if fio and not d.fio:
            d.fio = fio
            parts = fio.split()
            d.fam = parts[0] if parts else ""
            d.im = parts[1] if len(parts) > 1 else ""
            d.ot = " ".join(parts[2:]) if len(parts) > 2 else ""

    seed = pick_seed_row(df)
    cache: dict[str, tuple[bool, list[dict]]] = {}

    with GeckoBrowser(implicit_wait=0, maximize=True) as session:
        driver = session.driver
        driver.implicitly_wait(0)
        login_iszl(driver)
        sleep(0.8)
        if not is_iszl_logged_in(driver):
            # иногда логин уже прошёл
            pass
        open_planning_dn_page(driver)
        open_doctor_search_form(driver, seed)

        logger.info("=== Проверка СНИЛС из файла ({} шт) ===", len(uniq))
        verify_list(driver, uniq, docs, cache)

        # замены для отсутствующих
        missing = [ss for ss in uniq if not cache.get(ss, (False, []))[0]]
        logger.info("Не найдены в поиске ИСЗЛ: {}", len(missing))

        catalog: list[CatalogRow] = []
        for ss in uniq:
            src = docs.get(ss) or DoctorInfo(snils=ss)
            found = cache.get(ss, (False, []))[0]
            hits = cache.get(ss, (False, []))[1]
            fio_src = src.fio or (hits[0]["fio"] if hits else "")
            spec_src = src.spec or src.search_spec or (hits[0].get("spec") if hits else "")
            v015_src = src.v015

            if found:
                catalog.append(
                    CatalogRow(
                        snils_src=ss,
                        fio_src=fio_src,
                        spec_src=spec_src,
                        v015_src=v015_src,
                        searchable=True,
                        snils_use=ss,
                        fio_use=fio_src or src.search_fio,
                        spec_use=spec_src or src.search_spec,
                        v015_use=v015_src,
                        action="ok",
                        rows_affected=int(counts.get(ss, 0)),
                    )
                )
                continue

            # подбор замены
            exclude = {ss}
            cands = candidates_for_spec(
                docs, v015=v015_src, spec=spec_src, exclude=exclude
            )
            # сначала уже проверенные OK
            ordered = [c for c in cands if cache.get(c.snils, (None,))[0] is True]
            ordered += [c for c in cands if c.snils not in cache][:max_replace_probes]
            # добить проверками
            need_probe = [c.snils for c in ordered if c.snils not in cache][
                :max_replace_probes
            ]
            if need_probe:
                logger.info(
                    "Проверка кандидатов замены для {} ({}): {}",
                    ss,
                    spec_src or v015_src,
                    need_probe,
                )
                verify_list(driver, need_probe, docs, cache)

            repl = None
            for c in ordered:
                ok, hits2 = cache.get(c.snils, (False, []))
                if ok:
                    repl = c
                    if hits2 and hits2[0].get("fio"):
                        repl.search_fio = hits2[0]["fio"]
                        repl.search_spec = hits2[0].get("spec") or ""
                    break

            if repl:
                catalog.append(
                    CatalogRow(
                        snils_src=ss,
                        fio_src=fio_src,
                        spec_src=spec_src,
                        v015_src=v015_src,
                        searchable=False,
                        snils_use=repl.snils,
                        fio_use=repl.fio or repl.search_fio,
                        spec_use=repl.spec or repl.search_spec,
                        v015_use=repl.v015,
                        action="replace",
                        rows_affected=int(counts.get(ss, 0)),
                        note=f"нет в поиске ИСЗЛ → {repl.snils}",
                    )
                )
            else:
                catalog.append(
                    CatalogRow(
                        snils_src=ss,
                        fio_src=fio_src,
                        spec_src=spec_src,
                        v015_src=v015_src,
                        searchable=False,
                        snils_use="",
                        fio_use="",
                        spec_use="",
                        v015_use="",
                        action="no_replacement",
                        rows_affected=int(counts.get(ss, 0)),
                        note="нет доступной замены той же спец",
                    )
                )

    out = DATA / f"doctor_catalog_{org}_{datetime.now().strftime('%Y%m%d')}.xlsx"
    cat_df = pd.DataFrame([c.__dict__ for c in catalog])
    # удобные русские заголовки на отдельном листе
    nice = cat_df.rename(
        columns={
            "snils_src": "СНИЛС исходный",
            "fio_src": "ФИО исходный",
            "spec_src": "Спец исходная",
            "v015_src": "V015 исходный",
            "searchable": "Есть в поиске ИСЗЛ",
            "snils_use": "СНИЛС для простановки",
            "fio_use": "ФИО для простановки",
            "spec_use": "Спец для простановки",
            "v015_use": "V015 для простановки",
            "action": "Действие",
            "rows_affected": "Строк в файле",
            "note": "Примечание",
        }
    )
    pool_df = pd.DataFrame(
        [
            {
                "СНИЛС": d.snils,
                "ФИО": d.fio or d.search_fio,
                "SPEC_D": d.spec,
                "SpecV015": d.v015,
                "В отчётах ИСЗЛ": d.in_reports,
                "Проверен поиск": d.searchable,
                "ФИО из поиска": d.search_fio,
                "Спец из поиска": d.search_spec,
            }
            for d in docs.values()
            if d.searchable is not None or d.in_reports > 0
        ]
    ).sort_values(["Проверен поиск", "В отчётах ИСЗЛ"], ascending=[False, False])

    with pd.ExcelWriter(out, engine="openpyxl") as w:
        nice.to_excel(w, sheet_name="Справочник", index=False)
        pool_df.to_excel(w, sheet_name="Пул врачей", index=False)
        pd.DataFrame(
            {
                "Параметр": [
                    "Организация",
                    "Файл простановки",
                    "Выгрузка ИСЗЛ",
                    "Уник. СНИЛС",
                    "Есть в поиске",
                    "Заменить",
                    "Без замены",
                    "Сформирован",
                ],
                "Значение": [
                    org,
                    str(carry_path),
                    str(iszl_dir),
                    str(len(uniq)),
                    str(int((cat_df["action"] == "ok").sum())),
                    str(int((cat_df["action"] == "replace").sum())),
                    str(int((cat_df["action"] == "no_replacement").sum())),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ],
            }
        ).to_excel(w, sheet_name="Методика", index=False)

    logger.success("Справочник: {}", out)
    logger.info(
        "ok={} replace={} no_replacement={}",
        int((cat_df["action"] == "ok").sum()),
        int((cat_df["action"] == "replace").sum()),
        int((cat_df["action"] == "no_replacement").sum()),
    )
    return out


def main() -> None:
    ap = argparse.ArgumentParser(description="Справочник врачей ИСЗЛ для carryover")
    ap.add_argument("--org", choices=["gp3", "gp22"], required=True)
    ap.add_argument("--file", type=Path, required=True, help="xlsx простановки")
    ap.add_argument("--max-replace-probes", type=int, default=8)
    args = ap.parse_args()
    if not args.file.is_file():
        raise SystemExit(f"Нет файла: {args.file}")
    build_catalog(
        org=args.org,
        carry_path=args.file,
        max_replace_probes=args.max_replace_probes,
    )


if __name__ == "__main__":
    main()
