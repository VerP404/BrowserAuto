#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Проверка врачей в поиске ИСЗЛ (форма Планирование ДН).

Вход: xlsx со столбцами «СНИЛС врача (цифры)» и FAM_D.
3 Firefox-потока, инкрементальный лог CSV + итоговый xlsx.

Пример:
  py verify_doctors.py --org gp3 --file data/gp3_doc.xlsx --threads 3
"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from queue import Empty, Queue
from time import sleep, time

import pandas as pd
from loguru import logger
from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select

WORK_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = WORK_DIR.parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(WORK_DIR) not in sys.path:
    sys.path.insert(0, str(WORK_DIR))

from browser_auto.config import load_credentials, _apply_env
from browser_auto.driver import GeckoBrowser
from browser_auto.auth import is_iszl_logged_in, login_iszl
from browser_auto.ocr import ensure_tesseract
from dotenv import load_dotenv

from add_carryover_plan import (  # noqa: E402
    click_id,
    ensure_main_frame,
    open_planning_dn_page,
    search_by_enp,
    select_row_by_ids,
    wait_blockui_gone,
    _wait,
)

DATA = WORK_DIR / "data"
MED_SCRIPTS = Path(r"D:/Projects/MosaicMedProject/scripts") / "дн исзл"
LOG_LOCK = threading.Lock()


@dataclass
class DoctorJob:
    snils: str
    fam: str
    index: int


@dataclass
class DoctorResult:
    index: int
    snils: str
    fam_src: str
    found: bool
    method: str = ""  # snils / fam / ""
    hits: int = 0
    fio: str = ""
    fam: str = ""
    im: str = ""
    ot: str = ""
    spec: str = ""
    v015: str = ""
    snils_hit: str = ""
    note: str = ""
    worker: str = ""
    elapsed_sec: float = 0.0


def snils_digits(v: object) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\D", "", str(v).strip())


def load_env_for_org(org: str) -> dict[str, str]:
    """Вернуть ISZL login/password/url для org. GP22 — строго gp22/.env (не BrowserAuto/.env)."""
    if org == "gp22":
        env_path = MED_SCRIPTS / "gp22" / ".env"
        if not env_path.is_file():
            raise FileNotFoundError(f"Нет GP22 .env: {env_path}")
        # override=True — иначе корневой BrowserAuto/.env (GP3) затирает учётку
        load_dotenv(env_path, override=True)
        _apply_env()
    else:
        load_credentials(WORK_DIR / "credentials.env")
        _apply_env()
    creds = {
        "login": os.environ.get("ISZL_LOGIN", ""),
        "password": os.environ.get("ISZL_PASSWORD", ""),
        "base_url": os.environ.get("ISZL_BASE_URL", ""),
    }
    if not creds["login"] or not creds["password"]:
        raise RuntimeError(f"Пустой ISZL_LOGIN/PASSWORD для {org}")
    logger.info(
        "Учётка {}: login={} url={}",
        org,
        creds["login"],
        creds["base_url"],
    )
    return creds


def load_doctors(path: Path) -> list[DoctorJob]:
    df = pd.read_excel(path, dtype=str)
    col_map = {}
    for c in df.columns:
        cl = str(c).strip().lower()
        if "снилс" in cl:
            col_map[c] = "snils"
        elif cl in ("fam_d", "фамилия", "fam"):
            col_map[c] = "fam"
    df = df.rename(columns=col_map)
    if "snils" not in df.columns:
        # первая колонка
        df = df.rename(columns={df.columns[0]: "snils"})
    if "fam" not in df.columns and len(df.columns) > 1:
        df = df.rename(columns={df.columns[1]: "fam"})
    jobs: list[DoctorJob] = []
    for i, r in df.iterrows():
        ss = snils_digits(r.get("snils"))
        if len(ss) < 11:
            continue
        fam = str(r.get("fam") or "").strip()
        if fam.lower() == "nan":
            fam = ""
        jobs.append(DoctorJob(snils=ss, fam=fam, index=len(jobs) + 1))
    logger.info("Врачей к проверке: {}", len(jobs))
    return jobs


def pick_seeds(org: str, n: int) -> list[dict[str, str]]:
    """Разные пациенты для параллельных воркеров (одна карточка ломает поиск)."""
    carry = DATA / (
        "iszl_carryover_gp22_20261130.xlsx"
        if org == "gp22"
        else "iszl_carryover_gp3_20261130.xlsx"
    )
    if not carry.is_file():
        raise FileNotFoundError(f"Нет seed-файла простановки: {carry}")
    df = pd.read_excel(carry, sheet_name="carryover", dtype=str)
    seeds: list[dict[str, str]] = []
    seen: set[str] = set()
    for _, row in df.iterrows():
        enp = str(row.get("ЕНП") or "").strip()
        ldw = str(row.get("ldwID") or "").strip()
        pid = str(row.get("pID") or "").strip()
        if not (enp and ldw and pid):
            continue
        key = f"{enp}|{ldw}|{pid}"
        if key in seen:
            continue
        seen.add(key)
        seeds.append({"enp": enp, "ldw": ldw, "pid": pid})
        if len(seeds) >= n:
            break
    if not seeds:
        raise RuntimeError("Нет seed-строк в carryover")
    while len(seeds) < n:
        seeds.append(seeds[-1])
    return seeds


def open_doctor_search_form(
    driver: WebDriver, seeds: list[dict[str, str]] | dict[str, str]
) -> dict[str, str]:
    """Открыть форму поиска врача; при ошибке ЕНП пробуем следующие seed."""
    if isinstance(seeds, dict):
        seeds = [seeds]
    last_exc: Exception | None = None
    for seed in seeds:
        try:
            search_by_enp(driver, seed["enp"], captcha_attempts=10)
            select_row_by_ids(driver, ldw_id=seed["ldw"], pid=seed["pid"])
            _wait(driver, 8).until(
                EC.presence_of_element_located((By.ID, "tbWEditFindDoct"))
            )
            mode_els = driver.find_elements(By.ID, "cmbFindDoctSpec")
            if mode_els:
                try:
                    Select(mode_els[0]).select_by_value("0")
                except Exception:
                    pass
            logger.info(
                "Seed OK ENP={} ldw={} pID={}", seed["enp"], seed["ldw"], seed["pid"]
            )
            return seed
        except Exception as exc:
            last_exc = exc
            logger.warning(
                "Seed fail ENP={} ({}) — следующий", seed["enp"], exc
            )
            try:
                open_planning_dn_page(driver)
            except Exception:
                pass
    raise RuntimeError(f"Не открыли форму врача ни по одному seed: {last_exc}")


def clear_doctor_search(driver: WebDriver) -> None:
    try:
        field = driver.find_element(By.ID, "tbWEditFindDoct")
        field.clear()
    except Exception:
        pass
    for xid in ("ibtnWEditFindDoctClear", "lbtnWEditFindDoctClear"):
        if driver.find_elements(By.ID, xid):
            try:
                click_id(driver, xid)
                sleep(0.15)
            except Exception:
                pass


def _parse_row_cells(cells: list[str]) -> dict[str, str]:
    """Типичный порядок: №, V015, спец, фам, имя, отч, снилс, МО."""
    cells = [c.strip() for c in cells]
    out = {"v015": "", "spec": "", "fam": "", "im": "", "ot": "", "snils": "", "fio": ""}
    if len(cells) >= 7:
        # найти СНИЛС (11 цифр) среди ячеек
        ss_idx = None
        for i, c in enumerate(cells):
            d = snils_digits(c)
            if len(d) >= 11:
                ss_idx = i
                out["snils"] = d
                break
        if ss_idx is not None and ss_idx >= 4:
            out["ot"] = cells[ss_idx - 1] if ss_idx >= 1 else ""
            out["im"] = cells[ss_idx - 2] if ss_idx >= 2 else ""
            out["fam"] = cells[ss_idx - 3] if ss_idx >= 3 else ""
            out["spec"] = cells[ss_idx - 4] if ss_idx >= 4 else ""
            if ss_idx >= 5:
                out["v015"] = cells[ss_idx - 5]
        elif len(cells) >= 7:
            out["v015"] = cells[1] if len(cells) > 1 else ""
            out["spec"] = cells[2]
            out["fam"] = cells[3]
            out["im"] = cells[4]
            out["ot"] = cells[5]
            out["snils"] = snils_digits(cells[6])
    out["fio"] = " ".join(x for x in (out["fam"], out["im"], out["ot"]) if x)
    return out


def read_search_hits(driver: WebDriver, wait_sec: float = 3.5) -> list[dict[str, str]]:
    hits: list[dict[str, str]] = []
    end = time() + wait_sec
    grid_ready = False
    while time() < end:
        if driver.find_elements(By.CSS_SELECTOR, "[id^='gvWEditDoct_']"):
            grid_ready = True
            break
        # иногда таблица без префикса id на ячейках
        if driver.find_elements(By.ID, "gvWEditDoct"):
            grid_ready = True
            break
        sleep(0.12)
    if not grid_ready:
        sleep(0.3)

    # Реальные id: gvWEditDoct_lbGvSSDoct_0 / lbGvFAMDoct_0 / ...
    ss_els = driver.find_elements(By.CSS_SELECTOR, "[id^='gvWEditDoct_lbGvSSDoct_']")
    if not ss_els:
        ss_els = driver.find_elements(By.CSS_SELECTOR, "[id*='gvWEditDoct'][id*='SS']")
    seen: set[str] = set()
    for el in ss_els:
        try:
            eid = el.get_attribute("id") or ""
            m = re.search(r"_(\d+)$", eid)
            idx = m.group(1) if m else ""
            ss = snils_digits(el.text)
            if not ss:
                continue
            fam = im = ot = spec = v015 = ""
            for pref, attr in (
                (f"gvWEditDoct_lbGvFAMDoct_{idx}", "fam"),
                (f"gvWEditDoct_lbGvIMDoct_{idx}", "im"),
                (f"gvWEditDoct_lbGvOTDoct_{idx}", "ot"),
                (f"gvWEditDoct_lbGvSpecDoct_{idx}", "spec"),
                (f"gvWEditDoct_lbGvSpec_V015_{idx}", "v015"),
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
                elif attr == "spec":
                    spec = txt
                else:
                    v015 = txt
            if not (fam or spec):
                try:
                    tr = el.find_element(By.XPATH, "./ancestor::tr[1]")
                    cells = [c.text.strip() for c in tr.find_elements(By.TAG_NAME, "td")]
                    parsed = _parse_row_cells(cells)
                    fam = fam or parsed["fam"]
                    im = im or parsed["im"]
                    ot = ot or parsed["ot"]
                    spec = spec or parsed["spec"]
                    v015 = v015 or parsed["v015"]
                except Exception:
                    pass
            fio = " ".join(x for x in (fam, im, ot) if x)
            key = ss + "|" + fio
            if key in seen:
                continue
            seen.add(key)
            hits.append(
                {
                    "snils": ss,
                    "fio": fio,
                    "fam": fam,
                    "im": im,
                    "ot": ot,
                    "spec": spec,
                    "v015": v015,
                }
            )
        except StaleElementReferenceException:
            continue

    if hits:
        return hits

    tables = driver.find_elements(
        By.CSS_SELECTOR, "table[id='gvWEditDoct'], table[id*='gvWEditDoct']"
    )
    for table in tables:
        try:
            for tr in table.find_elements(By.CSS_SELECTOR, "tr"):
                cells = [c.text.strip() for c in tr.find_elements(By.TAG_NAME, "td")]
                if len(cells) < 5:
                    continue
                parsed = _parse_row_cells(cells)
                if len(parsed["snils"]) < 11 and not parsed["fam"]:
                    continue
                key = parsed["snils"] + "|" + parsed["fio"]
                if key in seen:
                    continue
                seen.add(key)
                hits.append(parsed)
        except StaleElementReferenceException:
            continue
    return hits


def wait_add_button(driver: WebDriver, wait_sec: float = 3.0):
    end = time() + wait_sec
    while time() < end:
        els = driver.find_elements(By.ID, "gvWEditDoct_ibtAdd_0")
        if els:
            try:
                if els[0].is_displayed():
                    return els[0]
            except StaleElementReferenceException:
                pass
        sleep(0.12)
    return None


def do_search(driver: WebDriver, query: str) -> tuple[bool, list[dict[str, str]]]:
    """Только цифры СНИЛС → JS set+click → ibtAdd_0. Без ensure_main_frame (ломает edit)."""
    _wait(driver, 5).until(EC.presence_of_element_located((By.ID, "tbWEditFindDoct")))
    ok_js = driver.execute_script(
        """
        var f = document.getElementById('tbWEditFindDoct');
        var b = document.getElementById('ibtnWEditFindDoct');
        if (!f || !b) return false;
        f.value = arguments[0];
        b.click();
        return true;
        """,
        query,
    )
    if not ok_js:
        return False, []
    sleep(0.25)
    wait_blockui_gone(driver, timeout=4)
    found = wait_add_button(driver, wait_sec=3.5) is not None
    hits = read_search_hits(driver, wait_sec=1.0) if found else []
    if found and not hits:
        hits = [
            {
                "snils": snils_digits(query),
                "fio": "",
                "fam": "",
                "im": "",
                "ot": "",
                "spec": "",
                "v015": "",
            }
        ]
    return found, hits


def probe_doctor(
    driver: WebDriver, snils: str, fam: str
) -> tuple[bool, str, list[dict[str, str]]]:
    """Проверка ТОЛЬКО по СНИЛС (11 цифр). fam — только в лог."""
    ss = snils_digits(snils)
    found, hits = do_search(driver, ss)
    if not found:
        return False, "snils", hits
    exact = [h for h in hits if snils_digits(h.get("snils")) == ss]
    if exact:
        return True, "snils", exact
    return True, "snils", hits


def append_log(path: Path, row: DoctorResult, fieldnames: list[str]) -> None:
    with LOG_LOCK:
        exists = path.is_file()
        with path.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fieldnames, delimiter=";")
            if not exists:
                w.writeheader()
            w.writerow(asdict(row))


def worker_loop(
    *,
    worker_id: int,
    org: str,
    jobs: Queue,
    seeds: list[dict[str, str]],
    log_path: Path,
    fieldnames: list[str],
    window_pos: tuple[int, int],
) -> list[DoctorResult]:
    tag = f"w{worker_id}"
    results: list[DoctorResult] = []
    creds = load_env_for_org(org)
    active_seed = seeds[0] if seeds else {}

    with GeckoBrowser(
        implicit_wait=0,
        maximize=False,
        window_size=(1050, 780),
        window_position=window_pos,
    ) as session:
        driver = session.driver
        driver.implicitly_wait(0)
        # явная передача — auth.py иначе держит старый ISZL_LOGIN из import
        login_iszl(
            driver,
            login=creds["login"],
            password=creds["password"],
            base_url=creds["base_url"] or None,
        )
        sleep(0.8)
        if not is_iszl_logged_in(driver):
            try:
                _wait(driver, 12).until(EC.presence_of_element_located((By.ID, "mnuMO")))
            except TimeoutException:
                logger.error("[{}] Не удалось войти в ИСЗЛ", tag)
                return results
        # разводим старт воркеров — меньше гонок капчи/сессии
        sleep(1.5 * (worker_id - 1))
        logger.success("[{}] Вход в ИСЗЛ как {}", tag, creds["login"])
        open_planning_dn_page(driver)
        active_seed = open_doctor_search_form(driver, seeds)
        logger.info("[{}] Форма поиска врача готова", tag)

        while True:
            try:
                job: DoctorJob = jobs.get_nowait()
            except Empty:
                break
            t0 = time()
            try:
                ok, method, hits = probe_doctor(driver, job.snils, job.fam)
                hit = hits[0] if hits else {}
                res = DoctorResult(
                    index=job.index,
                    snils=job.snils,
                    fam_src=job.fam,
                    found=ok,
                    method=method if ok else "",
                    hits=len(hits),
                    fio=hit.get("fio", ""),
                    fam=hit.get("fam", ""),
                    im=hit.get("im", ""),
                    ot=hit.get("ot", ""),
                    spec=hit.get("spec", ""),
                    v015=hit.get("v015", ""),
                    snils_hit=snils_digits(hit.get("snils", "")),
                    note="" if ok else "не найден в поиске ИСЗЛ",
                    worker=tag,
                    elapsed_sec=round(time() - t0, 2),
                )
            except Exception as exc:
                res = DoctorResult(
                    index=job.index,
                    snils=job.snils,
                    fam_src=job.fam,
                    found=False,
                    note=f"error: {exc}",
                    worker=tag,
                    elapsed_sec=round(time() - t0, 2),
                )
                logger.exception("[{}] ошибка на {}", tag, job.snils)
                try:
                    open_planning_dn_page(driver)
                    active_seed = open_doctor_search_form(driver, seeds)
                except Exception:
                    pass

            results.append(res)
            append_log(log_path, res, fieldnames)
            mark = "OK" if res.found else "NO"
            logger.info(
                "[{}] [{}/?] {} {} | {} | hits={} | {} | {:.1f}s",
                tag,
                job.index,
                mark,
                job.snils,
                job.fam,
                res.hits,
                res.fio or res.spec or res.note,
                res.elapsed_sec,
            )
            jobs.task_done()

    return results


def main() -> int:
    ap = argparse.ArgumentParser(description="Проверка врачей в ИСЗЛ")
    ap.add_argument("--org", choices=["gp3", "gp22"], default="gp3")
    ap.add_argument("--file", type=Path, required=True)
    ap.add_argument("--threads", type=int, default=3)
    ap.add_argument("--limit", type=int, default=0)
    args = ap.parse_args()

    if not args.file.is_file():
        raise SystemExit(f"Нет файла: {args.file}")

    ensure_tesseract()
    load_env_for_org(args.org)  # лог учётки до старта
    jobs_list = load_doctors(args.file)
    if args.limit and args.limit > 0:
        jobs_list = jobs_list[: args.limit]

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = DATA / f"doctor_verify_{args.org}_{stamp}.csv"
    out_xlsx = DATA / f"doctor_verify_{args.org}_{stamp}.xlsx"
    fieldnames = list(asdict(DoctorResult(0, "", "", False)).keys())

    q: Queue = Queue()
    for j in jobs_list:
        q.put(j)

    n = max(1, min(args.threads, len(jobs_list)))
    # пул seed-пациентов на воркер (fallback если ЕНП не находится)
    seed_pool = pick_seeds(args.org, max(12, n * 4))
    positions = [(0, 0), (1060, 0), (530, 400)]
    logger.info(
        "Старт: org={} doctors={} threads={} log={}",
        args.org,
        len(jobs_list),
        n,
        log_path,
    )
    for i, s in enumerate(seed_pool[:n], 1):
        logger.info("[w{}] seed0 ENP={} ldw={} pID={}", i, s["enp"], s["ldw"], s["pid"])

    all_results: list[DoctorResult] = []
    with ThreadPoolExecutor(max_workers=n) as pool:
        futs = [
            pool.submit(
                worker_loop,
                worker_id=i + 1,
                org=args.org,
                jobs=q,
                seeds=seed_pool[i:] + seed_pool[:i],
                log_path=log_path,
                fieldnames=fieldnames,
                window_pos=positions[i % len(positions)],
            )
            for i in range(n)
        ]
        for fut in as_completed(futs):
            all_results.extend(fut.result())

    all_results.sort(key=lambda r: r.index)
    df = pd.DataFrame([asdict(r) for r in all_results])
    ok_n = int(df["found"].sum()) if len(df) else 0
    no_n = len(df) - ok_n
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Проверка", index=False)
        if len(df):
            df[df["found"]].to_excel(w, sheet_name="Найдены", index=False)
            df[~df["found"]].to_excel(w, sheet_name="Не найдены", index=False)
        pd.DataFrame(
            {
                "Параметр": ["org", "file", "total", "ok", "no", "log", "when"],
                "Значение": [
                    args.org,
                    str(args.file),
                    str(len(df)),
                    str(ok_n),
                    str(no_n),
                    str(log_path),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ],
            }
        ).to_excel(w, sheet_name="Итог", index=False)

    logger.success(
        "Готово: ok={} no={} | {} | log={}",
        ok_n,
        no_n,
        out_xlsx,
        log_path,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
