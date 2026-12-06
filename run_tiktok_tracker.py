# -*- coding: utf-8 -*-
"""TikTok Branch Tracker – GitHub Actions Edition (Fresh Run by RUN_TAG + Profile Like + Run Log)

สคริปต์ดึงข้อมูลโพสต์, รูปปก, ยอดผู้ติดตาม (followers), ยอดไลก์โปรไฟล์รวม (profile_like)
และคอมเมนต์จาก TikTok รายสาขา สำหรับรันอัตโนมัติบน GitHub Actions (Repo: MnratP/SMDT)
"""

import base64
from collections import defaultdict
from datetime import date as Date, datetime, timedelta, timezone
import json
import logging
import os
import random
import re
import shutil
import tempfile
import time
import zipfile

import openpyxl
import pandas as pd
import requests
from yt_dlp import YoutubeDL
try:
    from yt_dlp.utils import RejectedVideoReached
except ImportError:
    class RejectedVideoReached(Exception):
        pass

SCRIPT_START_MONOTONIC = time.monotonic()

# ==============================================================================
# 1) ตั้งค่าตัวแปรสำหรับการรันแต่ละรอบ (Runtime Configuration Constants)
# หมายเหตุ: ลำดับความสำคัญจะอ่านค่าจากหน้าเว็บ GitHub Actions (Environment Variables) ก่อน
#          หากไม่ได้ระบุมา ระบบจะใช้ค่า Default (ตัวหลังลูกน้ำ) ที่ตั้งไว้ในไฟล์นี้แทน
# ==============================================================================

# เขตเวลามาตรฐานสำหรับคำนวณวันที่ตัดรอบและเวลาโพสต์ (UTC+7 = เวลาประเทศไทย)
TZ = timezone(timedelta(hours=7))

# พาธไฟล์ Excel ต้นทางที่เก็บรายชื่อสาขาและลิงก์ TikTok บน GitHub Repo
github_source_path: str = os.getenv(
    "GITHUB_SOURCE_PATH",
    "รายชื่อสาขา_Hyper_TikTok_New.xlsx",
)

# โฟลเดอร์ปลายทางบน GitHub Repo สำหรับเก็บไฟล์ผลลัพธ์ (.xlsx, .csv, .zip), รูปปก, Checkpoint และ Log
github_export_dir: str = os.getenv(
    "GITHUB_EXPORT_DIR",
    "out_tiktok_batch",
)

# ตรวจสอบหาไฟล์ Excel ต้นทาง (รองรับทั้งกรณีมีและไม่มีนามสกุล .xlsx ต่อท้าย)
CANDIDATE_EXCELS = [
    github_source_path,
    os.path.splitext(github_source_path)[0],
]
EXCEL = next((p for p in CANDIDATE_EXCELS if os.path.exists(p)), CANDIDATE_EXCELS[0])
if not os.path.exists(EXCEL):
    raise FileNotFoundError(f"ไม่พบไฟล์รายชื่อสาขาใน Repo: {EXCEL}")

# จำนวนวันที่ต้องการดึงโพสต์ย้อนหลัง นับจากวันปัจจุบัน (เช่น 45 = ดึงโพสต์ย้อนหลัง 45 วัน)
DAYS = int(os.getenv("DAYS", "45") or "45")

# จำนวนโพสต์สูงสุดต่อ 1 สาขา ที่ให้ yt-dlp กวาดอ่านจากหน้าโปรไฟล์ (ป้องกันการอ่านคลิปเก่าเกินจำเป็น)
LIMIT = int(os.getenv("LIMIT", "150") or "150")

# จำนวนสาขาสูงสุดที่จะดึงต่อเครื่องใน 1 รอบ
# - ในโหมดรันขนาน 6 เครื่อง (Parallel Matrix) ตั้งค่าเริ่มต้นเป็น "all" เพื่อให้แต่ละเครื่องเก็บสาขาในส่วนของตัวเอง (~37 สาขา) ให้ครบทั้งหมด
# - หากต้องการจำกัดจำนวนสาขาต่อเครื่อง สามารถใส่ตัวเลข เช่น "50" ได้
_batch_env = os.getenv("BATCH_SIZE", "all").strip()
BATCH_SIZE = None if _batch_env.lower() in ("", "none", "0", "all") else int(_batch_env)

# โหมดการทำงานของสคริปต์ (ใช้ร่วมกับ GitHub Actions Parallel Matrix):
# - "all"    = ดึงข้อมูลและ Export ไฟล์ Excel จบในตัวเดียว (สำหรับรันเครื่องเดียวปกติ)
# - "scrape" = ดึงเฉพาะสาขาที่แบ่งให้เครื่องตัวเอง (SHARD_INDEX / SHARD_TOTAL) ยังไม่สร้างไฟล์ Excel รวม
# - "export" = รวมไฟล์ Checkpoint จากทุกเครื่องมาสร้างไฟล์ Excel, CSV และ Zip อย่างเดียว (ไม่ยิงดึงซ้ำ)
RUN_MODE = os.getenv("RUN_MODE", "all").strip().lower() or "all"

# ลำดับเครื่องย่อย (เริ่มนับจาก 0 ถึง SHARD_TOTAL - 1) และจำนวนเครื่องทั้งหมดที่รันขนานพร้อมกัน
SHARD_INDEX = int(os.getenv("SHARD_INDEX", "0") or "0")
SHARD_TOTAL = max(1, int(os.getenv("SHARD_TOTAL", "1") or "1"))

# รหัสสาขาที่ต้องการเจาะจงรันเฉพาะกิจ คั่นด้วยลูกน้ำ เช่น "101,105,208"
# - หากเว้นว่าง "" (ค่าปกติ) จะได้ TEST_CODES = None คือรันทุกสาขาที่มีลิงก์ในไฟล์ Excel
_test_env = os.getenv("TEST_CODES", "").strip()
TEST_CODES = [c.strip() for c in _test_env.split(",") if c.strip()] if _test_env else None

# จำนวนชั่วโมงชดเชยเพื่อตัดรอบวันใหม่ (สำคัญมากสำหรับการรันข้ามวัน เช่น 18:15 -> 00:15 -> 06:15 -> 12:15)
# - ค่า "6" = ตัดขึ้นรอบวันใหม่ตั้งแต่ 18:00 น. เป็นต้นไป ทำให้ทั้ง 4 รอบ (18:15 น., 00:15 น., 06:15 น., 12:15 น.)
#   รวมถึงการกดรันเก็บตกเพิ่มเองก่อน 18:00 น. ใช้โฟลเดอร์ Checkpoint ก้อนเดียวกันทั้งหมดต่อเนื่องจนครบทุกสาขา
# - หากตั้งเป็น "-12" จะตัดวันใหม่ตอนเที่ยงวัน (12:00 น.) แทน
# - หากไม่ได้รันข้ามเที่ยงคืน สามารถตั้งเป็น "0" (ตัดวันใหม่ตอน 00:00 น. ตามเวลาจริง) ได้
CYCLE_SHIFT_HOURS = int(os.getenv("CYCLE_SHIFT_HOURS", "6") or "0")

# รหัสประจำรอบการรัน รูปแบบ YYYYMMDD (เช่น "20261206") ใช้แยกโฟลเดอร์ Checkpoint ไม่ให้ปนกับข้อมูลวันอื่น
# - หากเว้นว่าง "" (ค่าปกติ) จะคำนวณจากเวลาไทย + CYCLE_SHIFT_HOURS ให้อัตโนมัติ
# - หากต้องการบังคับรันเก็บตกของวันไหนเจาะจง สามารถระบุวันที่ เช่น "20261205" ทับได้เลย
RUN_TAG = (
    os.getenv("RUN_TAG", "").strip()
    or (datetime.now(TZ) + timedelta(hours=CYCLE_SHIFT_HOURS)).strftime("%Y%m%d")
)

# จำนวนคอมเมนต์สูงสุดต่อโพสต์ และจำนวนคอมเมนต์ตอบกลับ (Reply) สูงสุดต่อคอมเมนต์ที่ต้องการดึง
MAX_COMMENTS_PER_POST = int(os.getenv("MAX_COMMENTS_PER_POST", "50") or "50")
MAX_REPLIES_PER_COMMENT = int(os.getenv("MAX_REPLIES_PER_COMMENT", "20") or "20")

# เวลาจำกัดสูงสุดต่อรอบ (นาที) ก่อนที่สคริปต์จะหยุดดึงสาขาเพิ่มอย่างปลอดภัย เพื่อลงไปสร้างไฟล์ Excel/CSV/Zip
# - ต้องตั้งให้น้อยกว่าค่า timeout-minutes ในไฟล์ .yml อย่างน้อย 15-20 นาที (เช่น .yml ตั้ง 350 -> ตั้งค่านี้ 330)
# - ช่วยป้องกันไม่ให้โดน GitHub สั่ง Cancel กลางคันจนไม่ได้ไฟล์ Excel ออกมา
SOFT_TIME_LIMIT_MINUTES = int(os.getenv("SOFT_TIME_LIMIT_MINUTES", "330") or "330")

# ==============================================================================
# โครงสร้างโฟลเดอร์และไฟล์ระบบภายใน (อ้างอิงจาก github_export_dir และ RUN_TAG)
# ==============================================================================
OUT_DIR = github_export_dir                                             # โฟลเดอร์หลักเก็บไฟล์ Export ทั้งหมด
COVERS_DIR = os.path.join(OUT_DIR, "covers")                            # โฟลเดอร์เก็บรูปปกคลิป (ใช้ซ้ำข้ามวันได้ ไม่โหลดซ้ำ)
CKPT_DIR = os.path.join(OUT_DIR, f"checkpoints_{RUN_TAG}")              # โฟลเดอร์เก็บ Checkpoint รายสาขาของรอบ RUN_TAG นี้
DONE_LOG = os.path.join(OUT_DIR, f"completed_branches_{RUN_TAG}.json")  # ไฟล์รวมรายชื่อรหัสสาขาที่ดึงสถานะ OK แล้วในรอบนี้
LOG_DIR = os.path.join(OUT_DIR, "logs")                                 # โฟลเดอร์เก็บไฟล์ .log ประวัติการทำงานแต่ละครั้ง
COVER_BASE_URL = "covers/"                                              # Prefix พาธรูปปกที่เขียนลงในไฟล์ CSV/Excel/JSON

for d in (OUT_DIR, COVERS_DIR, CKPT_DIR, LOG_DIR):
    os.makedirs(d, exist_ok=True)

print("Using Excel :", EXCEL)
print("Output Dir  :", OUT_DIR)
print("Checkpoint  :", CKPT_DIR)
print("Log Dir     :", LOG_DIR)

# ==============================================================================
# 2) Functions ทั้งหมด (อ่านสาขา, Log, Checkpoint/Resume, ดึงโพสต์/ปก/followers/profile_like/คอมเมนต์)
# ==============================================================================
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

_mode_suffix = (
    f"_shard{SHARD_INDEX + 1}of{SHARD_TOTAL}"
    if RUN_MODE == "scrape" and SHARD_TOTAL > 1
    else (f"_{RUN_MODE}" if RUN_MODE != "all" else "")
)
log_file = os.path.join(LOG_DIR, f"tiktok_run_{RUN_TAG}{_mode_suffix}_{datetime.now(TZ).strftime('%H%M%S')}.log")
logger = logging.getLogger(f"tiktok_run_{RUN_TAG}")
logger.setLevel(logging.INFO)
logger.handlers.clear()
logger.propagate = False
_fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
_fh = logging.FileHandler(log_file, encoding="utf-8")
_fh.setFormatter(_fmt)
_sh = logging.StreamHandler()
_sh.setFormatter(_fmt)
logger.addHandler(_fh)
logger.addHandler(_sh)
logger.info("Log started -> %s", log_file)


def clean_branch_code(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, (int, float)):
        return str(int(val))
    return re.sub(r"\.0$", "", str(val).strip())


def read_branches(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        hi = next(
            (i for i, r in enumerate(rows) if r and "รหัสสาขา" in [str(c).strip() if c is not None else "" for c in r]),
            None,
        )
        if hi is None:
            continue
        headers = [str(c).strip() if c is not None else "" for c in rows[hi]]
        ix = {h: idx for idx, h in enumerate(headers) if h}
        link_col = next((k for k in ["ลิงก์ TikTok", "ลิงก์TikTok", "tiktok_url", "TikTok"] if k in ix), None)
        name_col = next((k for k in ["ชื่อสาขา", "branch_name", "branch", "name"] if k in ix), None)
        out = []
        for r in rows[hi + 1 :]:
            code_str = clean_branch_code(r[ix["รหัสสาขา"]])
            if not code_str:
                continue
            raw_link = str(r[ix[link_col]] or "") if link_col else ""
            m = re.search(r"tiktok\.com/@([^/?\s]+)", raw_link)
            handle = m.group(1) if m else None
            if not handle and raw_link.startswith("@"):
                handle = raw_link.lstrip("@").split("/")[0].strip()
            out.append({
                "code": code_str,
                "name": str(r[ix[name_col]]).strip() if name_col and r[ix[name_col]] is not None else code_str,
                "handle": handle,
            })
        if out:
            return out
    raise ValueError(f"ไม่พบข้อมูลสาขาที่มีคอลัมน์ 'รหัสสาขา' ในไฟล์ {path}")


_COVER_EXT_BY_TYPE = {
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/png": ".png",
    "image/webp": ".webp",
    "image/gif": ".gif",
    "image/avif": ".avif",
    "image/heic": ".heic",
}


def _sniff_image_ext(data):
    if data[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png"
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return ".gif"
    if data[4:8] == b"ftyp":
        return ".avif" if data[8:12] in (b"avif", b"avis") else ".heic"
    return None


def find_existing_cover_file(post_id):
    pid = re.sub(r"[^0-9A-Za-z_-]", "", str(post_id or ""))
    if not pid:
        return None
    for ext in set(_COVER_EXT_BY_TYPE.values()):
        fp = os.path.join(COVERS_DIR, pid + ext)
        if os.path.exists(fp) and os.path.getsize(fp) > 0:
            return fp
    return None


def save_cover(post_id, candidates, retries=2):
    existing = find_existing_cover_file(post_id)
    if existing:
        return existing
    pid = re.sub(r"[^0-9A-Za-z_-]", "", str(post_id or ""))
    urls = [u for u in dict.fromkeys(candidates or []) if u]
    if not pid or not urls:
        return None
    os.makedirs(COVERS_DIR, exist_ok=True)
    headers = {
        "User-Agent": UA,
        "Referer": "https://www.tiktok.com/",
        "Accept": "image/avif,image/webp,image/*,*/*;q=0.8",
    }
    for url in urls:
        for attempt in range(retries + 1):
            try:
                resp = requests.get(url, headers=headers, timeout=20)
            except requests.RequestException:
                time.sleep(1 + attempt)
                continue
            if resp.status_code == 200 and resp.content:
                ext = _sniff_image_ext(resp.content)
                if ext:
                    fp = os.path.join(COVERS_DIR, pid + ext)
                    with open(fp + ".part", "wb") as f:
                        f.write(resp.content)
                    os.replace(fp + ".part", fp)
                    return fp
                break
            if resp.status_code in (401, 403, 404, 410):
                break
            time.sleep(1 + attempt)
    return None


def file_to_data_uri(path):
    if not path or not os.path.exists(path):
        return None
    ext = os.path.splitext(path)[1].lower()
    ctype = {v: k for k, v in _COVER_EXT_BY_TYPE.items() if k != "image/jpg"}.get(ext, "image/jpeg")
    with open(path, "rb") as f:
        return f"data:{ctype};base64," + base64.b64encode(f.read()).decode("ascii")


def fetch_posts(handle, limit, since):
    collected_entries = []
    state = {"seen": 0, "old_streak": 0, "fol": None, "like": None}

    def _early_stop_filter(info_dict, *, incomplete=False):
        if incomplete or not isinstance(info_dict, dict):
            return None
        if info_dict.get("_type") in ("playlist", "multi_video"):
            return None
        if state["fol"] is None and info_dict.get("channel_follower_count"):
            state["fol"] = int(info_dict["channel_follower_count"])
        if state["like"] is None and info_dict.get("channel_like_count") is not None:
            state["like"] = int(info_dict["channel_like_count"])

        state["seen"] += 1
        collected_entries.append(info_dict)

        ts = info_dict.get("timestamp")
        if ts:
            dt = datetime.fromtimestamp(ts, TZ)
            if dt < since:
                # ข้าม 5 คลิปแรกเผื่อเป็นคลิปปักหมุด (Pinned Posts มีได้สูงสุด 3 คลิป)
                if state["seen"] > 5:
                    state["old_streak"] += 1
                    if state["old_streak"] >= 6:
                        raise RejectedVideoReached("reached old posts past DAYS window")
            else:
                state["old_streak"] = 0
        return None

    opts = {
        "quiet": True,
        "no_warnings": True,
        "skip_download": True,
        "playlistend": limit,
        "ignoreerrors": True,
        "socket_timeout": 20,
        "retries": 2,
        "extractor_retries": 2,
        "match_filter": _early_stop_filter,
        "http_headers": {"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"},
    }
    info = None
    try:
        with YoutubeDL(opts) as ydl:
            info = ydl.extract_info(f"https://www.tiktok.com/@{handle}", download=False)
    except RejectedVideoReached:
        pass

    if not info and not collected_entries:
        raise RuntimeError("no data returned (blocked or handle changed)")

    author_followers = (
        int(info["channel_follower_count"])
        if isinstance(info, dict) and info.get("channel_follower_count")
        else state["fol"]
    )
    author_profile_like = (
        int(info["channel_like_count"])
        if isinstance(info, dict) and info.get("channel_like_count") is not None
        else state["like"]
    )
    entries = collected_entries if collected_entries else ((info.get("entries") or []) if isinstance(info, dict) else [])
    posts = []
    for e in entries:
        if not e:
            continue
        if author_followers is None and e.get("channel_follower_count"):
            author_followers = int(e["channel_follower_count"])
        if author_profile_like is None and e.get("channel_like_count") is not None:
            author_profile_like = int(e["channel_like_count"])
        ts = e.get("timestamp")
        if not ts:
            continue
        dt = datetime.fromtimestamp(ts, TZ)
        if dt < since:
            continue
        cover_url = e.get("thumbnail") or ""
        cover_candidates = [cover_url] if cover_url else []
        if isinstance(e.get("thumbnails"), list):
            for th in reversed(e["thumbnails"]):
                if isinstance(th, dict) and th.get("url") and th["url"] not in cover_candidates:
                    cover_candidates.append(th["url"])
        if not cover_url and cover_candidates:
            cover_url = cover_candidates[0]
        posts.append({
            "id": str(e.get("id", "")),
            "date": dt.strftime("%Y-%m-%d"),
            "time": dt.strftime("%H:%M"),
            "cap": (e.get("description") or e.get("title") or "").replace("\n", " "),
            "cover_url": cover_url,
            "cover_candidates": cover_candidates,
            "v": e.get("view_count") or 0,
            "l": e.get("like_count") or 0,
            "c": e.get("comment_count") or 0,
            "s": e.get("repost_count") or e.get("share_count") or 0,
            "url": e.get("webpage_url") or f"https://www.tiktok.com/@{handle}/video/{e.get('id', '')}",
        })
    return posts, author_followers, author_profile_like


def _extract_profile_stats_from_html(html_text):
    fol_val, like_val = None, None
    m_fol = re.search(r'"followerCount"\s*:\s*(\d+)', html_text)
    if m_fol:
        fol_val = int(m_fol.group(1))
    m_like = re.search(r'"(?:heartCount|diggCount)"\s*:\s*(\d+)', html_text)
    if m_like:
        like_val = int(m_like.group(1))
    if fol_val is None or like_val is None:
        m_reh = re.search(r'id="__UNIVERSAL_DATA_FOR_REHYDRATION__"[^>]*>(.*?)</script>', html_text, re.S)
        if m_reh:
            try:
                data = json.loads(m_reh.group(1))

                def find_key(obj, target):
                    if isinstance(obj, dict):
                        if target in obj and obj[target] is not None:
                            return obj[target]
                        for v in obj.values():
                            res = find_key(v, target)
                            if res is not None:
                                return res
                    elif isinstance(obj, list):
                        for item in obj:
                            res = find_key(item, target)
                            if res is not None:
                                return res
                    return None

                if fol_val is None:
                    fc = find_key(data, "followerCount")
                    if fc is not None:
                        fol_val = int(fc)
                if like_val is None:
                    hc = find_key(data, "heartCount")
                    if hc is None:
                        hc = find_key(data, "diggCount")
                    if hc is not None:
                        like_val = int(hc)
            except Exception:
                pass
    return fol_val, like_val


def fetch_follower_and_profile_like(handle, fallback_fol=None, fallback_like=None):
    """ดึงยอดผู้ติดตาม (followers) และยอดไลก์รวมของโปรไฟล์ (profile_like) แบบเบาเครื่อง"""
    fol = int(fallback_fol) if fallback_fol is not None else None
    prof_like = int(fallback_like) if fallback_like is not None else None
    if fol is not None and prof_like is not None:
        return fol, prof_like

    try:
        headers = {
            "User-Agent": UA,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "th-TH,th;q=0.9,en-US;q=0.8,en;q=0.7",
            "Referer": "https://www.tiktok.com/",
        }
        resp = requests.get(f"https://www.tiktok.com/@{handle}", headers=headers, timeout=25)
        w_fol, w_like = _extract_profile_stats_from_html(resp.text)
        if fol is None and w_fol is not None:
            fol = w_fol
        if prof_like is None and w_like is not None:
            prof_like = w_like
    except Exception as e:
        logger.warning("web profile fetch error for @%s: %s", handle, e)

    if fol is None or prof_like is None:
        opts = {
            "quiet": True,
            "no_warnings": True,
            "skip_download": True,
            "playlistend": 1,
            "ignoreerrors": True,
            "http_headers": {"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"},
        }
        try:
            with YoutubeDL(opts) as ydl:
                info = ydl.extract_info(f"https://www.tiktok.com/@{handle}", download=False)
            if isinstance(info, dict):
                if fol is None and info.get("channel_follower_count"):
                    fol = int(info["channel_follower_count"])
                if prof_like is None and info.get("channel_like_count") is not None:
                    prof_like = int(info["channel_like_count"])
                for e in info.get("entries") or []:
                    if not e:
                        continue
                    if fol is None and e.get("channel_follower_count"):
                        fol = int(e["channel_follower_count"])
                    if prof_like is None and e.get("channel_like_count") is not None:
                        prof_like = int(e["channel_like_count"])
        except Exception as e:
            logger.warning("yt-dlp profile fallback error for @%s: %s", handle, e)

    return fol, prof_like


def fetch_tiktok_replies(post_id, comment_id, max_count=MAX_REPLIES_PER_COMMENT):
    replies, cursor, aid = [], 0, 1988
    try:
        while len(replies) < max_count:
            url = (
                f"https://www.tiktok.com/api/comment/list/reply/?aid={aid}"
                f"&aweme_id={post_id}&comment_id={comment_id}&count=20&cursor={cursor}"
            )
            resp = requests.get(url, headers={"User-Agent": UA, "Referer": "https://www.tiktok.com/"}, timeout=20)
            if resp.status_code != 200:
                break
            data = resp.json()
            items = data.get("comments", [])
            if not items:
                break
            for r in items:
                user_info = r.get("user", {})
                reply_text = r.get("text", "") or ("[สติกเกอร์]" if r.get("sticker") else "")
                replies.append({
                    "postId": str(post_id),
                    "parent_cid": str(comment_id),
                    "cid": str(r.get("cid", "")),
                    "u": user_info.get("unique_id", "unknown"),
                    "t": reply_text,
                    "l": r.get("digg_count", 0),
                    "ts": datetime.fromtimestamp(r.get("create_time", time.time()), TZ).isoformat(),
                    "is_author_digged": r.get("is_author_digged", False),
                })
            if not data.get("has_more", False):
                break
            cursor = data.get("cursor", cursor + 20)
            time.sleep(0.4)
    except Exception:
        pass
    return replies[:max_count]


def fetch_tiktok_comments(post_id, max_count=MAX_COMMENTS_PER_POST):
    comments_list, cursor, aid = [], 0, 1988
    try:
        while len(comments_list) < max_count:
            url = f"https://www.tiktok.com/api/comment/list/?aid={aid}&aweme_id={post_id}&count=50&cursor={cursor}"
            resp = requests.get(url, headers={"User-Agent": UA, "Referer": "https://www.tiktok.com/"}, timeout=20)
            if resp.status_code != 200:
                break
            data = resp.json()
            comments = data.get("comments", [])
            if not comments:
                break
            for c in comments:
                user_info = c.get("user", {})
                comment_text = c.get("text", "") or ("[สติกเกอร์]" if c.get("sticker") else "")
                cid_str = str(c.get("cid", ""))
                reply_total = c.get("reply_comment_total", 0) or 0
                replies = (
                    fetch_tiktok_replies(post_id, cid_str, max_count=MAX_REPLIES_PER_COMMENT)
                    if reply_total > 0
                    else []
                )
                comments_list.append({
                    "postId": str(post_id),
                    "cid": cid_str,
                    "u": user_info.get("unique_id", "unknown"),
                    "t": comment_text,
                    "l": c.get("digg_count", 0),
                    "ts": datetime.fromtimestamp(c.get("create_time", time.time()), TZ).isoformat(),
                    "is_author_digged": c.get("is_author_digged", False),
                    "reply_count": reply_total,
                    "replies": replies,
                })
            if not data.get("has_more", False):
                break
            cursor = data.get("cursor", cursor + 50)
            time.sleep(0.4)
    except Exception:
        pass
    return comments_list[:max_count]


def load_completed_codes():
    codes = set()
    if os.path.exists(DONE_LOG):
        with open(DONE_LOG, "r", encoding="utf-8") as f:
            codes.update(clean_branch_code(x) for x in json.load(f) if clean_branch_code(x))
    for fn in os.listdir(CKPT_DIR):
        if fn.startswith("branch_") and fn.endswith(".json"):
            c = clean_branch_code(fn[len("branch_") : -len(".json")])
            if c:
                codes.add(c)
    return codes


def save_branch_checkpoint(code_str, b_info, posts_list, comments_dict, fol_val, profile_like_val=None, status="OK"):
    payload = {
        "code": code_str,
        "b": b_info,
        "posts": posts_list,
        "comments": comments_dict,
        "fol": fol_val,
        "profile_like": profile_like_val,
        "status": status,
        "saved_at": datetime.now(TZ).isoformat(),
    }
    with open(os.path.join(CKPT_DIR, f"branch_{code_str}.json"), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False)
    if RUN_MODE != "scrape":
        done = load_completed_codes()
        done.add(code_str)
        with open(DONE_LOG, "w", encoding="utf-8") as f:
            json.dump(sorted(list(done)), f, ensure_ascii=False, indent=2)


def is_tiktok_account_not_found(handle):
    """ตรวจสอบว่าบัญชี TikTok ไม่มีอยู่จริง/ปิดบัญชี/เปลี่ยนชื่อ @handle ไปแล้วหรือไม่"""
    try:
        headers = {
            "User-Agent": UA,
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.9",
            "Referer": "https://www.tiktok.com/",
        }
        resp = requests.get(f"https://www.tiktok.com/@{handle}", headers=headers, timeout=15)
        if resp.status_code == 404:
            return True
        txt = resp.text or ""
        if '"statusCode":10202' in txt or '"statusCode":10221' in txt or '"statusCode":10222' in txt:
            return True
        if re.search(r'"webapp\.user-detail"\s*:\s*\{[^}]*"statusCode"\s*:\s*(10202|10221|10222)\b', txt):
            return True
    except Exception:
        pass
    return False


def load_all_checkpoints_into_memory():
    res_map, cmt_map, err_list = {}, {}, []
    for fn in sorted(os.listdir(CKPT_DIR)):
        if not fn.startswith("branch_") or not fn.endswith(".json"):
            continue
        with open(os.path.join(CKPT_DIR, fn), "r", encoding="utf-8") as f:
            d = json.load(f)
        code_str = clean_branch_code(d.get("code"))
        if not code_str:
            continue
        if d.get("status") == "OK":
            res_map[code_str] = {
                "b": d.get("b", {}),
                "posts": d.get("posts", []),
                "fol": d.get("fol"),
                "profile_like": d.get("profile_like"),
            }
            for pid, cdata in (d.get("comments") or {}).items():
                cmt_map[str(pid)] = cdata
        else:
            b_info = d.get("b") or {}
            err_list.append(f"{code_str} ({b_info.get('name', code_str)}) @{b_info.get('handle', '')} [{d.get('status')}]")
    return res_map, cmt_map, err_list


# ==============================================================================
# 3) เติมยอด followers และ profile_like และ 4) ดึงข้อมูลสาขาที่ยังขาด (ทำงานในโหมด all / scrape)
# ==============================================================================
now = datetime.now(TZ)
today = f"{RUN_TAG[:4]}-{RUN_TAG[4:6]}-{RUN_TAG[6:8]}" if re.fullmatch(r"\d{8}", RUN_TAG) else now.strftime("%Y-%m-%d")
_base_date = Date.fromisoformat(today) - timedelta(days=DAYS)
since = datetime(_base_date.year, _base_date.month, _base_date.day, 0, 0, 0, tzinfo=TZ)

all_branches = read_branches(EXCEL)
excel_code_map = {clean_branch_code(b["code"]): b for b in all_branches}

if RUN_MODE in ("all", "scrape"):
    missing_stat_files = []
    for fn in sorted(os.listdir(CKPT_DIR)):
        if not fn.startswith("branch_") or not fn.endswith(".json"):
            continue
        fp = os.path.join(CKPT_DIR, fn)
        with open(fp, "r", encoding="utf-8") as f:
            d = json.load(f)
        if d.get("status") == "OK" and (d.get("fol") is None or d.get("profile_like") is None):
            missing_stat_files.append((fp, d))

    if SHARD_TOTAL > 1:
        missing_stat_files = missing_stat_files[SHARD_INDEX::SHARD_TOTAL]

    logger.info("พบสาขาที่ยังขาด followers หรือ profile_like (ส่วนของเครื่องนี้): %d สาขา", len(missing_stat_files))
    updated_cnt = 0
    for idx, (fp, d) in enumerate(missing_stat_files, 1):
        b = d.get("b") or {}
        code_str = clean_branch_code(d.get("code"))
        handle = b.get("handle")
        if not handle:
            continue
        fol, prof_like = fetch_follower_and_profile_like(
            handle, fallback_fol=d.get("fol"), fallback_like=d.get("profile_like")
        )
        changed = False
        if d.get("fol") is None and fol is not None:
            d["fol"] = fol
            changed = True
        if d.get("profile_like") is None and prof_like is not None:
            d["profile_like"] = prof_like
            changed = True
        if changed:
            with open(fp, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False)
            updated_cnt += 1
        logger.info(
            "[%d/%d] %s %s -> followers=%s | profile_like=%s",
            idx,
            len(missing_stat_files),
            code_str,
            b.get("name"),
            d.get("fol"),
            d.get("profile_like"),
        )
        time.sleep(random.uniform(1.2, 2.5))

    logger.info("✅ อัปเดต followers/profile_like เพิ่ม: %d/%d สาขา", updated_cnt, len(missing_stat_files))

    # ล้างเฉพาะ checkpoint ที่ status != "OK" (ยกเว้น NOT_FOUND ที่ลิงก์ใน Excel ยังไม่ได้เปลี่ยน จะข้ามให้เลยไม่ต้องยิงซ้ำ)
    reset_non_ok = []
    for idx_fn, fn in enumerate(sorted(os.listdir(CKPT_DIR))):
        if not fn.startswith("branch_") or not fn.endswith(".json"):
            continue
        fp = os.path.join(CKPT_DIR, fn)
        with open(fp, "r", encoding="utf-8") as f:
            d = json.load(f)
        c = clean_branch_code(d.get("code"))
        st = d.get("status")
        if st != "OK":
            b_now = excel_code_map.get(c, {})
            old_handle = (d.get("b") or {}).get("handle")
            if st == "NOT_FOUND" and b_now.get("handle") == old_handle:
                continue
            if RUN_MODE == "all" or (idx_fn % SHARD_TOTAL == SHARD_INDEX):
                os.remove(fp)
            if b_now.get("handle"):
                reset_non_ok.append(f"{c} ({b_now.get('name')}) @{b_now.get('handle')}")

    ok_only_codes = set()
    not_found_codes = set()
    for fn in os.listdir(CKPT_DIR):
        if fn.startswith("branch_") and fn.endswith(".json"):
            with open(os.path.join(CKPT_DIR, fn), "r", encoding="utf-8") as f:
                d = json.load(f)
            c_code = clean_branch_code(d.get("code"))
            if d.get("status") == "OK":
                ok_only_codes.add(c_code)
            elif d.get("status") == "NOT_FOUND":
                not_found_codes.add(c_code)

    if RUN_MODE != "scrape":
        with open(DONE_LOG, "w", encoding="utf-8") as f:
            json.dump(sorted(list(ok_only_codes)), f, ensure_ascii=False, indent=2)

    if reset_non_ok:
        logger.info("🔄 พบสาขาที่อัปเดตลิงก์ใหม่ / ยังไม่สมบูรณ์ %d สาขา: %s", len(reset_non_ok), reset_non_ok)

    done_or_dead_codes = ok_only_codes | not_found_codes
    seen_pool_codes = set()
    pending_pool = []
    allowed_test = {clean_branch_code(c) for c in TEST_CODES} if TEST_CODES else None
    for b in all_branches:
        c_code = clean_branch_code(b["code"])
        if not b.get("handle") or c_code in seen_pool_codes:
            continue
        if allowed_test is not None:
            if c_code in allowed_test:
                pending_pool.append(b)
                seen_pool_codes.add(c_code)
        elif c_code not in done_or_dead_codes:
            pending_pool.append(b)
            seen_pool_codes.add(c_code)

    no_link_branches = [
        b for b in all_branches if clean_branch_code(b["code"]) not in ok_only_codes and not b.get("handle")
    ]

    shard_pool = pending_pool[SHARD_INDEX::SHARD_TOTAL] if SHARD_TOTAL > 1 else pending_pool
    to_run_now = shard_pool[:BATCH_SIZE] if (BATCH_SIZE and BATCH_SIZE > 0) else shard_pool
    logger.info(
        "เครื่องที่ %d/%d | สาขาใน Excel: %d | เสร็จเดิม (OK): %d | ไม่มีลิงก์: %d | รอดึงรวม: %d | แบ่งให้เครื่องนี้รัน: %d",
        SHARD_INDEX + 1,
        SHARD_TOTAL,
        len(all_branches),
        len(ok_only_codes),
        len(no_link_branches),
        len(pending_pool),
        len(to_run_now),
    )

    shard_done_cnt = 0
    shard_fail_list = []
    try:
        for idx, b in enumerate(to_run_now, 1):
            elapsed_min = (time.monotonic() - SCRIPT_START_MONOTONIC) / 60.0
            if SOFT_TIME_LIMIT_MINUTES > 0 and elapsed_min >= SOFT_TIME_LIMIT_MINUTES:
                logger.warning(
                    "⏰ ใช้เวลาถึงเกณฑ์ปลอดภัย %.1f/%d นาทีแล้ว — หยุดดึงสาขาเพิ่มในรอบนี้ เพื่อบันทึกผลทันที",
                    elapsed_min,
                    SOFT_TIME_LIMIT_MINUTES,
                )
                break

            code_str = clean_branch_code(b["code"])
            logger.info("[Shard %d/%d | %d/%d] > %s %s @%s", SHARD_INDEX + 1, SHARD_TOTAL, idx, len(to_run_now), code_str, b["name"], b["handle"])
            ps, fol_from_ytdlp, like_from_ytdlp, last_err = None, None, None, None
            account_missing = False
            for attempt in range(3):
                try:
                    ps, fol_from_ytdlp, like_from_ytdlp = fetch_posts(b["handle"], LIMIT, since)
                    last_err = None
                    break
                except Exception as e:
                    last_err = e
                    if attempt == 0 and is_tiktok_account_not_found(b["handle"]):
                        account_missing = True
                        break
                    if attempt < 2:
                        wait_s = 5 * (attempt + 1)
                        logger.warning("   retry %d/2 in %ss (%s)", attempt + 1, wait_s, e)
                        time.sleep(wait_s)

            if account_missing:
                logger.warning("   ⚠️ ไม่พบบัญชี TikTok @%s (ปิดบัญชีหรือเปลี่ยนชื่อ) — บันทึกข้ามอัตโนมัติ", b["handle"])
                save_branch_checkpoint(code_str, b, [], {}, None, profile_like_val=None, status="NOT_FOUND")
                shard_fail_list.append(f"{code_str} (@{b['handle']} - ไม่พบบัญชี)")
                continue

            if last_err is not None:
                logger.error("   ❌ ดึงไม่ได้ (%s): %s", b["handle"], last_err)
                shard_fail_list.append(f"{code_str} (@{b['handle']})")
                continue

            cov_ok = 0
            for p in ps:
                fp = save_cover(p["id"], p.get("cover_candidates") or [p.get("cover_url")])
                if fp:
                    p["cover_src"] = p["cover_url"]
                    p["cover_file"] = fp
                    p["cover_url"] = COVER_BASE_URL + os.path.basename(fp)
                    cov_ok += 1

            fol, prof_like = fetch_follower_and_profile_like(
                b["handle"], fallback_fol=fol_from_ytdlp, fallback_like=like_from_ytdlp
            )
            b_comments = {}
            for p in ps:
                if p.get("c", 0) > 0:
                    cms = fetch_tiktok_comments(p["id"], max_count=MAX_COMMENTS_PER_POST)
                    if cms:
                        b_comments[p["id"]] = {
                            "code": code_str,
                            "date": p["date"],
                            "ch": "TT",
                            "postId": p["id"],
                            "cap": p["cap"],
                            "at": datetime.now(timezone.utc).isoformat(),
                            "items": cms,
                        }
                    time.sleep(0.4)

            save_branch_checkpoint(code_str, b, ps, b_comments, fol, profile_like_val=prof_like, status="OK")
            shard_done_cnt += 1
            logger.info(
                "   ✅ saved checkpoint %s | posts=%d | covers=%d/%d | followers=%s | profile_like=%s",
                code_str,
                len(ps),
                cov_ok,
                len(ps),
                fol,
                prof_like,
            )
            time.sleep(random.uniform(3, 6))

    except KeyboardInterrupt:
        logger.warning("⏸️ หยุดชั่วคราวแล้ว — ข้อมูลที่จบไปแล้วถูกเซฟไว้ใน %s เรียบร้อย", CKPT_DIR)

    if RUN_MODE == "scrape":
        logger.info(
            "✅ จบการทำงานโหมด scrape เครื่องที่ %d/%d: สำเร็จเพิ่ม %d/%d สาขา",
            SHARD_INDEX + 1,
            SHARD_TOTAL,
            shard_done_cnt,
            len(to_run_now),
        )
        summary_path = os.getenv("GITHUB_STEP_SUMMARY")
        if summary_path:
            with open(summary_path, "a", encoding="utf-8") as sf:
                sf.write(f"### เครื่องย่อยที่ `{SHARD_INDEX + 1}/{SHARD_TOTAL}` (รอบ `{RUN_TAG}`)\n")
                sf.write(f"- **รับผิดชอบรอบนี้:** `{len(to_run_now)}` สาขา | **ดึงสำเร็จ:** `{shard_done_cnt}` สาขา\n")
                if shard_fail_list:
                    sf.write(f"- **ดึงไม่ผ่านชั่วคราว ({len(shard_fail_list)} สาขา):** `{', '.join(shard_fail_list)}`\n")
        raise SystemExit(0)

results, all_comments, failed = load_all_checkpoints_into_memory()
with open(DONE_LOG, "w", encoding="utf-8") as f:
    json.dump(sorted(list(results.keys())), f, ensure_ascii=False, indent=2)
logger.info("🎉 สรุปล่าสุดรวมทุกเครื่อง (รอบ %s): ดึงสำเร็จทั้งหมด %d สาขา", RUN_TAG, len(results))

# ==============================================================================
# 5) Export ไฟล์รวมจาก checkpoints_<RUN_TAG> ลงโฟลเดอร์ github_export_dir
# ==============================================================================
now = datetime.now(TZ)
today = f"{RUN_TAG[:4]}-{RUN_TAG[4:6]}-{RUN_TAG[6:8]}" if re.fullmatch(r"\d{8}", RUN_TAG) else now.strftime("%Y-%m-%d")
stamp = RUN_TAG

LOCAL_EXPORT = os.path.join(tempfile.gettempdir(), f"tiktok_tmp_export_{stamp}")
if os.path.exists(LOCAL_EXPORT):
    shutil.rmtree(LOCAL_EXPORT)

local_days_dir = os.path.join(LOCAL_EXPORT, "days_json")
local_comments_dir = os.path.join(LOCAL_EXPORT, "comments")
local_thumbs_dir = os.path.join(LOCAL_EXPORT, "thumbs")
for d in (LOCAL_EXPORT, local_days_dir, local_comments_dir, local_thumbs_dir):
    os.makedirs(d, exist_ok=True)

for post_id, c_data in all_comments.items():
    with open(os.path.join(local_comments_dir, f"{post_id}.json"), "w", encoding="utf-8") as f:
        json.dump(c_data, f, ensure_ascii=False)

days = defaultdict(lambda: {"posts": defaultdict(list), "followers": {}})
post_rows, follower_rows = [], []

for code_, r in results.items():
    code_str = clean_branch_code(code_)
    sorted_by_eng = sorted(
        r["posts"],
        key=lambda x: (x.get("l") or 0) + (x.get("c") or 0) + (x.get("s") or 0),
        reverse=True,
    )
    top_ids_for_thumb = {p["id"] for p in sorted_by_eng[:5]}

    for p in r["posts"]:
        post_rows.append({
            "branch_code": code_str,
            "branch": r["b"].get("name", code_str),
            "post_id": str(p["id"]),
            "date": p["date"],
            "time": p["time"],
            "caption": p["cap"],
            "cover_url": p.get("cover_url", ""),
            "views": p["v"],
            "likes": p["l"],
            "comments": p["c"],
            "shares": p["s"],
            "url": p["url"],
        })
        days[p["date"]]["posts"][code_str].append({
            "ch": "TT",
            "id": p["id"],
            "time": p["time"],
            "url": p["url"],
            "cap": p["cap"][:90],
            "cover_url": p.get("cover_url", ""),
            "m": {
                "v": p["v"] or 0,
                "l": p["l"] or 0,
                "c": p["c"] or 0,
                "s": p["s"] or 0,
                "at": datetime.now(timezone.utc).isoformat(),
            },
        })
        cov_fp = p.get("cover_file")
        if not cov_fp or not os.path.exists(cov_fp):
            cov_fp = find_existing_cover_file(p["id"])
        if p["id"] in top_ids_for_thumb and cov_fp:
            b64_img = file_to_data_uri(cov_fp)
            if b64_img:
                with open(os.path.join(local_thumbs_dir, f"{p['id']}.json"), "w", encoding="utf-8") as tf:
                    json.dump(
                        {"d": b64_img, "ch": "TT", "at": datetime.now(timezone.utc).isoformat()},
                        tf,
                        ensure_ascii=False,
                    )

    follower_rows.append({
        "date": today,
        "branch_code": code_str,
        "branch": r["b"].get("name", code_str),
        "followers": r.get("fol"),
        "profile_like": r.get("profile_like"),
    })
    fol_obj = {"tt": r.get("fol"), "fb": None}
    if r.get("profile_like") is not None:
        fol_obj["tt_likes"] = r.get("profile_like")
        fol_obj["profile_like"] = r.get("profile_like")
    days[today]["followers"][code_str] = fol_obj

t0 = Date.fromisoformat(today)
for i in range(1, DAYS + 1):
    days[(t0 - timedelta(days=i)).isoformat()]

ok_codes = sorted(results.keys())
for d, v in sorted(days.items()):
    counts = {} if d >= today else {c: {"tt": len(v["posts"].get(c, [])), "fb": None} for c in ok_codes}
    with open(os.path.join(local_days_dir, f"{d}.json"), "w", encoding="utf-8") as f:
        json.dump({"date": d, "posts": v["posts"], "followers": v["followers"], "counts": counts}, f, ensure_ascii=False)

comment_all_rows, comment_reply_rows = [], []
for post_id, c_data in all_comments.items():
    for item in c_data.get("items", []):
        replies = item.get("replies", [])
        is_handled = bool(item.get("is_author_digged")) or (len(replies) > 0)
        base_row = {
            "branch_code": clean_branch_code(c_data.get("code")),
            "post_id": str(post_id),
            "post_date": c_data.get("date"),
            "caption": c_data.get("cap"),
            "comment_id": str(item.get("cid", "")),
            "username": item.get("u"),
            "comment_text": item.get("t"),
            "likes": item.get("l"),
            "comment_time": item.get("ts"),
            "is_author_digged": item.get("is_author_digged"),
        }
        comment_all_rows.append(base_row)
        comment_reply_rows.append({
            **base_row,
            "reply_count": item.get("reply_count", len(replies)),
            "has_reply": len(replies) > 0,
            "is_handled": is_handled,
            "reply_texts": " | ".join([rep.get("t", "") for rep in replies]),
        })

df_posts = pd.DataFrame(post_rows)
df_followers = pd.DataFrame(follower_rows, columns=["date", "branch_code", "branch", "followers", "profile_like"])
df_comments_all = pd.DataFrame(comment_all_rows)
df_comments_replies = pd.DataFrame(comment_reply_rows)


def clean_for_excel(val):
    if isinstance(val, str):
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", val)
    return val


for df in (df_posts, df_followers, df_comments_all, df_comments_replies):
    if not df.empty:
        if "branch_code" in df.columns:
            df["branch_code"] = df["branch_code"].astype(str).str.replace(r"\.0$", "", regex=True)
        if "post_id" in df.columns:
            df["post_id"] = df["post_id"].astype(str).str.replace(r"\.0$", "", regex=True)
        for col in df.columns:
            if pd.api.types.is_string_dtype(df[col]) or df[col].dtype == "object":
                df[col] = df[col].apply(clean_for_excel)

csv_files = [
    (df_posts, f"tiktok_posts_{stamp}.csv"),
    (df_followers, f"tiktok_followers_{stamp}.csv"),
    (df_comments_all, f"tiktok_comments_all_{stamp}.csv"),
    (df_comments_replies, f"tiktok_comments_with_replies_{stamp}.csv"),
]
for df_obj, fn in csv_files:
    df_obj.to_csv(os.path.join(LOCAL_EXPORT, fn), index=False, encoding="utf-8-sig")

local_xlsx = os.path.join(LOCAL_EXPORT, f"tiktok_{stamp}.xlsx")
with pd.ExcelWriter(local_xlsx, engine="openpyxl") as writer:
    df_followers.to_excel(writer, sheet_name=f"tiktok_followers_{stamp}", index=False)
    df_posts.to_excel(writer, sheet_name=f"tiktok_posts_{stamp}", index=False)
    df_comments_replies.to_excel(writer, sheet_name="tiktok_comments_with_replies", index=False)
    df_comments_all.to_excel(writer, sheet_name="tiktok_comments_all", index=False)

local_zip = os.path.join(LOCAL_EXPORT, f"days_json_{stamp}.zip")
with zipfile.ZipFile(local_zip, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
    for sub_dir in ("days_json", "comments", "thumbs"):
        sub_full = os.path.join(LOCAL_EXPORT, sub_dir)
        if not os.path.exists(sub_full):
            continue
        for root, _, fs in os.walk(sub_full):
            for fn in fs:
                full_p = os.path.join(root, fn)
                rel_p = os.path.relpath(full_p, LOCAL_EXPORT)
                z.write(full_p, rel_p)

os.makedirs(OUT_DIR, exist_ok=True)
for fn in [f"tiktok_{stamp}.xlsx", f"days_json_{stamp}.zip"] + [fn for _, fn in csv_files]:
    shutil.copy2(os.path.join(LOCAL_EXPORT, fn), os.path.join(OUT_DIR, fn))

shutil.rmtree(LOCAL_EXPORT, ignore_errors=True)

logger.info("✅ Export สำเร็จและบันทึกลง %s เรียบร้อยแล้ว", OUT_DIR)
logger.info(
    "   - tiktok_%s.xlsx | days_json_%s.zip | branches=%d | posts=%d | comments=%d",
    stamp,
    stamp,
    len(results),
    len(df_posts),
    len(df_comments_all),
)
logger.info("   - Log file: %s", log_file)

# ==============================================================================
# 6) แสดงผลสรุปความคืบหน้าใน Log และบนหน้าเว็บ GitHub Actions Summary
# ==============================================================================
fol_ok_cnt = int(df_followers["followers"].notna().sum()) if not df_followers.empty else 0
like_ok_cnt = int(df_followers["profile_like"].notna().sum()) if not df_followers.empty else 0
total_ok_cnt = len(df_followers)

print(f"ยอด followers ได้ครบ: {fol_ok_cnt}/{total_ok_cnt} สาขา")
print(f"ยอด profile_like ได้ครบ: {like_ok_cnt}/{total_ok_cnt} สาขา")
if not df_followers.empty:
    print(df_followers.head(20).to_string(index=False))

if not df_posts.empty:
    print(
        df_posts[["branch_code", "branch", "post_id", "date", "caption", "cover_url", "views", "likes"]]
        .head(10)
        .to_string(index=False)
    )

summary_path = os.getenv("GITHUB_STEP_SUMMARY")
if summary_path:
    seen_codes_map = {}
    dup_rows_info = []
    for b in all_branches:
        c = clean_branch_code(b["code"])
        if not b.get("handle"):
            continue
        if c in seen_codes_map:
            dup_rows_info.append(f"{c} ({b['name']} @{b['handle']} ซ้ำกับ @{seen_codes_map[c]['handle']})")
        else:
            seen_codes_map[c] = b

    unique_valid_cnt = len(seen_codes_map)
    not_found_cnt = len(failed)
    remaining_cnt = max(0, unique_valid_cnt - len(results) - not_found_cnt)
    still_pending_list = [
        f"{c} ({b['name']}) @{b['handle']}"
        for c, b in seen_codes_map.items()
        if c not in results and not any(x.startswith(f"{c} ") for x in failed)
    ]

    with open(summary_path, "a", encoding="utf-8") as sf:
        sf.write(f"## สรุปผลการดึงข้อมูล TikTok (รอบ `{RUN_TAG}`)\n\n")
        sf.write(
            f"- **ไฟล์ต้นทาง:** `{EXCEL}` (ทั้งหมด `{len(all_branches)}` แถว | รหัสสาขาที่มีลิงก์ไม่ซ้ำ `{unique_valid_cnt}` สาขา)\n"
        )
        sf.write(
            f"- **ดึงสำเร็จสะสม (OK):** `{len(results)}` สาขา | **ไม่พบบัญชี TikTok:** `{not_found_cnt}` สาขา | **รอดึงเพิ่ม:** `{remaining_cnt}` สาขา\n"
        )
        sf.write(f"- **ยอด Followers ได้ครบ:** `{fol_ok_cnt}/{total_ok_cnt}` สาขา\n")
        sf.write(f"- **ยอด Profile Like ได้ครบ:** `{like_ok_cnt}/{total_ok_cnt}` สาขา\n")
        sf.write(f"- **จำนวนโพสต์รวม:** `{len(df_posts)}` โพสต์ | **คอมเมนต์รวม:** `{len(df_comments_all)}` รายการ\n")
        sf.write(f"- **ไฟล์ผลลัพธ์:** `{OUT_DIR}/tiktok_{stamp}.xlsx`, `{OUT_DIR}/days_json_{stamp}.zip`\n")
        if dup_rows_info:
            sf.write(f"- **หมายเหตุรหัสสาขาซ้ำใน Excel ({len(dup_rows_info)} แถว):** `{', '.join(dup_rows_info)}`\n")
        if failed:
            sf.write(f"- **สาขาที่ไม่พบบัญชี TikTok (ต้องตรวจสอบลิงก์ใน Excel):** `{', '.join(failed)}`\n")
        if still_pending_list:
            sf.write(f"- **สาขาที่ติดบล็อกชั่วคราว/รอดึงเพิ่ม:** `{', '.join(still_pending_list)}`\n")
