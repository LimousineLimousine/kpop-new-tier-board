#!/usr/bin/env python3
"""K-POP 아이돌 주간 평판 자동 수집 및 순위 계산 파이프라인 (v4).

핵심 규칙:
1. 한/영 공식명 병행 매칭(Col 27 한국어명, Col 28 영어명):
   - 가이섬 멜론 일간 1000위·케이팝레이더·유튜브 MV 검색 시 한국어명과 영어명을 모두 시도해 누락 최소화.
2. 활동 종료(해체) 아카이브 이동(data/ended_artists.json):
   - 대시보드에서 활동 종료 처리한 그룹을 현역_통합마스터에서 활동종료_아카이브 시트로 자동 이관.
3. 컴백 활동중(1~3주차, 21일):
   - 3주간 메인 순위 동결, 매일 가이섬 일간 1000위 차트에서 3주 최고 일간 순위 추적, 21일 경과 시 메인 반영 + MV 3주차 고정.
4. 역주행 추적(data/reverse_runs.json):
   - 역주행 종료 전까지 멜론 음원 순위만 자동 업데이트.
"""

import argparse
import datetime
import json
import os
import pathlib
import re
import time
from typing import Any

import httpx
import openpyxl
from bs4 import BeautifulSoup

ROOT = pathlib.Path(__file__).resolve().parent.parent
MASTER_PATH = ROOT / "data" / "kpop_idol_master_2026_12.xlsx"
COMEBACKS_PATH = ROOT / "data" / "comebacks.json"
REVERSE_PATH = ROOT / "data" / "reverse_runs.json"
ENDED_PATH = ROOT / "data" / "ended_artists.json"
EDITS_PATH = ROOT / "data" / "artist_edits.json"
CONFIG_PATH = ROOT / "config" / "scoring.json"
OUT_JSON = ROOT / "docs" / "ranking.json"

KST = datetime.timezone(datetime.timedelta(hours=9))


def today_kst() -> datetime.date:
    return datetime.datetime.now(KST).date()


def now_kst_str() -> str:
    return datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M KST")


def norm_text(s: Any) -> str:
    if s is None:
        return ""
    s = str(s).lower().strip()
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"[^0-9a-z가-힣]", "", s)
    return s


def alias_keys(artist: str, artist_ko: str = "", artist_en: str = "") -> list[str]:
    keys = []
    for raw in (artist, artist_ko, artist_en):
        k = norm_text(raw)
        if k and k not in keys:
            keys.append(k)
    return keys


def extract_youtube_id(url_or_id: str) -> str:
    s = (url_or_id or "").strip()
    if not s:
        return ""
    if re.fullmatch(r"[A-Za-z0-9_-]{11}", s):
        return s
    m = re.search(r"(?:v=|youtu\.be/|shorts/|embed/)([A-Za-z0-9_-]{11})", s)
    return m.group(1) if m else ""


def load_json_list(path: pathlib.Path) -> list[dict]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception as e:
        print(f"[WARN] {path.name} 읽기 실패: {e}")
        return []


def load_config() -> dict:
    return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))


def grade_and_score_lower_is_better(val: int | None, tiers: list, pts_map: dict) -> tuple[str, int]:
    if val is None or val <= 0:
        return "D", pts_map["D"]
    for g, limit in tiers:
        if val <= limit:
            return g, pts_map[g]
    return "D", pts_map["D"]


def grade_and_score_higher_is_better(val: int | None, tiers: list, pts_map: dict) -> tuple[str, int]:
    if val is None:
        return "D", pts_map["D"]
    for g, limit in tiers:
        if val >= limit:
            return g, pts_map[g]
    return "D", pts_map["D"]


def lookup_melon_rank(aliases: list[str], song: str, melon_map: dict, by_song: dict) -> int | None:
    ns = norm_text(song)
    if not ns:
        return None
    for na in aliases:
        if (na, ns) in melon_map:
            return melon_map[(na, ns)]
    if ns in by_song and len(by_song[ns]) == 1:
        return by_song[ns][0][1]
    return None


def search_youtube_mv_id(artist: str, song: str, api_key: str, client: httpx.Client) -> str:
    if not api_key or not artist or not song:
        return ""
    try:
        resp = client.get(
            "https://www.googleapis.com/youtube/v3/search",
            params={"part": "snippet", "type": "video", "maxResults": 5, "q": f"{artist} {song} Official MV", "key": api_key},
        )
        resp.raise_for_status()
        items = resp.json().get("items", [])
        best_id, best_score = "", -999
        for idx, it in enumerate(items):
            vid = it.get("id", {}).get("videoId", "")
            title = (it.get("snippet", {}).get("title") or "").lower()
            channel = (it.get("snippet", {}).get("channelTitle") or "").lower()
            score = 10 - idx
            if any(k in title for k in ["official mv", "official m/v", "m/v", "mv", "music video"]):
                score += 12
            if any(ch in channel for ch in ["official", "hybe", "smtown", "jyp", "starship", "1thek", "stone music", "yg", "cube"]):
                score += 6
            if any(bad in title for bad in ["teaser", "티저", "reaction", "cover", "lyrics", "가사", "shorts", "fancam", "직캠", "dance practice", "안무", "audio", "live"]):
                score -= 15
            if score > best_score and vid:
                best_score, best_id = score, vid
        return best_id
    except Exception as e:
        print(f"[WARN] YouTube MV 자동 검색 실패 ({artist} - {song}): {e}")
        return ""


def fetch_youtube_views(video_ids: list[str], api_key: str) -> dict[str, int]:
    results: dict[str, int] = {}
    if not api_key or not video_ids:
        return results
    unique_ids = list(dict.fromkeys([vid.strip() for vid in video_ids if vid and vid.strip()]))
    with httpx.Client(timeout=20.0) as client:
        for i in range(0, len(unique_ids), 50):
            batch = unique_ids[i : i + 50]
            resp = client.get("https://www.googleapis.com/youtube/v3/videos", params={"part": "statistics", "id": ",".join(batch), "key": api_key})
            resp.raise_for_status()
            for item in resp.json().get("items", []):
                vc = item.get("statistics", {}).get("viewCount")
                if vc is not None:
                    results[item["id"]] = int(vc)
    return results


def fetch_guysome_melon_top1000() -> tuple[dict[tuple[str, str], int], dict[str, list[tuple[str, int]]]]:
    chart: dict[tuple[str, str], int] = {}
    by_song: dict[str, list[tuple[str, int]]] = {}
    url = "https://xn--o39an51b2re.com/melon/daily"
    headers = {"User-Agent": "Mozilla/5.0 (compatible; KpopRankBot/1.0)"}
    try:
        with httpx.Client(timeout=25.0, headers=headers, follow_redirects=True) as client:
            resp = client.get(url)
            resp.raise_for_status()
            soup = BeautifulSoup(resp.text, "html.parser")
            for tr in soup.select("table tbody tr"):
                tds = [td.get_text(" ", strip=True) for td in tr.select("td")]
                if len(tds) < 4:
                    continue
                m_rank = re.search(r"(\d+)", tds[0])
                if not m_rank:
                    continue
                rank = int(m_rank.group(1))
                song = norm_text(tds[1])
                artist = norm_text(tds[2])
                if song and artist:
                    chart.setdefault((artist, song), rank)
                    by_song.setdefault(song, []).append((artist, rank))
    except Exception as e:
        print(f"[WARN] 가이섬 멜론 차트 수집 실패 (기존 값 유지): {e}")
    return chart, by_song


def extract_name_keys(raw_name: str) -> list[str]:
    """'IVE (아이브)' 또는 '아일릿(ILLIT)' 같은 문자열에서 괄호 안팎 이름을 모두 정규화 키로 추출."""
    keys: list[str] = []
    if not raw_name:
        return keys
    s = str(raw_name).strip()
    # 1) 괄호 제거한 바깥 이름
    outer = norm_text(s)
    if outer:
        keys.append(outer)
    # 2) 괄호 안 이름
    for inner in re.findall(r"\(([^)]+)\)", s):
        k = norm_text(inner)
        if k and k not in keys:
            keys.append(k)
    return keys


def fetch_kpop_radar_weekly(platform: str, max_pages: int) -> dict[str, int]:
    """케이팝레이더 주간 팔로워 증가수 수집 (XHR JSON 인터셉트 + DOM 파싱 이중화)."""
    data: dict[str, int] = {}
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print(f"[WARN] playwright 미설치 — {platform} 수집 건너뜀")
        return data

    base_url = f"https://www.kpop-radar.com/{platform}"

    def ingest_json(obj: Any) -> int:
        added = 0
        if isinstance(obj, dict):
            # 리스트 필드 탐색
            for v in obj.values():
                if isinstance(v, (list, dict)):
                    added += ingest_json(v)
        elif isinstance(obj, list):
            for item in obj:
                if isinstance(item, dict):
                    name = (
                        item.get("artistName")
                        or item.get("name")
                        or item.get("artist_name")
                        or item.get("koreanName")
                        or item.get("englishName")
                    )
                    val = None
                    for vk in ("incCount", "increase", "growth", "diff", "weeklyCount", "count", "value"):
                        if vk in item and item[vk] is not None:
                            try:
                                val = int(str(item[vk]).replace(",", "").replace("+", "").strip())
                                break
                            except Exception:
                                pass
                    if name and val is not None:
                        for nm in [name, item.get("koreanName"), item.get("englishName")]:
                            for k in extract_name_keys(str(nm or "")):
                                if k not in data:
                                    data[k] = val
                                    added += 1
        return added

    def parse_dom_text(body_text: str) -> int:
        added = 0
        lines = [ln.strip() for ln in body_text.splitlines() if ln.strip()]
        # 'ARTIST', 'GROWTH', 'TOTAL' 헤더 이후부터 파싱
        start_idx = 0
        for i in range(len(lines) - 2):
            if lines[i].upper() == "ARTIST" and lines[i + 1].upper() == "GROWTH":
                start_idx = i + 3
                break
        i = start_idx
        while i + 2 < len(lines):
            # 패턴: [순위(숫자)] -> [아티스트명] -> [증가수(숫자/콤마)] -> [누적수(숫자/콤마)]
            if re.fullmatch(r"\d+", lines[i]):
                artist_line = lines[i + 1]
                growth_line = lines[i + 2]
                if not re.fullmatch(r"[\d,]+", artist_line) and re.fullmatch(r"[+-]?[\d,]+", growth_line):
                    val = int(growth_line.replace(",", "").replace("+", ""))
                    for k in extract_name_keys(artist_line):
                        if k not in data:
                            data[k] = val
                            added += 1
                    i += 3
                    continue
            i += 1
        return added

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
                locale="ko-KR",
            )
            page = context.new_page()

            def handle_response(resp):
                try:
                    ct = resp.headers.get("content-type", "")
                    if "json" in ct.lower() and "kpop-radar" in resp.url:
                        ingest_json(resp.json())
                except Exception:
                    pass

            page.on("response", handle_response)
            page.goto(base_url, wait_until="networkidle", timeout=40000)
            page.wait_for_timeout(1500)

            # WEEKLY 선택 (기본 DAILY -> WEEKLY 클릭)
            try:
                weekly_btn = page.locator("text=WEEKLY").first
                if weekly_btn.count() > 0:
                    weekly_btn.click(force=True)
                    page.wait_for_timeout(2000)
            except Exception as e:
                print(f"[WARN] {platform} WEEKLY 클릭 실패: {e}")

            for pg in range(1, max_pages + 1):
                if pg > 1:
                    clicked = False
                    for sel in [
                        f"a:text-is('{pg}')",
                        f"button:text-is('{pg}')",
                        f"li:text-is('{pg}')",
                        f"span:text-is('{pg}')",
                    ]:
                        loc = page.locator(sel).last
                        if loc.count() > 0:
                            try:
                                loc.click(force=True, timeout=3000)
                                page.wait_for_timeout(1400)
                                clicked = True
                                break
                            except Exception:
                                pass
                    if not clicked:
                        break
                body_txt = page.inner_text("body")
                parse_dom_text(body_txt)
                time.sleep(0.4)

            browser.close()
    except Exception as e:
        print(f"[WARN] 케이팝레이더({platform}) 수집 실패 (기존 값 유지): {e}")

    print(f"[INFO] 케이팝레이더({platform}) 수집 완료: {len(data)}개 아티스트 키")
    return data

    base_url = f"https://www.kpop-radar.com/{platform}?type=1&date=2&gender=1"
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            page.goto(base_url, wait_until="networkidle", timeout=30000)
            for pg in range(1, max_pages + 1):
                if pg > 1:
                    btn = page.locator(f"a:text-is('{pg}'), button:text-is('{pg}')").first
                    if btn.count() == 0:
                        break
                    btn.click()
                    page.wait_for_timeout(1200)
                rows = page.locator(".board_list tr, .rank_list li, table tbody tr").all()
                for row in rows:
                    lines = [ln.strip() for ln in row.inner_text().splitlines() if ln.strip()]
                    if len(lines) >= 3:
                        m_num = re.search(r"([+-]?[\d,]+)", lines[2])
                        if m_num:
                            key = norm_text(lines[1])
                            if key and key not in data:
                                data[key] = int(m_num.group(1).replace(",", ""))
                time.sleep(0.8)
            browser.close()
    except Exception as e:
        print(f"[WARN] 케이팝레이더({platform}) 수집 실패 (기존 값 유지): {e}")
    return data


def days_since(date_str: str, ref_date: datetime.date) -> int:
    try:
        d = datetime.date.fromisoformat(str(date_str)[:10])
        return max(0, (ref_date - d).days)
    except Exception:
        return 0


def apply_artist_edits(ws, edits: list[dict]) -> list[dict]:
    """대시보드 행 수정(소속사·한영 공식명·기준곡·초동 등)을 마스터 엑셀에 영구 반영."""
    if not edits:
        return []
    row_by_key: dict[tuple[str, str], int] = {}
    row_by_alias: dict[str, int] = {}
    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 3).value
        if not a:
            continue
        cat = str(ws.cell(r, 1).value or "").strip()
        row_by_key[(cat, str(a).strip())] = r
        for k in alias_keys(str(a), str(ws.cell(r, 27).value or ""), str(ws.cell(r, 28).value or "")):
            row_by_alias.setdefault(k, r)

    for ed in edits:
        if ed.get("applied"):
            continue
        orig_artist = str(ed.get("orig_artist") or ed.get("artist") or "").strip()
        cat = str(ed.get("category") or "").strip()
        r = row_by_key.get((cat, orig_artist))
        if r is None:
            r = row_by_alias.get(norm_text(orig_artist))
        if r is None:
            continue
        if ed.get("artist_ko") is not None:
            ws.cell(r, 27, str(ed["artist_ko"]).strip())
        if ed.get("artist_en") is not None:
            ws.cell(r, 28, str(ed["artist_en"]).strip())
        if ed.get("agency") is not None:
            ws.cell(r, 4, str(ed["agency"]).strip())
        if ed.get("melon_song") is not None:
            song = str(ed["melon_song"]).strip()
            ws.cell(r, 6, song)
            ws.cell(r, 7, song)
            ws.cell(r, 8, song)
        if ed.get("melon_rank") is not None:
            ws.cell(r, 11, int(ed["melon_rank"]) if str(ed["melon_rank"]).strip() != "" else None)
        if ed.get("album_sales") is not None:
            ws.cell(r, 12, int(ed["album_sales"]) if str(ed["album_sales"]).strip() != "" else None)
        if ed.get("mv_views") is not None:
            ws.cell(r, 13, int(ed["mv_views"]) if str(ed["mv_views"]).strip() != "" else None)
        if ed.get("spotify_growth") is not None:
            ws.cell(r, 14, int(ed["spotify_growth"]) if str(ed["spotify_growth"]).strip() != "" else None)
        if ed.get("tiktok_growth") is not None:
            ws.cell(r, 15, int(ed["tiktok_growth"]) if str(ed["tiktok_growth"]).strip() != "" else None)
        if ed.get("twitter_growth") is not None:
            ws.cell(r, 16, int(ed["twitter_growth"]) if str(ed["twitter_growth"]).strip() != "" else None)
        ed["applied"] = True
    return []


def apply_ended_artists(wb, ended_requests: list[dict]) -> None:
    """data/ended_artists.json 의 신규 활동 종료 아티스트를 활동종료_아카이브 시트로 이동."""
    ws = wb["현역_통합마스터"]
    artist_edits = load_json_list(EDITS_PATH)
    artist_edits = apply_artist_edits(ws, artist_edits)
    ws_end = wb["활동종료_아카이브"]
    ended_keys = {norm_text(e.get("artist")) for e in ended_requests if e.get("ended", True)}
    if not ended_keys:
        return
    rows_to_delete = []
    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 3).value
        if not a:
            continue
        aliases = alias_keys(str(a), str(ws.cell(r, 27).value or ""), str(ws.cell(r, 28).value or ""))
        if any(k in ended_keys for k in aliases):
            new_r = ws_end.max_row + 1
            ws_end.cell(new_r, 1, ws.cell(r, 1).value)
            ws_end.cell(new_r, 2, ws.cell(r, 3).value)
            ws_end.cell(new_r, 3, ws.cell(r, 4).value)
            ws_end.cell(new_r, 4, ws.cell(r, 5).value)
            ws_end.cell(new_r, 5, ws.cell(r, 6).value)
            ws_end.cell(new_r, 6, ws.cell(r, 11).value)
            ws_end.cell(new_r, 7, ws.cell(r, 12).value)
            ws_end.cell(new_r, 8, ws.cell(r, 13).value)
            ws_end.cell(new_r, 9, "활동종료")
            rows_to_delete.append(r)
    for r in reversed(rows_to_delete):
        ws.delete_rows(r, 1)


def process_comebacks_and_reverse_runs(
    ws, comebacks: list[dict], reverse_runs: list[dict], melon_map: dict, by_song: dict, api_key: str, daily_melon_only: bool, ref_date: datetime.date
) -> set[str]:
    row_by_alias: dict[str, int] = {}
    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 3).value
        if not a:
            continue
        for k in alias_keys(str(a), str(ws.cell(r, 27).value or ""), str(ws.cell(r, 28).value or "")):
            row_by_alias.setdefault(k, r)

    frozen_artists: set[str] = set()
    active_cbs = [cb for cb in comebacks if cb.get("status", "active") in ("active", "ready_to_finalize")]

    if not daily_melon_only and api_key and active_cbs:
        with httpx.Client(timeout=20.0) as client:
            for cb in active_cbs:
                if not cb.get("mv_yt_id"):
                    given = extract_youtube_id(str(cb.get("youtube_url") or ""))
                    if given:
                        cb["mv_yt_id"] = given
                    else:
                        search_artist = cb.get("artist_en") or cb.get("artist") or ""
                        found = search_youtube_mv_id(search_artist, cb.get("song", ""), api_key, client)
                        if found:
                            cb["mv_yt_id"] = found
        cb_yt_ids = [cb["mv_yt_id"] for cb in active_cbs if cb.get("mv_yt_id")]
        if cb_yt_ids:
            yt_views = fetch_youtube_views(cb_yt_ids, api_key)
            for cb in active_cbs:
                vid = cb.get("mv_yt_id")
                if vid and vid in yt_views:
                    cb["mv_views"] = yt_views[vid]

    for cb in active_cbs:
        artist = str(cb.get("artist") or "").strip()
        song = str(cb.get("song") or "").strip()
        category = str(cb.get("category") or "보이그룹").strip()
        if not artist or not song:
            continue
        aliases = alias_keys(artist, cb.get("artist_ko", ""), cb.get("artist_en", ""))
        if melon_map:
            cur_rank = lookup_melon_rank(aliases, song, melon_map, by_song)
            cb["latest_melon_rank"] = cur_rank
            if cur_rank is not None:
                prev_best = cb.get("best_melon_rank")
                if prev_best is None or cur_rank < prev_best:
                    cb["best_melon_rank"] = cur_rank

        elapsed = days_since(cb.get("release_date") or ref_date.isoformat(), ref_date)
        cb["elapsed_days"] = elapsed
        should_finalize = (cb.get("status") == "ready_to_finalize") or (elapsed >= 21)

        if should_finalize and not daily_melon_only:
            target_row = next((row_by_alias[k] for k in aliases if k in row_by_alias), None)
            if target_row is None:
                target_row = ws.max_row + 1
                gender = "여" if (category.startswith("걸") or category.startswith("여")) else "남"
                ws.cell(target_row, 1, category)
                ws.cell(target_row, 2, gender)
                ws.cell(target_row, 3, artist)
                ws.cell(target_row, 4, str(cb.get("agency") or "").strip())
                ws.cell(target_row, 5, ref_date.year)
                ws.cell(target_row, 27, cb.get("artist_ko") or artist)
                ws.cell(target_row, 28, cb.get("artist_en") or "")
                for k in aliases:
                    row_by_alias[k] = target_row

            ws.cell(target_row, 6, song)
            ws.cell(target_row, 7, song)
            ws.cell(target_row, 8, song)
            if cb.get("mv_yt_id"):
                ws.cell(target_row, 9, cb["mv_yt_id"])
            ws.cell(target_row, 10, "3주차(고정)")
            ws.cell(target_row, 11, cb.get("best_melon_rank"))
            if cb.get("album_sales") is not None:
                ws.cell(target_row, 12, int(cb["album_sales"]))
            if cb.get("mv_views") is not None:
                ws.cell(target_row, 13, int(cb["mv_views"]))
            cb["status"] = "finalized"
            cb["finalized_at"] = now_kst_str()
        else:
            for k in aliases:
                frozen_artists.add(k)

    if melon_map:
        for rr in reverse_runs:
            if not rr.get("active", True):
                continue
            artist = str(rr.get("artist") or "").strip()
            song = str(rr.get("song") or "").strip()
            if not artist or not song:
                continue
            aliases = alias_keys(artist, rr.get("artist_ko", ""), rr.get("artist_en", ""))
            cur_rank = lookup_melon_rank(aliases, song, melon_map, by_song)
            rr["latest_melon_rank"] = cur_rank
            if cur_rank is not None:
                prev_best = rr.get("best_melon_rank")
                if prev_best is None or cur_rank < prev_best:
                    rr["best_melon_rank"] = cur_rank
            target_row = next((row_by_alias[k] for k in aliases if k in row_by_alias), None)
            if target_row is not None and rr.get("best_melon_rank") is not None:
                ws.cell(target_row, 6, song)
                ws.cell(target_row, 11, rr["best_melon_rank"])

    return frozen_artists


def compute_rankings(rows: list[dict], cfg: dict) -> list[dict]:
    pts, th, w = cfg["grade_points"], cfg["thresholds"], cfg["weights"]
    for rec in rows:
        g = rec["gender"]
        gm, sm = grade_and_score_lower_is_better(rec["melon_rank"], th["melon_rank_max"], pts)
        ga, sa = grade_and_score_higher_is_better(rec["album_sales"], th["album_sales_min"][g], pts)
        gv, sv = grade_and_score_higher_is_better(rec["mv_views"], th["mv_views_min"][g], pts)
        gs, ss = grade_and_score_higher_is_better(rec["spotify_growth"], th["spotify_weekly_growth_min"], pts)
        gk, sk = grade_and_score_higher_is_better(rec["tiktok_growth"], th["tiktok_weekly_growth_min"], pts)
        gt, st = grade_and_score_higher_is_better(rec["twitter_growth"], th["twitter_weekly_growth_min"], pts)
        rec["grades"] = {"melon": gm, "album": ga, "mv": gv, "spotify": gs, "tiktok": gk, "twitter": gt}
        rec["scores"] = {"melon": sm, "album": sa, "mv": sv, "spotify": ss, "tiktok": sk, "twitter": st}
        rec["total_score"] = round(sm*w["melon"] + sa*w["album"] + sv*w["mv"] + ss*w["spotify"] + sk*w["tiktok"] + st*w["twitter"], 2)
        rec["core4_avg"] = round((sm + sa + sv + ss) / 4.0, 2)

    by_cat: dict[str, list[dict]] = {}
    for rec in rows:
        by_cat.setdefault(rec["category"], []).append(rec)

    ranked_all: list[dict] = []
    for cat in ["보이그룹", "걸그룹", "남자솔로", "여자솔로"]:
        group = by_cat.get(cat, [])
        group.sort(key=lambda r: (-r["total_score"], -r["core4_avg"], r["artist_ko"] or r["artist"]))
        prev_key, current_rank = None, 0
        for idx, rec in enumerate(group, start=1):
            key = (rec["total_score"], rec["core4_avg"])
            if key != prev_key:
                current_rank, prev_key = idx, key
            rec["rank"] = current_rank
            ranked_all.append(rec)
    return ranked_all


def read_ended_archive(wb) -> list[dict]:
    if "활동종료_아카이브" not in wb.sheetnames:
        return []
    ws_end = wb["활동종료_아카이브"]
    out = []
    for r in range(2, ws_end.max_row + 1):
        a = ws_end.cell(r, 2).value
        if not a:
            continue
        out.append({
            "category": str(ws_end.cell(r, 1).value or "").strip(),
            "artist": str(a).strip(),
            "agency": str(ws_end.cell(r, 3).value or "").strip(),
            "debut": ws_end.cell(r, 4).value,
            "last_song": str(ws_end.cell(r, 5).value or "").strip(),
        })
    return out


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--skip-youtube", action="store_true")
    parser.add_argument("--skip-melon", action="store_true")
    parser.add_argument("--skip-radar", action="store_true")
    parser.add_argument("--daily-melon-only", action="store_true")
    args = parser.parse_args()

    cfg = load_config()
    wb = openpyxl.load_workbook(MASTER_PATH, data_only=False)
    ended_requests = load_json_list(ENDED_PATH)
    apply_ended_artists(wb, ended_requests)

    ws = wb["현역_통합마스터"]
    artist_edits = apply_artist_edits(ws, load_json_list(EDITS_PATH))
    comebacks = load_json_list(COMEBACKS_PATH)
    reverse_runs = load_json_list(REVERSE_PATH)

    melon_map, by_song = ({}, {})
    if not args.skip_melon:
        melon_map, by_song = fetch_guysome_melon_top1000()

    api_key = "" if args.skip_youtube else os.environ.get("YOUTUBE_API_KEY", "").strip()
    frozen_artists = process_comebacks_and_reverse_runs(
        ws, comebacks, reverse_runs, melon_map, by_song, api_key, args.daily_melon_only, today_kst()
    )

    records = []
    for r in range(3, ws.max_row + 1):
        artist = ws.cell(r, 3).value
        if not artist:
            continue
        rec = {
            "row_idx": r,
            "category": str(ws.cell(r, 1).value or "").strip(),
            "gender": str(ws.cell(r, 2).value or "").strip(),
            "artist": str(artist).strip(),
            "artist_ko": str(ws.cell(r, 27).value or "").strip(),
            "artist_en": str(ws.cell(r, 28).value or "").strip(),
            "agency": str(ws.cell(r, 4).value or "").strip(),
            "debut": ws.cell(r, 5).value,
            "melon_song": str(ws.cell(r, 6).value or "").strip(),
            "album_song": str(ws.cell(r, 7).value or "").strip(),
            "mv_song": str(ws.cell(r, 8).value or "").strip(),
            "mv_yt_id": str(ws.cell(r, 9).value or "").strip(),
            "mv_week": str(ws.cell(r, 10).value or "").strip(),
            "melon_rank": ws.cell(r, 11).value if isinstance(ws.cell(r, 11).value, (int, float)) else None,
            "album_sales": ws.cell(r, 12).value if isinstance(ws.cell(r, 12).value, (int, float)) else None,
            "mv_views": ws.cell(r, 13).value if isinstance(ws.cell(r, 13).value, (int, float)) else None,
            "spotify_growth": ws.cell(r, 14).value if isinstance(ws.cell(r, 14).value, (int, float)) else None,
            "tiktok_growth": ws.cell(r, 15).value if isinstance(ws.cell(r, 15).value, (int, float)) else None,
            "twitter_growth": ws.cell(r, 16).value if isinstance(ws.cell(r, 16).value, (int, float)) else None,
            "spotify_monthly_ref": ws.cell(r, 17).value if isinstance(ws.cell(r, 17).value, (int, float)) else None,
        }
        records.append(rec)

    if not args.daily_melon_only:
        if api_key:
            yt_targets = [
                rec["mv_yt_id"]
                for rec in records
                if rec["mv_yt_id"] and "고정" not in rec["mv_week"]
                and not any(k in frozen_artists for k in alias_keys(rec["artist"], rec["artist_ko"], rec["artist_en"]))
            ]
            yt_map = fetch_youtube_views(yt_targets, api_key)
            for rec in records:
                if rec["mv_yt_id"] in yt_map and not any(k in frozen_artists for k in alias_keys(rec["artist"], rec["artist_ko"], rec["artist_en"])):
                    rec["mv_views"] = yt_map[rec["mv_yt_id"]]
                    ws.cell(rec["row_idx"], 13, rec["mv_views"])

        if not args.skip_radar:
            sp_map = fetch_kpop_radar_weekly("spotify", 29)
            tt_map = fetch_kpop_radar_weekly("tiktok", 10)
            tw_map = fetch_kpop_radar_weekly("twitter", 17)
            for rec in records:
                aliases = alias_keys(rec["artist"], rec["artist_ko"], rec["artist_en"])
                if any(k in frozen_artists for k in aliases):
                    continue
                for k in aliases:
                    if k in sp_map:
                        rec["spotify_growth"] = sp_map[k]
                        ws.cell(rec["row_idx"], 14, rec["spotify_growth"])
                        break
                for k in aliases:
                    if k in tt_map:
                        rec["tiktok_growth"] = tt_map[k]
                        ws.cell(rec["row_idx"], 15, rec["tiktok_growth"])
                        break
                for k in aliases:
                    if k in tw_map:
                        rec["twitter_growth"] = tw_map[k]
                        ws.cell(rec["row_idx"], 16, rec["twitter_growth"])
                        break

    wb.save(MASTER_PATH)
    COMEBACKS_PATH.write_text(json.dumps(comebacks, ensure_ascii=False, indent=2), encoding="utf-8")
    REVERSE_PATH.write_text(json.dumps(reverse_runs, ensure_ascii=False, indent=2), encoding="utf-8")
    EDITS_PATH.write_text(json.dumps(artist_edits, ensure_ascii=False, indent=2), encoding="utf-8")
    EDITS_PATH.write_text(json.dumps(artist_edits, ensure_ascii=False, indent=2), encoding="utf-8")

    # 직전 docs/ranking.json에서 이전 순위 로드 (주간 순위 변동 계산용)
    prev_rank_map: dict[tuple[str, str], int] = {}
    if OUT_JSON.exists():
        try:
            old_data = json.loads(OUT_JSON.read_text(encoding="utf-8"))
            for oa in old_data.get("artists", []):
                if oa.get("rank") is not None:
                    prev_rank_map[(str(oa.get("category") or ""), str(oa.get("artist") or ""))] = int(oa["rank"])
        except Exception:
            pass

    ranked = compute_rankings(records, cfg)
    for rec in ranked:
        pr = prev_rank_map.get((rec["category"], rec["artist"]))
        rec["prev_rank"] = pr
        rec["rank_diff"] = (pr - rec["rank"]) if pr is not None else None

    ended_archive = read_ended_archive(wb)
    payload = {
        "updated_at": now_kst_str(),
        "total_active": len(ranked),
        "weights": cfg["weights"],
        "artists": [{k: v for k, v in rec.items() if k != "row_idx"} for rec in ranked],
        "comebacks": comebacks,
        "reverse_runs": reverse_runs,
        "ended_artists": ended_archive,
    }
    OUT_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Updated {OUT_JSON} ({len(ranked)} active, {len(ended_archive)} ended)")


if __name__ == "__main__":
    main()
