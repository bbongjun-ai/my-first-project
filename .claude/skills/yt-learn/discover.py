# -*- coding: utf-8 -*-
"""인기 AI·바이브코딩 유튜브 강의를 검색해 조회수순으로 정리한다. (Windows·Linux 공용)
사용법:
    python .claude/skills/yt-learn/discover.py                  # 기본 주제 상위 15
    python .claude/skills/yt-learn/discover.py --n 20 --min-views 100000
    python .claude/skills/yt-learn/discover.py "cursor AI" "AI agent"
결과: 표 출력 + <저장소>/lectures/_discover/candidates.md·.json 저장.
"""
import io, json, os, subprocess, sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8")
ENV = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}

REPO_ROOT = Path(__file__).resolve().parents[3]
BASE = REPO_ROOT / "lectures" / "_discover"
DEFAULT_QUERIES = [
    "바이브코딩", "vibe coding", "AI 코딩 강의", "클로드 코드",
    "cursor AI coding", "AI agent 개발", "코딩 자동화 AI",
]


def parse_args(argv):
    n, min_views, queries = 15, 30000, []
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--n":
            n = int(argv[i + 1]); i += 2
        elif a == "--min-views":
            min_views = int(argv[i + 1]); i += 2
        else:
            queries.append(a); i += 1
    return n, min_views, (queries or DEFAULT_QUERIES)


def search(query, n):
    r = subprocess.run(
        [sys.executable, "-m", "yt_dlp", f"ytsearch{n}:{query}",
         "--flat-playlist", "--dump-json"],
        capture_output=True, text=True, encoding="utf-8", errors="replace", env=ENV,
    )
    out = []
    for line in r.stdout.splitlines():
        try:
            d = json.loads(line)
        except Exception:
            continue
        if not d.get("id"):
            continue
        out.append({
            "id": d["id"], "title": d.get("title") or "",
            "channel": d.get("channel") or d.get("uploader") or "",
            "views": d.get("view_count") or 0, "duration": d.get("duration") or 0,
            "url": f"https://youtu.be/{d['id']}",
        })
    return out


def fmt_dur(s):
    s = int(s or 0)
    h, m = s // 3600, s % 3600 // 60
    return f"{h}:{m:02d}:{s%60:02d}" if h else f"{m}:{s%60:02d}"


def main():
    n, min_views, queries = parse_args(sys.argv[1:])
    seen, rows = {}, []
    for q in queries:
        for v in search(q, n):
            if v["id"] not in seen:
                seen[v["id"]] = v
                rows.append(v)
    rows = [r for r in rows if r["views"] >= min_views and r["duration"] >= 180]
    rows.sort(key=lambda r: r["views"], reverse=True)

    BASE.mkdir(parents=True, exist_ok=True)
    (BASE / "candidates.json").write_text(
        json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")

    md = ["# AI·바이브코딩 인기 강의 후보 (조회수순)", "",
          f"검색어: {', '.join(queries)}  |  조회수 {min_views:,}+ · 3분+ · 중복제거",
          "", "| # | 조회수 | 길이 | 제목 | 채널 | 링크 |",
          "|---|---|---|---|---|---|"]
    for i, r in enumerate(rows, 1):
        md.append(f"| {i} | {r['views']:,} | {fmt_dur(r['duration'])} | "
                  f"{r['title'].replace('|', '/')} | {r['channel']} | {r['url']} |")
    (BASE / "candidates.md").write_text("\n".join(md), encoding="utf-8")

    print(f"후보 {len(rows)}개 (조회수순). 저장: {BASE / 'candidates.md'}\n")
    for i, r in enumerate(rows[:20], 1):
        print(f"{i:2d}. [{r['views']:>9,}회 · {fmt_dur(r['duration']):>7}] "
              f"{r['title'][:45]}  — {r['channel']}")
        print(f"    {r['url']}")


if __name__ == "__main__":
    main()
