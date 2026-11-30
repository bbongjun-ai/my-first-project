# -*- coding: utf-8 -*-
"""유튜브 자막을 내려받아 타임스탬프 붙은 텍스트로 변환한다. (Windows·Linux 공용)
사용법: python .claude/skills/yt-learn/fetch_transcript.py <youtube_url>
결과: <저장소>/lectures/<영상제목>/transcript.txt
"""
import io, json, os, re, subprocess, sys
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8")

# 저장소 루트 기준으로 lectures 폴더에 저장 (기기/OS 무관)
REPO_ROOT = Path(__file__).resolve().parents[3]
BASE = REPO_ROOT / "lectures"

# 자식 프로세스(yt-dlp)도 UTF-8로 출력하도록 강제 (한글 깨짐 방지)
ENV = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}


def sanitize(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
    return name[:80] if len(name) > 80 else name


def main():
    if len(sys.argv) < 2:
        print("사용법: python .claude/skills/yt-learn/fetch_transcript.py <youtube_url>")
        sys.exit(1)
    url = sys.argv[1]

    r = subprocess.run(
        [sys.executable, "-m", "yt_dlp", "--print", "%(title)s", "--skip-download", url],
        capture_output=True, text=True, encoding="utf-8", errors="replace", env=ENV,
    )
    if r.returncode != 0:
        print("영상 정보를 가져오지 못했습니다. (yt-dlp 미설치면: python -m pip install yt-dlp)\n"
              + (r.stderr or "")[-800:])
        sys.exit(1)
    title = sanitize(r.stdout.strip().splitlines()[-1])
    outdir = BASE / title
    outdir.mkdir(parents=True, exist_ok=True)

    r = subprocess.run(
        [sys.executable, "-m", "yt_dlp", "--write-subs", "--write-auto-subs",
         "--sub-langs", "ko.*,en.*", "--skip-download", "--sub-format", "json3",
         "-o", str(outdir / "subs"), url],
        capture_output=True, text=True, encoding="utf-8", errors="replace", env=ENV,
    )
    subs = sorted(outdir.glob("subs.*.json3"))
    if not subs:
        print("자막을 찾지 못했습니다. (이 영상에 자막이 없을 수 있음)")
        print((r.stderr or "")[-800:])
        sys.exit(1)
    ko = [p for p in subs if ".ko" in p.name]
    sub = ko[0] if ko else subs[0]

    data = json.loads(sub.read_text(encoding="utf-8"))
    lines = []
    for ev in data.get("events", []):
        segs = ev.get("segs")
        if not segs:
            continue
        text = "".join(s.get("utf8", "") for s in segs).replace("\n", " ").strip()
        if not text:
            continue
        t = ev.get("tStartMs", 0) // 1000
        lines.append("[%02d:%02d:%02d] %s" % (t // 3600, t % 3600 // 60, t % 60, text))

    out = outdir / "transcript.txt"
    out.write_text("\n".join(lines), encoding="utf-8")
    for p in subs:
        p.unlink()

    print(f"제목: {title}")
    print(f"자막언어: {sub.name}")
    print(f"저장: {out}")
    print(f"분량: {len(lines)}줄, {sum(len(l) for l in lines)}자")


if __name__ == "__main__":
    main()
