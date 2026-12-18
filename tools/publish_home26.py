"""
고향 송년회 대시보드 (home26) 업로드 스크립트

works 폴더에서 실행:
    python tools/publish_home26.py "C:/Users/김동훈/Desktop/guide/고향 송년회 v8.pptx" --push
    python tools/publish_home26.py --push            # 두 번째부터 (PPT 경로 기억)
    python tools/publish_home26.py --no-ppt --push   # PPT 안 읽고 home26 폴더만 푸시 (녹음 파일 추가했을 때 등)

하는 일
  1) PPT 의 숫자퀴즈 장표(제목 "숫자퀴즈 Qn" / "숫자퀴즈 Qn 정답")를 읽어 home26/numquiz.json 생성
  2) 숫자퀴즈 문제 장표의 그림 → home26/numqN.png
  3) 음원·녹음 파일 빠진 거 있는지 확인
  4) git add / commit / push (--push 일 때)
"""
import argparse
import io
import json
import re
import subprocess
import sys
import time
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

TOOLS = Path(__file__).resolve().parent
REPO = TOOLS.parent                 # works/
FOLDER = "home26"
OUT = REPO / FOLDER
MEMO = TOOLS / ".home26_ppt_path.txt"
TITLE_RE = re.compile(r"숫자퀴즈\s*Q\s*(\d+)\s*(정답)?")

MUSIC = [f"track{t}.mp3" for t in range(1, 6)] + [f"track{t}-{i}.mp3" for t in range(1, 6) for i in range(1, 4)]
RECORDINGS = [f"memory_r{i}.mp3" for i in range(1, 4)]


# ---------------------------------------------------------------- PPT → 퀴즈
def read_ppt(path):
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError:
        sys.exit("python-pptx 가 필요해요 →  pip install python-pptx pillow")
    from PIL import Image

    def iter_shapes(shapes):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from iter_shapes(sh.shapes)
            else:
                yield sh

    def text_of(sh):
        if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
            return ""
        return "\n".join(p.text for p in sh.text_frame.paragraphs).strip()

    def to_number(s):
        m = re.search(r"-?\d+(?:\.\d+)?", s.replace(",", "").replace("+", ""))
        if not m:
            return None
        v = float(m.group())
        return int(v) if v.is_integer() else v

    def picture_png(sh):
        img = Image.open(io.BytesIO(sh.image.blob))
        img.load()
        w, h = img.size
        l, t, r, b = (getattr(sh, k, 0) or 0 for k in ("crop_left", "crop_top", "crop_right", "crop_bottom"))
        if any((l, t, r, b)):
            img = img.crop((int(w * l), int(h * t), int(w * (1 - r)), int(h * (1 - b))))
        if img.mode not in ("RGB", "RGBA"):
            img = img.convert("RGBA")
        buf = io.BytesIO()
        img.save(buf, "PNG")
        return buf.getvalue()

    prs = Presentation(path)
    qs, ans, pics = {}, {}, {}
    for idx, slide in enumerate(prs.slides, 1):
        named, pictures = {}, []
        for sh in iter_shapes(slide.shapes):
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures.append(sh)
            elif sh.name:
                named.setdefault(sh.name, text_of(sh))
        m = TITLE_RE.search(named.get("title", ""))
        if not m:
            continue
        n = int(m.group(1))
        if m.group(2):
            a = to_number(named.get("answer", ""))
            if a is None:
                print(f"⚠️  {idx}번 장표 (Q{n} 정답): 정답 숫자를 못 읽었어요")
            ans[n] = {"a": a, "note": named.get("note", "")}
        else:
            tol_txt = named.get("tol", "")
            tol = to_number(tol_txt)
            qs[n] = {
                "field": named.get("field", ""),
                "q": named.get("question", ""),
                "unit": named.get("unit", ""),
                "tol": 0 if ("정확" in tol_txt or tol is None) else abs(tol),
                "star": bool(named.get("star", "").strip()),
            }
            if not qs[n]["q"]:
                print(f"⚠️  {idx}번 장표 (Q{n}): 문제 글자를 못 읽었어요 (상자 이름 'question' 확인)")
            if pictures:
                pics[n] = picture_png(pictures[0])

    quiz = []
    for n in sorted(qs):
        if n not in ans or ans[n]["a"] is None:
            print(f"⚠️  Q{n}: 정답 장표가 없거나 정답이 비어 있어서 빼요")
            continue
        item = {"n": n, **qs[n], **ans[n]}
        if n in pics:
            item["sticker"] = f"numq{n}.png"
        quiz.append(item)
    return quiz, pics


def write_quiz(quiz, pics):
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "numquiz.json").write_text(json.dumps(quiz, ensure_ascii=False, indent=1), encoding="utf-8")
    keep = {f"numq{n}.png" for n in pics}
    for n, data in pics.items():
        (OUT / f"numq{n}.png").write_bytes(data)
    for old in OUT.glob("numq*.png"):
        if old.name not in keep:
            old.unlink()
            print(f"🗑  {old.name} 삭제 (PPT 에서 빠짐)")
    print(f"📄 숫자퀴즈 {len(quiz)}문제 · 짤 {len(pics)}장 · ★ {sum(q['star'] for q in quiz)}개")


# ---------------------------------------------------------------- 점검
def check_files():
    miss = [f for f in MUSIC if not (OUT / f).exists()]
    if miss:
        print("⚠️  음원이 없어요: " + ", ".join(miss))
    else:
        print("🎵 노래 믹스 음원 20개 OK")
    rec = [f for f in RECORDINGS if (OUT / f).exists()]
    print(f"🎙  그림 암기 녹음 {len(rec)}/3 ({', '.join(rec) or '아직 없음'})")
    if not (OUT / "index.html").exists():
        print("⚠️  home26/index.html (대시보드) 가 없어요")


# ---------------------------------------------------------------- git
def git(*args):
    return subprocess.run(["git", "-C", str(REPO), *args], capture_output=True, text=True, encoding="utf-8")


def push():
    try:
        inside = git("rev-parse", "--is-inside-work-tree")
    except FileNotFoundError:
        sys.exit("git 이 설치 안 돼 있거나 PATH 에 없어요. git 설치 후 VS Code 를 다시 켜주세요")
    if inside.returncode != 0 or inside.stdout.strip() != "true":
        sys.exit(f"이 폴더는 GitHub 저장소가 아니에요: {REPO}\n"
                 "git clone https://github.com/ehdzns/works.git 로 받은 폴더 안에서 실행해야 푸시돼요")
    git("add", "-A", FOLDER, "tools/publish_home26.py")
    if not git("status", "--porcelain", FOLDER).stdout.strip():
        print("올릴 것도 없어요 (이미 최신)")
        return
    c = git("commit", "-m", f"home26 update {time.strftime('%m/%d %H:%M')}")
    if c.returncode != 0:
        sys.exit("git commit 실패:\n" + (c.stderr or c.stdout))
    p = git("push")
    if p.returncode != 0:
        sys.exit("git push 실패. VS Code 소스 제어에서 Pull 후 다시 실행\n" + p.stderr)
    print("✅ 푸시 완료 (온라인 대시보드는 1~2분 뒤 새로고침)")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", nargs="?", help="고향 송년회 PPT 경로 (생략하면 지난번 경로)")
    ap.add_argument("--push", action="store_true", help="GitHub 에 커밋 + 푸시")
    ap.add_argument("--no-ppt", action="store_true", help="PPT 는 안 읽고 폴더만 점검/푸시")
    args = ap.parse_args()

    if not args.no_ppt:
        path = args.pptx or (MEMO.read_text(encoding="utf-8").strip() if MEMO.exists() else "")
        if not path:
            sys.exit('처음엔 PPT 경로를 같이 넣어주세요:  python tools/publish_home26.py "C:/.../고향 송년회 v8.pptx" --push')
        path = Path(path.strip('"'))
        if not path.exists():
            sys.exit(f"PPT 를 못 찾았어요: {path}")
        MEMO.write_text(str(path), encoding="utf-8")
        quiz, pics = read_ppt(path)
        if not quiz:
            sys.exit("숫자퀴즈 문제를 하나도 못 읽었어요. 장표 제목이 '숫자퀴즈 Q1' 형식인지 확인")
        write_quiz(quiz, pics)

    check_files()
    if args.push:
        push()
    else:
        print("(푸시는 안 했어요. 올리려면 --push)")


if __name__ == "__main__":
    main()
