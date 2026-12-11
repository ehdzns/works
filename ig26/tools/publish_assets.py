"""
송년회 PPT → 대시보드 사진 자동 추출 + (선택) GitHub 업로드

사용법 (저장소 폴더에서, 이 파일은 tools/ 안에 둠)
  python tools/publish_assets.py "C:\\Users\\김동훈\\Desktop\\guide\\송년회_dashboard\\2026 IG 송년회.pptx"
  python tools/publish_assets.py "...\\2026 IG 송년회.pptx" --push      ← 추출 + 커밋 + 푸시까지

  PPT 경로를 한 번 넣으면 기억해 둬서, 다음부터는
  python tools/publish_assets.py --push   만 쳐도 됨

무엇을 하나
  - 장표 제목을 보고 사진 이름을 정함 (대시보드가 읽는 이름 그대로)
      사진 맞추기 EASY n        → easyN
      사진 맞추기 HARD n        → hardN          (합성 사진)
      사진 맞추기 HARD n 정답   → hardN_orig     (오른쪽 원본 사진)
      퀴즈 Qn                   → qN             (여러 장이면 qN_1, qN_2 …)
      퀴즈 Qn 정답              → qN_ans         (여러 장이면 qN_ans_1, qN_ans_2 … 왼→오, 위→아래)
  - PPT 에서 자른(크롭) 그대로 잘라서 저장, 긴 변 1920px 이하로 줄임
  - '사진 넣기' 자리표시 그림, 로고, 작은 아이콘은 건너뜀
  - ig26/assets.json 의 사진 목록·버전을 갱신 (음원 등 다른 항목은 그대로 둠)
  - 내용이 안 바뀐 파일은 다시 쓰지 않음 → 커밋이 깔끔함
  - PPT 에서 사라진 사진(easy/hard/q 이름)은 ig26 와 assets.json 에서도 지움

필요한 것: Python 3, Pillow  (없으면: pip install pillow)
"""
import argparse, datetime, hashlib, io, json, os, re, subprocess, sys, zipfile
import xml.etree.ElementTree as ET

try:
    from PIL import Image
except ImportError:
    sys.exit('Pillow 가 필요해요 →  pip install pillow')

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
LAST = os.path.join(REPO, '.git', 'publish_assets_last') if os.path.isdir(os.path.join(REPO, '.git')) else os.path.join(HERE, '.last_pptx')  # 커밋 안 되는 곳에 기억

NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
R_ID = '{%s}id' % NS['r']
R_EMBED = '{%s}embed' % NS['r']
PLACEHOLDER_SHA1 = {  # 템플릿의 '사진 넣기' 자리표시 그림
    'e7db1088d696e729782363a85cb472463170e659',
    '13f0992c03ae15af84d121a0caa7c01afafa96c9',
    '236e415d33587b601edcdb30b02642a0d07d353a',
}
MANAGED = re.compile(r'^(easy\d+|hard\d+(_orig)?|q\d+(_\d+)?(_ans(_\d+)?)?)$')
MAX_SIDE = 1920
MIN_W_PX = 150  # 이보다 작게 놓인 그림(로고·아이콘)은 무시


def rels(z, path):
    d, b = os.path.split(path)
    rp = d + '/_rels/' + b + '.rels'
    out = {}
    if rp in z.namelist():
        for r in ET.fromstring(z.read(rp)):
            out[r.get('Id')] = os.path.normpath(os.path.join(d, r.get('Target'))).replace('\\', '/')
    return out


def slide_paths(z):
    pres = ET.fromstring(z.read('ppt/presentation.xml'))
    rm = rels(z, 'ppt/presentation.xml')
    return [rm[s.get(R_ID)] for s in pres.find('p:sldIdLst', NS)]


def slide_title(x):
    return ' '.join(t.text or '' for t in x.iter('{%s}t' % NS['a']))


def pictures(z, path):
    """장표의 그림들: (x, y, 화면폭px, 미디어 경로, 크롭)"""
    x = ET.fromstring(z.read(path)); rm = rels(z, path); out = []
    for pic in x.iter('{%s}pic' % NS['p']):
        blip = pic.find('.//a:blip', NS)
        if blip is None or blip.get(R_EMBED) not in rm: continue
        off, ext = pic.find('.//a:xfrm/a:off', NS), pic.find('.//a:xfrm/a:ext', NS)
        if off is None or ext is None: continue
        src = pic.find('.//a:srcRect', NS)
        crop = {k: int(src.get(k, 0)) / 100000 for k in 'lrtb'} if src is not None else {}
        out.append((int(off.get('x')), int(off.get('y')), int(ext.get('cx')) / 9525, rm[blip.get(R_EMBED)], crop))
    return x, out


def name_slide(title):
    t = re.sub(r'\s+', ' ', title)
    m = re.search(r'사진 맞추기 (EASY|HARD) (\d+)( 정답)?', t)
    if m: return ('photo', m.group(1).lower(), int(m.group(2)), bool(m.group(3)))
    m = re.search(r'퀴즈 Q ?(\d+)( 정답)?', t)
    if m: return ('quiz', None, int(m.group(1)), bool(m.group(2)))
    return None


def render(data, crop):
    im = Image.open(io.BytesIO(data))
    fmt = (im.format or 'PNG').upper()
    if crop:
        w, h = im.size
        box = (round(w * max(0, crop.get('l', 0))), round(h * max(0, crop.get('t', 0))),
               round(w * (1 - max(0, crop.get('r', 0)))), round(h * (1 - max(0, crop.get('b', 0)))))
        if box[2] > box[0] and box[3] > box[1]: im = im.crop(box)
    if max(im.size) > MAX_SIDE:
        im.thumbnail((MAX_SIDE, MAX_SIDE), Image.LANCZOS)
    buf = io.BytesIO()
    if fmt in ('JPEG', 'JPG', 'MPO'):
        im.convert('RGB').save(buf, 'JPEG', quality=88); ext = '.jpg'
    else:
        im.save(buf, 'PNG', optimize=True); ext = '.png'
        opaque = im.mode in ('RGB', 'L') or (im.mode in ('RGBA', 'LA') and im.getchannel('A').getextrema()[0] == 255)
        if buf.tell() > 1500000 and opaque:   # 큰 사진이 PNG 로 들어온 경우 JPG 로 가볍게
            buf = io.BytesIO(); im.convert('RGB').save(buf, 'JPEG', quality=88); ext = '.jpg'
    return buf.getvalue(), ext


def extract(pptx):
    z = zipfile.ZipFile(pptx); found = {}; notes = []
    for i, sp in enumerate(slide_paths(z), 1):
        x, pics = pictures(z, sp)
        info = name_slide(slide_title(x))
        if not info: continue
        kind, level, n, ans = info
        real = []
        for (px, py, wpx, media, crop) in pics:
            if wpx < MIN_W_PX: continue
            raw = z.read(media)
            if hashlib.sha1(raw).hexdigest() in PLACEHOLDER_SHA1: continue
            real.append((py // 400000, px, raw, crop))   # 대략 같은 줄이면 왼→오
        real.sort(key=lambda r: (r[0], r[1]))
        if kind == 'photo':
            if level == 'easy':
                if ans or not real: continue
                names = ['easy%d' % n]; real = real[:1]
            else:
                if not ans:
                    if not real: continue
                    names = ['hard%d' % n]; real = real[:1]
                else:
                    if len(real) < 2: continue          # 원본이 아직 자리표시면 건너뜀
                    names = ['hard%d_orig' % n]; real = real[-1:]
        else:
            if not real: continue
            base = 'q%d%s' % (n, '_ans' if ans else '')
            names = [base] if len(real) == 1 else ['%s_%d' % (base, k + 1) for k in range(len(real))]
        for nm, r in zip(names, real):
            found[nm] = render(r[2], r[3])
            notes.append('  %2d장  %-12s %s' % (i, nm, '(크롭)' if r[3] else ''))
    return found, notes


def git(*a):
    return subprocess.run(['git'] + list(a), cwd=REPO, capture_output=True, text=True)


def main():
    ap = argparse.ArgumentParser(description='PPT 사진 → ig26 + assets.json (+ GitHub 푸시)')
    ap.add_argument('pptx', nargs='?', help='PPT 경로 (생략하면 지난번 경로)')
    ap.add_argument('--out', default=os.path.join(REPO, 'ig26'), help='사진 넣을 폴더 (기본: 저장소/ig26)')
    ap.add_argument('--push', action='store_true', help='추출 후 git 커밋 + 푸시')
    ap.add_argument('--dry', action='store_true', help='무엇이 바뀌는지만 보기')
    a = ap.parse_args()

    pptx = a.pptx
    if not pptx and os.path.exists(LAST): pptx = open(LAST, encoding='utf-8').read().strip()
    if not pptx or not os.path.exists(pptx): sys.exit('PPT 파일을 못 찾았어요: %s' % pptx)
    if a.pptx and not a.dry: open(LAST, 'w', encoding='utf-8').write(os.path.abspath(pptx))
    try:
        found, notes = extract(pptx)
    except (zipfile.BadZipFile, PermissionError) as e:
        sys.exit('PPT 를 열 수 없어요 (PowerPoint 에서 저장했는지 확인): %s' % e)

    os.makedirs(a.out, exist_ok=True)
    mpath = os.path.join(a.out, 'assets.json')
    man = json.load(open(mpath, encoding='utf-8')) if os.path.exists(mpath) else {'files': {}}
    files = man.setdefault('files', {})
    changed, added, removed = [], [], []

    for nm, (data, ext) in sorted(found.items()):
        fn = nm + ext; fp = os.path.join(a.out, fn)
        old = files.get(nm)
        if old and old != fn:   # 확장자가 바뀐 경우 옛 파일 정리
            if not a.dry and os.path.exists(os.path.join(a.out, old)): os.remove(os.path.join(a.out, old))
        same = os.path.exists(fp) and open(fp, 'rb').read() == data
        if not same:
            (changed if old else added).append(fn)
            if not a.dry: open(fp, 'wb').write(data)
        files[nm] = fn
    for nm in [k for k in files if MANAGED.match(k) and k not in found]:
        removed.append(files[nm])
        if not a.dry and os.path.exists(os.path.join(a.out, files[nm])): os.remove(os.path.join(a.out, files[nm]))
        del files[nm]

    print('PPT: %s' % pptx)
    print('찾은 사진 %d장' % len(found)); print('\n'.join(notes))
    print('\n새로 추가: %s' % (', '.join(added) or '없음'))
    print('바뀜    : %s' % (', '.join(changed) or '없음'))
    print('삭제    : %s' % (', '.join(removed) or '없음'))
    if not (added or changed or removed):
        print('\n바뀐 사진이 없어요. 끝!'); return
    if a.dry:
        print('\n(--dry 라서 실제로 쓰지는 않았어요)'); return

    man['version'] = datetime.datetime.now().strftime('%Y%m%d%H%M%S')   # 대시보드 캐시 갱신용
    man['files'] = dict(sorted(files.items()))
    json.dump(man, open(mpath, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('assets.json 갱신 (version %s)' % man['version'])

    if not a.push:
        print('\nGitHub 에 올리려면:  python tools/publish_assets.py --push   (또는 VS Code 에서 커밋·푸시)'); return
    if git('rev-parse', '--is-inside-work-tree').returncode != 0:
        sys.exit('여기는 git 저장소가 아니에요: %s' % REPO)
    rel = os.path.relpath(a.out, REPO)
    for step in (['add', '-A', '--', rel],
                 ['commit', '-m', 'PPT 사진 갱신 %s' % man['version']],
                 ['pull', '--rebase', '--autostash'],
                 ['push']):
        r = git(*step)
        if r.returncode != 0:
            sys.exit('git %s 실패:\n%s%s' % (step[0], r.stdout, r.stderr))
    url = git('remote', 'get-url', 'origin').stdout.strip()
    m = re.search(r'github\.com[:/](.+?)(?:\.git)?$', url)
    br = git('rev-parse', '--abbrev-ref', 'HEAD').stdout.strip() or 'main'
    print('\n✅ 푸시 완료')
    if m: print('ASSET_BASE: https://raw.githubusercontent.com/%s/%s/%s' % (m.group(1), br, rel.replace(os.sep, '/')))
    print('(대시보드는 새로고침하면 바로 새 사진을 읽어요. 반영까지 1~2분 걸릴 수 있음)')


if __name__ == '__main__':
    main()
