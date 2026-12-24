# -*- coding: utf-8 -*-
"""C-02 Word の写真が 4:3 に引き伸ばされる (縦長の写真が横に伸びる) の試験 — v15.28 (REQ 0013)
✦ Powered by LEENAI Automation System

要望 (要旨): VAN レポートの写真の縦横比が合わない · 伸ばされて番号が読みにくい · 比率はいじらないで。
原因: imgXml が全部の写真を 枠 IMG_CX × IMG_CY (4:3) の大きさで入れ、a:stretch で枠いっぱいに伸ばしていた
      (縦長 3:4 の写真 = 横に 1.78 倍)。VAN · BALING は同じ cellXml → 両方。
直し方: 写真ごとに b64 の頭 (JPEG SOF · APP1 Exif / PNG IHDR) から 横 · 縦 · 向きを読み、枠の中に縦横比のまま収める (imgFit) ·
        枠と違う大きさの時だけ 段落を中央に · 4:3 の写真は v15.27 と同じ XML · 読めない写真 = 枠いっぱい + 黄色 ·
        EXIF で回転を指定した写真は 画面と同じ向きに描き直してから入れる (uprightB64)。

本物の LEENAI_COMMON を読み込んだ状態で index.html (v15.28) と v15.27 (git 7aae398) を開き、架空の件
(example.test の値 · 架空の番号だけ · ログイン · Graph · 保存は通さない) と 架空の写真 (canvas · PIL) で確かめる。
  ① 4:3 · 3:4 · 16:9 · 9:16 · 1:1 · EXIF 向き 6 · 8 → Word の大きさの比 = 写真の比 (±1 %) · 枠の外に出ない · 中央 ·
     EXIF の写真 = Word の中の写真が画面と同じ向き (縦長 · 赤い印が左上) · v15.27 で伸びていたことを先に再現
  ② 4:3 の写真だけの件 = Word が v15.27 と 1 バイトも同じ (VAN · BALING)
  ③ VAN 1 ページ 6 枚の表 (行 · セル · 改ページ) · BALING の表 (行 · セル) = v15.27 と同じ数
  ④ 日付を入れる (R20) · 鮮明化 (R15) · VAN 16 台 → 10 · 6 (R12) はそのまま · 縦長の写真に日付を入れても縦長のまま
  ⑤ 大きさを読めない写真 = 枠いっぱい + 黄色 1 行 (黙って通さない) · 読み取り関数の単体 (PNG · プログレッシブ JPEG · 頭が大きい JPEG · 壊れたデータ)

使い方:  python tests/test_photo_ratio.py [index.html のパス]
必要: Python Playwright と Chromium · Pillow · git (v15.27 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import base64
import io
import os
import pathlib
import re
import subprocess
import sys
import tempfile
import zipfile
from PIL import Image, ImageDraw
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')
OLD_REV = '7aae398'   # v15.27
KEY = 'EXAMPLE-IV-930::1'
SLOTS = ['empty', 'half', 'full', 'right_door', 'inspector', 'cotecna_seal']
IMG_CX, IMG_CY = 3200400, 2400300
D1 = '2026-01-01'


def jpeg(w, h, orient=1, progressive=False, big_head=False, color=(60, 90, 140)):
    """表示の向きで w × h · 左上に赤い印 · orient = EXIF の向き (保存する画素はその逆向き)"""
    im = Image.new('RGB', (w, h), color)
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, w // 4, h // 4], fill=(230, 20, 20))
    d.text((w // 3, h // 2), 'TEST', fill=(240, 240, 240))
    if orient == 6:
        im = im.transpose(Image.Transpose.ROTATE_90)
    elif orient == 8:
        im = im.transpose(Image.Transpose.ROTATE_270)
    kw = {'quality': 90}
    if orient != 1:
        ex = Image.Exif()
        ex[0x0112] = orient
        kw['exif'] = ex.tobytes()
    if progressive:
        kw['progressive'] = True
    if big_head:
        kw['icc_profile'] = bytes(400000)   # 頭 (APP2) が 256 KB を超える写真 → SOF が後ろ
    b = io.BytesIO()
    im.save(b, 'JPEG', **kw)
    return base64.b64encode(b.getvalue()).decode()


def png(w, h):
    b = io.BytesIO()
    Image.new('RGB', (w, h), (10, 120, 60)).save(b, 'PNG')
    return base64.b64encode(b.getvalue()).decode()


GIF = base64.b64encode(b'GIF89a' + bytes(40)).decode()   # 読めない写真 (JPEG でも PNG でもない)

# 架空の件: CT ごとに 6 枠の写真 (b64) · BALING 全景 · 検査員 · 組 (open · rebale) の写真
FAKE = r"""
([vans,bal,hd])=>{
  let n=0;
  const ph=(b,name,extra)=>{n++;return Object.assign({id:'p'+n,name,thumb:'data:image/jpeg;base64,'+b,b64:b},extra||{});};
  const cts=vans.map((six,k)=>{
    const no=String(k+1).padStart(7,'0');
    const cp=six.map((b,i)=>ph(b,'CT'+(k+1)+'_'+i+'.JPG',{hasDate:hd}));
    const h={};['empty','half','full','right_door','inspector','cotecna_seal'].forEach((s,i)=>{h[s]=hd;});
    return {ctNo:'TEST'+no,date:'2026-01-01',photos:cp,where:'test',seal:'JP-0000'+String(k+1).padStart(3,'0'),sealSrc:'',
      slots:{empty:cp[0],half:cp[1],full:cp[2],right_door:cp[3],inspector:cp[4],cotecna_seal:cp[5]},hasDate:h,reads:{},
      sharp:{right_door:false,cotecna_seal:false}};
  });
  const g=ph(bal[0],'YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:'2026-01-01',hasDate:true});
  const ins=ph(bal[1],'INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:'2026-01-01',hasDate:true});
  const pairs=[];const bp=[g,ins];
  for(let i=2;i+1<bal.length;i+=2){
    const o=ph(bal[i],'OPEN '+i+'.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara',hasDate:true});
    const r=ph(bal[i+1],'REB '+i+'.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press',hasDate:true});
    bp.push(o,r);pairs.push({open:o,rebale:r,item:'OCC',num:pairs.length+1,date:'2026-01-01'});
  }
  const row={groupKey:'EXAMPLE-IV-930::1',ivNo:'EXAMPLE-IV-930',partial:'1',voNo:'X.00.00',packer:'example.test',
             plantJa:'テスト',ctList:cts.map(c=>c.ctNo),workDates:['2026-01-01']};
  const job={row,state:'ok',issues:[],place:'テスト / Test',cts,
    baling:{photos:bp,need:{'OCC':pairs.length},short:{},goods:[g],insp:[ins],pairs,dates:['2026-01-01'],seqByItem:{}}};
  S.jobs[row.groupKey]=job; S.inspList=[row];
  saveSealRecords=async function(){};
  callAI=async function(){throw new Error('AI なし (試験)');};
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  return true;
}
"""

WORD = r"""
async ()=>{
  const job=S.jobs['EXAMPLE-IV-930::1'];
  const got={van:[],baling:null};
  const bv=buildVanDocx,bb=buildBalingDocx;
  buildVanDocx=function(l){const r=bv(l);got.van.push(r);return r;};
  buildBalingDocx=function(){const r=bb();got.baling=r;return r;};
  job.built=null;
  await buildReports(job);
  buildVanDocx=bv;buildBalingDocx=bb;
  const pack=async z=>{if(!z)return null;const bl=(z instanceof Blob)?z:new Blob([z]);return Array.from(new Uint8Array(await bl.arrayBuffer()));};
  const van=[];for(const z of got.van)van.push(await pack(z));
  return {van,baling:await pack(got.baling),split:job.vanSplit,built:!!job.built,state:job.state,
          issues:job.issues.map(i=>({l:i.level,t:i.text,k:i.kind||''}))};
}
"""


def open_page(br, index_path, errors):
    pg = br.new_page(viewport={'width': 1280, 'height': 900})
    pg.on('pageerror', lambda e: errors.append(str(e)))

    def route(r):
        u = r.request.url
        if '/LEENAI_COMMON/' in u:
            if COMMON_DIR:
                f = pathlib.Path(COMMON_DIR) / u.rsplit('/', 1)[-1].split('?')[0]
                return r.fulfill(path=str(f), content_type='text/css' if f.suffix == '.css' else 'application/javascript')
            return r.continue_()
        if u.startswith('file:') or u.startswith('data:') or u.startswith('blob:'):
            return r.continue_()
        return r.abort()
    pg.route('**/*', route)
    pg.goto(pathlib.Path(index_path).as_uri())
    pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash") && typeof openPicker==="function"')
    pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
    return pg


def parts(arr):
    if not arr:
        return {}
    z = zipfile.ZipFile(io.BytesIO(bytes(arr)))
    return {n: z.read(n) for n in sorted(z.namelist())}


def drawings(arr):
    """document.xml の写真を順に: (cx, cy, 中央か, a:ext 同じか, 写真のバイト)"""
    pp = parts(arr)
    doc = pp['word/document.xml'].decode()
    rels = pp['word/_rels/document.xml.rels'].decode()
    rmap = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
    rmap.update({a: b for b, a in re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)})
    out = []
    for m in re.finditer(r'<w:p>(<w:pPr><w:jc w:val="center"/></w:pPr>)?<w:r><w:rPr/><w:drawing><wp:inline><wp:extent cx="(\d+)" cy="(\d+)"/>(.*?)</w:drawing>', doc):
        body = m.group(4)
        rid = re.search(r'r:embed="(rId\d+)"', body).group(1)
        ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"/>', body)
        med = pp.get('word/' + rmap.get(rid, '').lstrip('/'))
        out.append((int(m.group(2)), int(m.group(3)), bool(m.group(1)), ext and (ext.group(1), ext.group(2)) == (m.group(2), m.group(3)), med))
    return out


def tables(arr):
    doc = parts(arr)['word/document.xml'].decode()
    return {'tbl': doc.count('<w:tbl>'), 'tr': doc.count('<w:tr>'), 'tc': doc.count('<w:tc>'),
            'brk': doc.count('<w:pageBreakBefore/>'), 'img': doc.count('<wp:inline>')}


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.27 を git から取り出せる', b"version:'15.27'" in old_src, OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_27.html'
    tmp.write_bytes(old_src)

    P43, P34, P169, P916, P11 = jpeg(640, 480), jpeg(480, 640), jpeg(640, 360), jpeg(360, 640), jpeg(500, 500)
    E6, E8 = jpeg(480, 640, 6), jpeg(480, 640, 8)     # 画面では縦長 480 × 640 (保存は横長 640 × 480 + EXIF)
    K = [('4:3', P43, 640 / 480), ('3:4', P34, 480 / 640), ('16:9', P169, 640 / 360),
         ('9:16', P916, 360 / 640), ('1:1', P11, 1.0), ('EXIF 6', E6, 480 / 640)]
    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errors, errs_old = [], []
        pg = open_page(br, index_path, errors)
        og = open_page(br, tmp, errs_old)
        check('版 = 15.28', pg.evaluate("()=>document.documentElement.outerHTML.includes(\"version:'15.28'\")"))
        check('v15.28 の関数がある (imgInfo · imgFit · uprightB64)',
              pg.evaluate("()=>['imgInfo','imgFit','uprightB64','imgInfoBytes'].every(f=>typeof window[f]==='function')"))

        # ── ⑤ 読み取り関数の単体 ──
        u = pg.evaluate("(a)=>a.map(b=>imgInfo(b))", [P43, P34, E6, E8, png(300, 200), jpeg(400, 300, progressive=True), jpeg(300, 400, big_head=True), GIF, '', 'xx!!'])
        check('⑤ imgInfo: JPEG 横 · 縦', u[0] == {'w': 640, 'h': 480, 'o': 1} and u[1] == {'w': 480, 'h': 640, 'o': 1}, u[:2])
        check('⑤ imgInfo: EXIF 6 · 8 = 画面の向き (縦長) と向き番号', u[2] == {'w': 480, 'h': 640, 'o': 6} and u[3] == {'w': 480, 'h': 640, 'o': 8}, u[2:4])
        check('⑤ imgInfo: PNG · プログレッシブ JPEG', u[4] == {'w': 300, 'h': 200, 'o': 1} and u[5] == {'w': 400, 'h': 300, 'o': 1}, u[4:6])
        check('⑤ imgInfo: 頭が 256 KB を超える JPEG (全部を読む)', u[6] == {'w': 300, 'h': 400, 'o': 1}, u[6])
        check('⑤ imgInfo: 読めない (GIF · 空 · 壊れた b64) = null', u[7:] == [None, None, None], u[7:])
        f = pg.evaluate("()=>[imgFit({w:640,h:480}),imgFit({w:1477,h:1108}),imgFit({w:480,h:640}),imgFit({w:1920,h:1080}),imgFit(null),imgFit({w:0,h:5})]")
        check('⑤ imgFit: 4:3 · ほぼ 4:3 (0.5 % 未満) = 枠ちょうど',
              f[0] == {'cx': IMG_CX, 'cy': IMG_CY} and f[1] == {'cx': IMG_CX, 'cy': IMG_CY}, f[:2])
        check('⑤ imgFit: 3:4 = 高さ枠 · 16:9 = 幅枠 · 読めない = null',
              f[2] == {'cx': round(IMG_CY * 0.75), 'cy': IMG_CY} and f[3] == {'cx': IMG_CX, 'cy': round(IMG_CX * 1080 / 1920)} and f[4] is None and f[5] is None, f[2:])

        # ── 画面 (ブラウザ) の向き: EXIF の写真はブラウザが回して見せる ──
        nat = pg.evaluate("async (b)=>{const i=await b64Img(b);return [i.naturalWidth,i.naturalHeight];}", E6)
        check('画面: EXIF 6 の写真はブラウザで縦長 480 × 640 に見える', nat == [480, 640], nat)

        # ── ① 縦横比 ──
        vans = [[k[1] for k in K], [E8, P34, P43, P916, P11, P169]]
        bal = [P34, P43, P169, P34, P11, E6]
        fake = [vans, bal, True]
        pg.evaluate(FAKE, fake)
        og.evaluate(FAKE, fake)
        w = pg.evaluate(WORD)
        wo = og.evaluate(WORD)
        check('① Word ができる (VAN 1 · BALING 1)', len(w['van']) == 1 and w['baling'] and w['built'], (len(w['van']), w['state']))
        dv = drawings(w['van'][0])
        dv_old = drawings(wo['van'][0])
        check('① VAN の写真 12 枚 (v15.27 と同じ数)', len(dv) == 12 and len(dv_old) == 12, (len(dv), len(dv_old)))
        check('① v15.27 は全部 枠 4:3 (伸びていた) を再現', all((c, h) == (IMG_CX, IMG_CY) for c, h, *_ in dv_old))
        ratios = [r for _, _, r in K] + [480 / 640, 480 / 640, 640 / 480, 360 / 640, 1.0, 640 / 360]
        names = [n for n, _, _ in K] + ['EXIF 8', '3:4', '4:3', '9:16', '1:1', '16:9']
        for (cx, cy, cen, same_ext, med), r, nm in zip(dv, ratios, names):
            ok = abs((cx / cy) / r - 1) < 0.01 and cx <= IMG_CX and cy <= IMG_CY and (cx == IMG_CX or cy == IMG_CY) and same_ext
            ok = ok and (cen == ((cx, cy) != (IMG_CX, IMG_CY)))
            check('① VAN %s: 比 = 写真 (±1 %%) · 枠の中 · 片方が枠 · 枠と違えば中央' % nm, ok, (cx, cy, round(cx / cy, 4), round(r, 4), cen))
        db = drawings(w['baling'])
        bratio = [480 / 640, 640 / 480, 640 / 360, 480 / 640, 1.0, 480 / 640]
        check('① BALING の写真 6 枚 · 比 = 写真 (±1 %) · 枠の中',
              len(db) == 6 and all(abs((c / h) / r - 1) < 0.01 and c <= IMG_CX and h <= IMG_CY for (c, h, *_), r in zip(db, bratio)),
              [(c, h) for c, h, *_ in db])

        # EXIF の写真 = Word の中の写真が画面と同じ向き
        def upright(med):
            im = Image.open(io.BytesIO(med))
            o = im.getexif().get(0x0112, 1)
            px = im.convert('RGB').getpixel((5, 5))
            return im.size, o, px[0] > 150 and px[1] < 100
        for idx, nm in [(5, 'VAN EXIF 6'), (6, 'VAN EXIF 8')]:
            sz, o, red = upright(dv[idx][4])
            check('① %s: Word の写真 = 縦長 480 × 640 · EXIF の向きなし · 赤い印が左上 (画面と同じ向き)' % nm, sz == (480, 640) and o == 1 and red, (sz, o, red))
        sz, o, red = upright(db[5][4])
        check('① BALING EXIF 6: Word の写真 = 画面と同じ向き', sz == (480, 640) and o == 1 and red, (sz, o, red))
        check('① EXIF の無い写真 = 元のバイトのまま (描き直さない)', dv[1][4] == base64.b64decode(P34) and dv[0][4] == base64.b64decode(P43))

        # ── ③ 表の形 ──
        check('③ VAN 表 (表 · 行 · セル · 改ページ · 写真) = v15.27 と同じ', tables(w['van'][0]) == tables(wo['van'][0]), tables(w['van'][0]))
        check('③ VAN 1 台 = 4 行 (見出し + 写真 3 行) × 2 セル', tables(w['van'][0])['tr'] == 8 and tables(w['van'][0])['tc'] == 16)
        check('③ BALING 表 = v15.27 と同じ', tables(w['baling']) == tables(wo['baling']), tables(w['baling']))
        doc = parts(w['van'][0])['word/document.xml'].decode()
        check('③ セル幅 5316 · 表幅 10632 そのまま', doc.count('w:w="5316"') == parts(wo['van'][0])['word/document.xml'].decode().count('w:w="5316"') and 'w:w="10632"' in doc)
        check('① 読める写真だけ = 黄色なし', not any(i['k'] == 'imgsize' for i in w['issues']), w['issues'])

        # ── ② 4:3 だけの件 = v15.27 と 1 バイトも同じ ──
        A = [jpeg(640, 480, color=(20 * i, 80, 120)) for i in range(6)] + [jpeg(1477, 1108)]
        fake = [[A[:6], A[1:7]], A[:6], True]
        pg.evaluate(FAKE, fake)
        og.evaluate(FAKE, fake)
        w = pg.evaluate(WORD)
        wo = og.evaluate(WORD)
        check('② 4:3 (と ほぼ 4:3) だけ: VAN Word = v15.27 と 1 バイトも同じ', w['van'][0] == wo['van'][0], (len(w['van'][0]), len(wo['van'][0])))
        check('② 4:3 だけ: BALING Word = v15.27 と 1 バイトも同じ', w['baling'] == wo['baling'])

        # ── ④ 日付 (R20) · 鮮明化 (R15) · VAN 分け (R12) ──
        fake = [[[P34, P43, P169, P34, P11, E6]], [P43] * 4, False]
        pg.evaluate(FAKE, fake)
        pg.evaluate("()=>{const c=S.jobs['EXAMPLE-IV-930::1'].cts[0];c.sharp={right_door:true,cotecna_seal:false};}")
        w = pg.evaluate(WORD)
        dv = drawings(w['van'][0])
        J = "S.jobs['EXAMPLE-IV-930::1'].cts[0].slots."
        exp = pg.evaluate("""async (J)=>{const s=eval(J+'empty'),r=eval(J+'right_door'),e=eval(J+'cotecna_seal');
          return [await stampDate(s.b64,'2026-01-01'),await stampDate(await enhancePhoto(r.b64),'2026-01-01'),await stampDate(await uprightB64(e.b64),'2026-01-01')];}""", J)
        check('④ 日付を入れる (縦長 3:4) = stampDate の写真 · 縦長のまま', dv[0][4] == base64.b64decode(exp[0]) and abs(dv[0][0] / dv[0][1] - 0.75) < 0.01, (dv[0][0], dv[0][1]))
        check('④ 鮮明化 ON = 鮮明化 → 日付 の順 (v15.27 と同じ)', dv[3][4] == base64.b64decode(exp[1]))
        check('④ EXIF 6 + 日付 = 縦長 · 画面と同じ向き', abs(dv[5][0] / dv[5][1] - 0.75) < 0.01 and upright(dv[5][4])[2], (dv[5][0], dv[5][1]))
        fake = [[[P34] * 6 for _ in range(16)], [P43] * 4, True]
        pg.evaluate(FAKE, fake)
        w = pg.evaluate(WORD)
        cnt = [len(drawings(z)) for z in w['van']]
        check('④ VAN 16 台 → 2 ファイル (10 台 · 6 台) · 縦長のまま', cnt == [60, 36] and w['split'] == {'total': 16, 'files': 2}
              and all(abs(c / h - 0.75) < 0.01 for z in w['van'] for c, h, *_ in drawings(z)), (cnt, w['split']))

        # ── ⑤ 読めない写真 = 枠いっぱい + 黄色 ──
        fake = [[[GIF, P34, P43, P43, P43, P43]], [P43, P43, GIF, P43], True]
        pg.evaluate(FAKE, fake)
        w = pg.evaluate(WORD)
        dv = drawings(w['van'][0])
        db = drawings(w['baling'])
        ys = [i for i in w['issues'] if i['k'] == 'imgsize']
        check('⑤ 読めない写真 = 枠いっぱい (今まで通り) · ほかの写真は縦横比どおり', (dv[0][0], dv[0][1]) == (IMG_CX, IMG_CY) and (db[2][0], db[2][1]) == (IMG_CX, IMG_CY)
              and abs(dv[1][0] / dv[1][1] - 0.75) < 0.01, [(c, h) for c, h, *_ in dv[:2]])
        check('⑤ 黄色 1 行 (VAN と BALING の両方の場所)', len(ys) == 1 and ys[0]['l'] == 'yellow' and 'Empty container' in ys[0]['t'] and 'BALING' in ys[0]['t'], ys)
        check('⑤ 黄色でも Word はできる (止めない)', w['built'] and len(w['van']) == 1 and w['baling'])
        w = pg.evaluate(WORD)
        check('⑤ 作り直しても 黄色は 1 行のまま', len([i for i in w['issues'] if i['k'] == 'imgsize']) == 1)
        check('画面: 写真の枠 (#app の中) が見える', pg.evaluate("()=>{const s=document.querySelector('#app .slot img');return !!s&&s.getBoundingClientRect().width>0;}"))

        og.close()
        check('v15.27 の画面でエラーなし', not errs_old, errs_old)
        check('画面のエラーなし', not errors, errors)
        br.close()

    ok = sum(1 for _, r in results if r)
    print('\n%d / %d PASS' % (ok, len(results)))
    return ok == len(results)


if __name__ == '__main__':
    sys.exit(0 if main(INDEX) else 1)
