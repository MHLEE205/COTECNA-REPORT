# -*- coding: utf-8 -*-
"""C-02 番号が写る写真の鮮明化の試験 — v15.23 (REQ 0007 · 형님 D-36 B)
✦ Powered by LEENAI Automation System

要望: 番号が読みにくいぼやけた写真は、PHOTO REPORT に入れる前に加工して文字を読めるようにする (COTECNA からの依頼)。
決め: VAN の右扉 (コンテナ番号) · COTECNA シール = 自動で鮮明化 · ほかの枠 · BALING = 元のまま (ボタンで ON にできる) ·
      鮮明化 → 日付 の順 · 大きさ · 構図はそのまま · 元の写真 (SharePoint) は変えない (Word の中だけ)。

本物の LEENAI_COMMON を読み込んだ状態で index.html を開き、架空の件 (example.test の値 · 架空の番号だけ · ログイン · Graph ·
AI · 保存は通さない) と 架空の写真 (canvas で描いた文字をぼかした JPEG) で確かめる。
  ① ぼかした文字の写真 → 鮮明化の後 縁の強さ (ラプラシアンの分散) が上がる · 白黒の幅も広がる
  ② 大きさ (横 · 縦) が同じ · JPEG
  ③ Word: 右扉 · シール = 鮮明化した写真 · ほかの 4 枠 = 元の写真と 1 バイトも違わない
  ④ 右扉の「鮮明化 ON」を押す → OFF · 写真選びは開かない · Word の右扉 = 元の写真と同じ · 空の枠を押すと ON → 鮮明化
  ⑤ 日付を入れる写真 = 鮮明化 → 日付 の順 (日付の文字は鮮明化しない)
  ⑥ 鮮明化の無いレポート (BALING · 鮮明化を全部 OFF にした VAN) = v15.22 (git 8051a68) と 1 バイトも違わない
  ⑦ VAN 16 台 → 10 台 · 6 台 の 2 ファイル (D-34) · 写真選びの「使用済」灰色 (D-29) はそのまま · ボタンは #app の中で見える

使い方:  python tests/test_sharpen.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.22 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import base64
import io
import os
import pathlib
import subprocess
import sys
import tempfile
import zipfile
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')
OLD_REV = '8051a68'   # v15.22
KEY = 'EXAMPLE-IV-900::1'
SLOTS = ['empty', 'half', 'full', 'right_door', 'inspector', 'cotecna_seal']

# 架空の写真: 灰色の地に 薄い文字 (架空の番号) を書いて ぼかした JPEG (480 x 360 · v15.28 から 4:3 = 枠と同じ比)
MAKE = r"""
(n)=>{
  const out=[];
  for(let i=0;i<n;i++){
    const cv=document.createElement('canvas');cv.width=480;cv.height=360;const x=cv.getContext('2d');
    x.fillStyle='rgb('+(110+i%5*4)+','+(112+i%3*5)+',118)';x.fillRect(0,0,480,360);
    x.filter='blur(2.5px)';x.fillStyle='rgb(150,150,150)';x.font='bold 54px Arial';
    x.fillText('TEST'+String(1000000+i*7).slice(0,7),20,140);x.font='bold 40px Arial';x.fillText('JP-000'+String(1000+i),40,240);
    out.push(cv.toDataURL('image/jpeg',0.9).split(',')[1]);
  }
  return out;
}
"""

# 架空の件: CT nCt 本 (6 枠全部に写真) + BALING (全景 · 検査員 · 組 1)
FAKE = r"""
([jp,nCt])=>{
  let n=0;
  const ph=(id,name,extra)=>{const b=jp[n%jp.length];n++;return Object.assign({id,name,thumb:'data:image/jpeg;base64,'+b,b64:b,hasDate:true},extra||{});};
  const cts=[];
  for(let k=1;k<=nCt;k++){
    const no=String(k).padStart(7,'0');
    const cp=[1,2,3,4,5,6,7].map(i=>ph('c'+k+'_'+i,'CT'+k+'_'+i+'.JPG'));
    cts.push({ctNo:'TEST'+no,date:'2026-01-01',photos:cp,where:'test',seal:'JP-0000'+String(k).padStart(3,'0'),sealSrc:'',
      slots:{empty:cp[0],half:cp[1],full:cp[2],right_door:cp[3],inspector:cp[4],cotecna_seal:cp[5]},
      hasDate:{empty:true,half:true,full:true,right_door:true,inspector:true,cotecna_seal:true},reads:{}});
  }
  const bp=[ph('b1','YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:'2026-01-01'}),
            ph('b2','INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:'2026-01-01'}),
            ph('b3','OPEN 1.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b4','REB 1.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'})];
  const row={groupKey:'EXAMPLE-IV-900::1',ivNo:'EXAMPLE-IV-900',partial:'1',voNo:'X.00.00',packer:'example.test',
             plantJa:'テスト',ctList:cts.map(c=>c.ctNo),workDates:['2026-01-01']};
  const job={row,state:'ok',issues:[],place:'テスト / Test',cts,
    baling:{photos:bp,need:{'OCC':1},short:{},goods:[bp[0]],insp:[bp[1]],
            pairs:[{open:bp[2],rebale:bp[3],item:'OCC',num:1,date:'2026-01-01'}],dates:['2026-01-01'],seqByItem:{}}};
  S.jobs[row.groupKey]=job; S.inspList=[row];
  saveSealRecords=async function(){};   /* 保存はしない */
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  return true;
}
"""

# Word を作って 中身 (zip) を返す — buildVanDocx / buildBalingDocx の結果を全部集める
WORD = r"""
async ()=>{
  const job=S.jobs['EXAMPLE-IV-900::1'];
  const got={van:[],baling:null};
  const bv=buildVanDocx,bb=buildBalingDocx;
  buildVanDocx=function(l){const r=bv(l);got.van.push(r);return r;};
  buildBalingDocx=function(){const r=bb();got.baling=r;return r;};
  await buildReports(job);
  buildVanDocx=bv;buildBalingDocx=bb;
  const pack=async z=>{if(!z)return null;const bl=(z instanceof Blob)?z:new Blob([z]);return Array.from(new Uint8Array(await bl.arrayBuffer()));};
  const van=[];for(const z of got.van)van.push(await pack(z));
  return {van,baling:await pack(got.baling),split:job.vanSplit};
}
"""

# 縁の強さ = 灰色にした画像のラプラシアン (4 近傍) の分散 · 明るさの幅 (2 % ~ 98 %)
MEASURE = r"""
async (b64)=>{
  const img=await b64Img(b64);const w=img.naturalWidth,h=img.naturalHeight;
  const c=document.createElement('canvas');c.width=w;c.height=h;const x=c.getContext('2d');x.drawImage(img,0,0);
  const d=x.getImageData(0,0,w,h).data,g=new Float32Array(w*h);
  for(let i=0;i<w*h;i++)g[i]=0.299*d[i*4]+0.587*d[i*4+1]+0.114*d[i*4+2];
  let s=0,s2=0,m=0;
  for(let y=1;y<h-1;y++)for(let q=1;q<w-1;q++){const i=y*w+q;const L=4*g[i]-g[i-1]-g[i+1]-g[i-w]-g[i+w];s+=L;s2+=L*L;m++;}
  const sorted=Array.from(g).sort((a,b)=>a-b);
  return {w,h,lap:s2/m-(s/m)*(s/m),range:sorted[Math.floor(w*h*0.98)]-sorted[Math.floor(w*h*0.02)]};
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
        return r.abort()   # ログイン · COMPASS · Graph · AI は通さない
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


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.22 を git から取り出せる', bool(old_src), OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_22.html'
    tmp.write_bytes(old_src)

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errors = []
        pg = open_page(br, index_path, errors)
        check('鮮明化の関数がある (enhancePhoto · sharpOn · toggleSharp)',
              pg.evaluate("()=>['enhancePhoto','enhancePixels','sharpOn','toggleSharp','toggleBalSharp'].every(f=>typeof window[f]==='function')"))
        jp = pg.evaluate(MAKE, 7)
        check('架空の写真 (ぼかした文字 · JPEG) を作れる', len(jp) == 7 and all(base64.b64decode(b)[:2] == b'\xff\xd8' for b in jp))

        # ① ② 鮮明化そのもの
        enh = pg.evaluate("async b=>await enhancePhoto(b)", jp[3])
        m0 = pg.evaluate(MEASURE, jp[3])
        m1 = pg.evaluate(MEASURE, enh)
        check('① 縁の強さ (ラプラシアンの分散) が上がる (1.5 倍以上)', m1['lap'] > m0['lap'] * 1.5, (round(m0['lap'], 2), round(m1['lap'], 2)))
        check('① 明るさの幅 (2 % ~ 98 %) が広がる', m1['range'] > m0['range'] * 1.5, (round(m0['range'], 1), round(m1['range'], 1)))
        check('② 大きさが同じ (480 x 360)', (m1['w'], m1['h']) == (m0['w'], m0['h']) == (480, 360), (m0['w'], m0['h'], m1['w'], m1['h']))
        check('② 鮮明化の結果も JPEG', base64.b64decode(enh)[:2] == b'\xff\xd8')
        flat = pg.evaluate("()=>{const d=new Uint8ClampedArray(4*16).fill(128);enhancePixels(d,4,4);return Array.from(d.slice(0,8));}")
        check('② 全部同じ明るさの写真は変えない (割り算の 0 なし)', flat == [128, 128, 128, 128, 128, 128, 128, 128], flat)

        # ③ Word: 右扉 · シール = 鮮明化 · ほかは元のまま
        pg.evaluate(FAKE, [jp, 1])
        w = pg.evaluate(WORD)
        v = parts(w['van'][0])
        orig = {s: base64.b64decode(pg.evaluate("s=>S.jobs['EXAMPLE-IV-900::1'].cts[0].slots[s].b64", s)) for s in SLOTS}
        enh_b = {s: base64.b64decode(pg.evaluate("async s=>await enhancePhoto(S.jobs['EXAMPLE-IV-900::1'].cts[0].slots[s].b64)", s)) for s in ('right_door', 'cotecna_seal')}
        med = {s: v.get('word/media/van_1_' + s + '.jpg') for s in SLOTS}
        check('③ Word に 6 枠の写真が入る', all(med[s] for s in SLOTS), [s for s in SLOTS if not med[s]])
        for s in ('right_door', 'cotecna_seal'):
            check('③ ' + s + ' = 鮮明化した写真 (元と違う · enhancePhoto と同じ)', med[s] != orig[s] and med[s] == enh_b[s])
        for s in ('empty', 'half', 'full', 'inspector'):
            check('③ ' + s + ' = 元の写真と 1 バイトも違わない', med[s] == orig[s])
        check('③ 元の写真 (p.b64) は変わらない', all(base64.b64decode(pg.evaluate("s=>S.jobs['EXAMPLE-IV-900::1'].cts[0].slots[s].b64", s)) == orig[s] for s in SLOTS))
        btn = pg.evaluate("""()=>[...document.querySelectorAll('.slot-grid .sharp-btn')].map(b=>{const r=b.getBoundingClientRect();
            return {t:b.textContent,on:b.classList.contains('on'),inApp:!!b.closest('#app'),vis:r.width>0&&r.height>0&&getComputedStyle(b).visibility!=='hidden'}})""")
        check('③ 6 枠に「鮮明化」ボタン · 右扉 · シールだけ ON', [b['on'] for b in btn] == [False, False, False, True, False, True]
              and [b['t'] for b in btn] == ['鮮明化 OFF'] * 3 + ['鮮明化 ON', '鮮明化 OFF', '鮮明化 ON'], btn)
        check('⑦ ボタンは #app の中で見える (D-19)', all(b['inApp'] and b['vis'] for b in btn), btn)

        # ④ 右扉の ON を押す → OFF (写真選びは開かない) → Word の右扉 = 元の写真
        pg.click('.slot >> nth=3 >> .sharp-btn')
        st = pg.evaluate("()=>({picker:document.getElementById('picker').classList.contains('on'),t:document.querySelectorAll('.slot')[3].querySelector('.sharp-btn').textContent})")
        check('④ 押すと OFF になる · 写真選びは開かない', st['t'] == '鮮明化 OFF' and not st['picker'], st)
        pg.focus('.slot >> nth=3 >> .sharp-btn')
        pg.keyboard.press('Enter')
        st = pg.evaluate("()=>({picker:document.getElementById('picker').classList.contains('on'),t:document.querySelectorAll('.slot')[3].querySelector('.sharp-btn').textContent})")
        check('④ キーボード (Enter) でも切り替わる · 写真選びは開かない', st['t'] == '鮮明化 ON' and not st['picker'], st)
        pg.click('.slot >> nth=3 >> .sharp-btn')
        pg.click('.slot >> nth=0 >> .sharp-btn')   # 空の枠 = ON にする
        w = pg.evaluate(WORD)
        v = parts(w['van'][0])
        check('④ OFF にした右扉 = 元の写真と同じ', v.get('word/media/van_1_right_door.jpg') == orig['right_door'])
        e_empty = base64.b64decode(pg.evaluate("async ()=>await enhancePhoto(S.jobs['EXAMPLE-IV-900::1'].cts[0].slots.empty.b64)"))
        check('④ ON にした空の枠 = 鮮明化した写真', v.get('word/media/van_1_empty.jpg') == e_empty and e_empty != orig['empty'])
        check('④ シールは ON のまま', v.get('word/media/van_1_cotecna_seal.jpg') == enh_b['cotecna_seal'])

        # ④ BALING: 押すと ON · Word の全景 = 鮮明化
        bb0 = parts(w['baling'])
        pg.click('.bcell >> nth=0 >> .sharp-btn')
        st = pg.evaluate("()=>({picker:document.getElementById('picker').classList.contains('on'),t:document.querySelector('.bcell .sharp-btn').textContent})")
        check('④ BALING の写真もボタンで ON · 写真選びは開かない', st['t'] == '鮮明化 ON' and not st['picker'], st)
        w2 = pg.evaluate(WORD)
        bb1 = parts(w2['baling'])
        diff = [k for k in bb1 if bb1[k] != bb0.get(k)]
        check('④ BALING: ON にした 1 枚だけ Word の中身が変わる', len(diff) == 1 and diff[0].startswith('word/media/'), diff)

        # ⑤ 日付を入れる写真: 鮮明化 → 日付
        pg.evaluate(FAKE, [jp, 1])
        pg.evaluate("()=>{const c=S.jobs['EXAMPLE-IV-900::1'].cts[0];c.hasDate.cotecna_seal=false;c.hasDate.empty=false;}")
        w = pg.evaluate(WORD)
        v = parts(w['van'][0])
        a = base64.b64decode(pg.evaluate("async ()=>{const p=S.jobs['EXAMPLE-IV-900::1'].cts[0].slots.cotecna_seal;return await stampDate(await enhancePhoto(p.b64),'2026-01-01');}"))
        b = base64.b64decode(pg.evaluate("async ()=>{const p=S.jobs['EXAMPLE-IV-900::1'].cts[0].slots.cotecna_seal;return await enhancePhoto(await stampDate(p.b64,'2026-01-01'));}"))
        check('⑤ シール (日付なし) = 鮮明化 → 日付 の順と同じ', v.get('word/media/van_1_cotecna_seal.jpg') == a and a != b)
        e = base64.b64decode(pg.evaluate("async ()=>{const p=S.jobs['EXAMPLE-IV-900::1'].cts[0].slots.empty;return await stampDate(p.b64,'2026-01-01');}"))
        check('⑤ 鮮明化しない枠 (空 · 日付なし) = 日付だけ (今まで通り)', v.get('word/media/van_1_empty.jpg') == e)

        # ⑥ v15.22 と比べる: BALING · 鮮明化を全部 OFF にした VAN
        pg.evaluate(FAKE, [jp, 3])
        pg.evaluate("()=>S.jobs['EXAMPLE-IV-900::1'].cts.forEach(c=>{c.sharp={right_door:false,cotecna_seal:false};})")
        new = pg.evaluate(WORD)
        errs_old = []
        og = open_page(br, tmp, errs_old)
        og.evaluate(FAKE, [jp, 3])
        old = og.evaluate(WORD)
        check('⑥ BALING の Word = v15.22 と 1 バイトも違わない', new['baling'] and new['baling'] == old['baling'])
        check('⑥ 鮮明化を全部 OFF にした VAN = v15.22 と 1 バイトも違わない', new['van'] and new['van'] == old['van'])
        pg.evaluate(FAKE, [jp, 3])
        dflt = pg.evaluate(WORD)
        pn, po = parts(dflt['van'][0]), parts(old['van'][0])
        diff = sorted(k for k in set(pn) | set(po) if pn.get(k) != po.get(k))
        want = sorted('word/media/van_%d_%s.jpg' % (i, s) for i in (1, 2, 3) for s in ('right_door', 'cotecna_seal'))
        check('⑥ そのままの VAN で v15.22 と違うのは 右扉 · シールの写真だけ (文書 · 表 · 文字は同じ)', diff == want, diff)
        og.close()
        check('⑥ v15.22 の画面でエラーなし', not errs_old, errs_old)

        # ⑦ VAN 16 台 → 10 · 6 (D-34) · 灰色表示 (D-29)
        pg.evaluate(FAKE, [jp, 16])
        w = pg.evaluate(WORD)
        cnt = [sum(1 for n in parts(z) if n.startswith('word/media/van_')) for z in w['van']]
        check('⑦ VAN 16 台 → 2 ファイル (10 台 · 6 台)', len(w['van']) == 2 and cnt == [60, 36] and w['split'] == {'total': 16, 'files': 2}, (cnt, w['split']))
        names = pg.evaluate("()=>[...document.querySelectorAll('.dl-btn .dl-name')].map(e=>e.textContent)")
        check('⑦ ダウンロードの名前 = VAN 1 (10台) · VAN 2 (6台) · BALING', names == ['VAN 1 (10台)', 'VAN 2 (6台)', 'BALING'], names)
        pg.click('.slot >> nth=0')
        g = pg.evaluate("()=>[...document.querySelectorAll('#pickerGrid > div')].map(d=>({n:d.querySelector('img').alt,u:d.classList.contains('used')}))")
        check('⑦ 写真選び: 枠に使った写真 = 灰色 (使用済) · 使っていない 1 枚 = そのまま',
              [x['u'] for x in g] == [True] * 6 + [False], g)
        pg.keyboard.press('Escape')

        check('画面のエラーなし', not errors, errors)
        br.close()

    ok = sum(1 for _, r in results if r)
    print('\n%d / %d PASS' % (ok, len(results)))
    return ok == len(results)


if __name__ == '__main__':
    sys.exit(0 if main(INDEX) else 1)
