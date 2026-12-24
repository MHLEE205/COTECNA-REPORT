# -*- coding: utf-8 -*-
"""C-02 VAN の Word 分けの試験 — v15.20 (REQ 0006 · 형님 D-34 A · v15.19 の D-30 A を置き換え)
✦ Powered by LEENAI Automation System

要望: 15 台以下 = 1 ファイル · 16 ~ 25 台 = 2 ファイル (1 番目 10 台 · 2 番目 残り) · 26 ~ 30 台 = 3 ファイル (1 ~ 2 番目 10 台 · 3 番目 残り)。
決め (D-34 A): 残りが 15 台を超える間 前から 10 台ずつ分け、残り (1 ~ 15 台) を最後のファイルに。31 台以上も同じ。
  15 → 15 · 16 → 10 · 6 · 21 → 10 · 11 · 25 → 10 · 15 · 26 → 10 · 10 · 6 · 30 → 10 · 10 · 10 · 31 → 10 · 10 · 11 · 36 → 10 · 10 · 10 · 6
  ファイル名: 1 つ = {名前}_VAN.docx · 複数 = {名前}_VAN 1.docx · {名前}_VAN 2.docx … (v15.19 と同じ形)

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(TEST 番号 · example.test の値だけ · ログイン · Graph · AI · 保存は通さない) で buildReports を実際に動かし、
画面のダウンロード (blob) から Word を取り出して確かめる。
  ⓪ vanChunks の表: 0 ~ 40 台 = 上の決めどおり · 0 ~ 15 台 = v15.19 の vanChunks と同じ答え
  ① 15 台 · 1 台 = 1 ファイル {名前}_VAN.docx · v15.19 (git cd067b7) と 1 バイトも違わない
  ②③ 16 · 21 · 25 · 26 · 30 · 31 · 36 台 = 上の台数 · ファイル名 _VAN 1 ~ _VAN n
  ④ 各ファイルの CT の順番 = 元の順番の続き (抜け · 重なり 0)
  ⑤ 各ファイルが Word として開ける形 (zip · document.xml · 画像の数 = その CT の写真の数 · rId 参照が揃う · 最後の CT の後に改ページ無し)
  ⑥ BALING の Word = v15.19 と 1 バイトも違わない (15 台 · 25 台) · 画面に 「VAN: 25台 → 2ファイルに分けました」 (15 台では出ない)

使い方:  python tests/test_van_split.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.19 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import io
import os
import pathlib
import re
import subprocess
import sys
import tempfile
import zipfile
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')
OLD_REV = 'cd067b7'   # v15.19
KEY = 'EXAMPLE-IV-901::1'

# 架空の 1 件を n 台で作り、buildReports を動かして ダウンロードの中身を返す
RUN = r"""
async (n)=>{
  const mk=(c)=>{const cv=document.createElement('canvas');cv.width=60;cv.height=45;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,60,45);return cv.toDataURL('image/png');};
  let k=0;
  const ph=(id,name,extra)=>{k++;const u=mk('hsl('+(k*37%360)+',60%,50%)');return Object.assign({id,name,thumb:u,b64:u.split(',')[1],hasDate:true},extra||{});};
  const cts=[];
  for(let i=1;i<=n;i++){
    const no=String(i).padStart(7,'0');
    /* 写真の数を CT ごとに変える (1 ~ 3 枚) — 画像の数の確かめ用 */
    const cp=[ph('c'+i+'a','CT_'+i+'_A.JPG'),ph('c'+i+'b','CT_'+i+'_B.JPG'),ph('c'+i+'c','CT_'+i+'_C.JPG')];
    const cnt=1+(i%3);
    const slots={empty:cp[0],half:cnt>1?cp[1]:null,full:cnt>2?cp[2]:null,right_door:null,inspector:null,cotecna_seal:null};
    cts.push({ctNo:'TEST'+no,date:'2026-01-01',photos:cp,where:'test',seal:'SEAL'+no,sealSrc:'',slots,
              hasDate:{empty:true,half:true,full:true,right_door:true,inspector:true,cotecna_seal:true},reads:{}});
  }
  const bp=[ph('b1','YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:'2026-01-01'}),
            ph('b2','INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:'2026-01-01'}),
            ph('b3','OPEN 1.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b4','REB 1.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'})];
  const row={groupKey:'EXAMPLE-IV-901::1',ivNo:'EXAMPLE-IV-901',partial:'1',voNo:'X.00.01',packer:'example.test',
             plantJa:'テスト',ctList:cts.map(c=>c.ctNo),workDates:['2026-01-01']};
  const job={row,state:'ok',issues:[],place:'テスト / Test',cts,
    baling:{photos:bp,need:{'OCC':1},short:{},goods:[bp[0]],insp:[bp[1]],
            pairs:[{open:bp[2],rebale:bp[3],item:'OCC',num:1,date:'2026-01-01'}],dates:['2026-01-01'],seqByItem:{}}};
  S.jobs={};S.jobs[row.groupKey]=job;S.inspList=[row];
  saveSealRecords=async function(){};   /* 保存はしない */
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  await buildReports(job);
  const files=[];
  for(const d of (job.built||[])){
    const b=await (await fetch(d.url)).arrayBuffer();
    files.push({name:d.name,label:d.label,bytes:Array.from(new Uint8Array(b))});
  }
  const links=[...document.querySelectorAll('#jobs a.dl-btn, a.dl-btn')].map(a=>a.getAttribute('download'));
  const info=[...document.querySelectorAll('.van-split')].map(e=>({text:e.textContent,color:getComputedStyle(e).color,
     visible:e.getBoundingClientRect().width>0}));
  const infoVar=getComputedStyle(document.documentElement).getPropertyValue('--info').trim();
  return {files,links:[...new Set(links)],info,infoVar,slotCount:cts.map(c=>Object.values(c.slots).filter(Boolean).length)};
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
    pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash") && typeof buildReports==="function"')
    pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
    return pg


def run(br, index_path, n, errors):
    pg = open_page(br, index_path, errors)
    r = pg.evaluate(RUN, n)
    pg.close()
    return r


def docx(arr):
    z = zipfile.ZipFile(io.BytesIO(bytes(arr)))
    return {nm: z.read(nm) for nm in z.namelist()}


def van_info(arr):
    """VAN の Word の中身: CT の順番 · 画像の数 · rId の揃い · 改ページの数"""
    p = docx(arr)
    doc = p['word/document.xml'].decode('utf-8')
    rels = p['word/_rels/document.xml.rels'].decode('utf-8')
    cts = re.findall(r'CONTAINER NO: (TEST\d+)', doc)
    media = [n for n in p if n.startswith('word/media/') and n != 'word/media/logo.png']
    embeds = re.findall(r'r:embed="(rId\d+)"', doc)
    rel_ids = set(re.findall(r'Id="(rId\d+)"', rels))
    breaks = doc.count('<w:pageBreakBefore/>')
    tail = doc.rsplit('</w:tbl>', 1)[-1]
    return {'cts': cts, 'media': len(media), 'embeds': embeds, 'rels_ok': all(e in rel_ids for e in embeds),
            'breaks': breaks, 'tail_break': '<w:pageBreakBefore/>' in tail,
            'has_parts': all(k in p for k in ('[Content_Types].xml', 'word/document.xml', 'word/header1.xml')),
            'min_rid': min((int(e[3:]) for e in embeds), default=0)}


def want_sizes(n):
    """D-34 A の決め (試験側で別に書く): 残りが 15 を超える間 10 ずつ · 残りを最後に"""
    if n <= 15:
        return [n]
    out = []
    while n > 15:
        out.append(10)
        n -= 10
    return out + [n]


TABLE = {15: [15], 16: [10, 6], 21: [10, 11], 25: [10, 15], 26: [10, 10, 6], 30: [10, 10, 10],
         31: [10, 10, 11], 36: [10, 10, 10, 6], 1: [1], 0: [0]}

CHUNKS = """(ns)=>ns.map(n=>vanChunks(Array.from({length:n},(_,i)=>i+1)))"""


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.19 を git から取り出せる', bool(old_src), OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_19.html'
    tmp.write_bytes(old_src)

    def ct(i):
        return 'TEST' + str(i).zfill(7)

    check('⓪ 試験側の決め = 指示の表 (15 · 16 · 21 · 25 · 26 · 30 · 31 · 36 · 1 · 0)',
          all(want_sizes(n) == v for n, v in TABLE.items()), {n: want_sizes(n) for n in TABLE})

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errs = []
        name = 'X.00.01-1'   # voNo + '-' + partial

        # ⓪ vanChunks の表 (0 ~ 40 台)
        pg = open_page(br, index_path, errs)
        ns = list(range(0, 41))
        got = pg.evaluate(CHUNKS, ns)
        pg.close()
        pg = open_page(br, tmp, errs)
        old = pg.evaluate(CHUNKS, ns)
        pg.close()
        sizes_got = {n: [len(c) for c in g] for n, g in zip(ns, got)}
        check('⓪ vanChunks 0 ~ 40 台 = 決めどおりの台数', all(sizes_got[n] == want_sizes(n) for n in ns),
              {n: sizes_got[n] for n in ns if sizes_got[n] != want_sizes(n)})
        check('⓪ vanChunks 0 ~ 40 台 = 番号の抜け · 重なり 0 · 順番どおり',
              all([x for c in g for x in c] == list(range(1, n + 1)) for n, g in zip(ns, got)))
        check('⓪ vanChunks 表 8 経路 + 1 台 + 0 台', all(sizes_got[n] == v for n, v in TABLE.items()),
              {n: sizes_got[n] for n in TABLE})
        check('⓪ vanChunks 0 ~ 15 台 = v15.19 と同じ答え (1 組)', got[:16] == old[:16])
        check('⓪ vanChunks 最後の組 = 1 ~ 15 台 · 最後以外 = 10 台 (16 ~ 40 台)',
              all(1 <= len(g[-1]) <= 15 and all(len(c) == 10 for c in g[:-1]) for g in got[16:]))

        # ① 15 台 · 1 台 = 1 ファイル · v15.19 とバイトまで同じ
        for n in (15, 1):
            nw = run(br, index_path, n, errs)
            od = run(br, tmp, n, errs)
            fn = {f['name']: f for f in nw['files']}
            fo = {f['name']: f for f in od['files']}
            check(f'① {n} 台: ファイル名 = 今まで通り (VAN 1 つ + BALING)', sorted(fn) == sorted([name + '_VAN.docx', name + '_BALING.docx']), sorted(fn))
            check(f'① {n} 台: VAN Word = v15.19 と 1 バイトも違わない',
                  name + '_VAN.docx' in fn and fn[name + '_VAN.docx']['bytes'] == fo.get(name + '_VAN.docx', {}).get('bytes'),
                  (len(fn.get(name + '_VAN.docx', {}).get('bytes', [])), len(fo.get(name + '_VAN.docx', {}).get('bytes', []))))
            check(f'⑥ {n} 台: BALING Word = v15.19 と 1 バイトも違わない',
                  name + '_BALING.docx' in fn and fn[name + '_BALING.docx']['bytes'] == fo.get(name + '_BALING.docx', {}).get('bytes'))
            check(f'① {n} 台: 分けた知らせは出ない', not nw['info'], nw['info'])
            iv = van_info(fn[name + '_VAN.docx']['bytes'])
            check(f'① {n} 台: CT {n} 本 · 順番どおり', iv['cts'] == [ct(i) for i in range(1, n + 1)])

        for n in (16, 21, 25, 26, 30, 31, 36):
            sizes = TABLE[n]
            r = run(br, index_path, n, errs)
            vans = [f for f in r['files'] if '_VAN' in f['name']]
            want = [f'{name}_VAN {i + 1}.docx' for i in range(len(sizes))]
            check(f'②③ {n} 台: ファイル名 = {" · ".join(w[len(name):] for w in want)} (順番)', [f['name'] for f in vans] == want, [f['name'] for f in vans])
            check(f'②③ {n} 台: _VAN.docx (分けない名前) は作らない', name + '_VAN.docx' not in [f['name'] for f in r['files']])
            infos = [van_info(f['bytes']) for f in vans]
            check(f'②③ {n} 台: 台数 = {sizes}', [len(x['cts']) for x in infos] == sizes, [len(x['cts']) for x in infos])
            allc = [c for x in infos for c in x['cts']]
            check(f'④ {n} 台: CT の順番 = 元の順番の続き (抜け · 重なり 0)', allc == [ct(i) for i in range(1, n + 1)], allc[:3])
            ok5 = True
            det = []
            pos = 0
            for x, s in zip(infos, sizes):
                photos = sum(r['slotCount'][pos:pos + s])
                pos += s
                good = (x['has_parts'] and x['media'] == photos and len(x['embeds']) == photos and x['rels_ok']
                        and x['breaks'] == s - 1 and not x['tail_break'] and x['min_rid'] == 10)
                ok5 = ok5 and good
                det.append((x['media'], photos, x['breaks'], x['min_rid']))
            check(f'⑤ {n} 台: 各ファイル = Word の形 · 画像の数 = その CT の写真の数 · rId はファイルごとに 10 から · 最後の CT の後に改ページ無し', ok5, det)
            check(f'⑤ {n} 台: 画面のダウンロードにも全部並ぶ', all(w in r['links'] for w in want), r['links'])
            info = r['info']
            check(f'⑥ {n} 台: 画面に 「VAN: {n}台 → {len(sizes)}ファイルに分けました」 (情報の色)',
                  len(info) == 1 and info[0]['text'] == f'VAN: {n}台 → {len(sizes)}ファイルに分けました' and info[0]['visible'],
                  (info, r['infoVar']))
            if n == 25:
                o = run(br, tmp, 25, errs)
                ob = {f['name']: f for f in o['files']}.get(name + '_BALING.docx', {}).get('bytes')
                nb = {f['name']: f for f in r['files']}.get(name + '_BALING.docx', {}).get('bytes')
                check('⑥ 25 台: BALING Word = v15.19 と 1 バイトも違わない', nb and nb == ob)
                check('⑥ 25 台: v15.19 は 10 · 10 · 5 だった (比べの前提 · 決めが変わったこと)',
                      [f['name'] for f in o['files'] if '_VAN' in f['name']] == [f'{name}_VAN {i}.docx' for i in (1, 2, 3)])

        check('ページのエラー 0', not errs, errs[:3])
        br.close()

    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
