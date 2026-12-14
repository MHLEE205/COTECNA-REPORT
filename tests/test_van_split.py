# -*- coding: utf-8 -*-
"""C-02 VAN の Word 分け (10 台ずつ) の試験 — v15.19 (REQ 0002 #2 · D-30 A)
✦ Powered by LEENAI Automation System

要望: VAN の検査台数が 20 台を超えるときは 順番に 10 台ずつ ファイルを分けて作る。
決め (D-30 A): 20 台以下 = 今まで通り {名前}_VAN.docx 1 つ · 21 台以上 = 10 台ずつ {名前}_VAN 1.docx · {名前}_VAN 2.docx …
  (25 台 → 10 · 10 · 5 / 32 台 → 10 · 10 · 10 · 2)

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(TEST 番号 · example.test の値だけ · ログイン · Graph · AI · 保存は通さない) で buildReports を実際に動かし、
画面のダウンロード (blob) から Word を取り出して確かめる。
  ① 20 台 = 1 ファイル {名前}_VAN.docx · v15.18 (git b62ba35) と 1 バイトも違わない
  ② 21 台 = 10 · 10 · 1
  ③ 25 台 = 10 · 10 · 5 · ファイル名 _VAN 1 ~ _VAN 3 · 32 台 = 10 · 10 · 10 · 2
  ④ 各ファイルの CT の順番 = 元の順番の続き (抜け · 重なり 0)
  ⑤ 各ファイルが Word として開ける形 (zip · document.xml · 画像の数 = その CT の写真の数 · rId 参照が揃う · 最後の CT の後に改ページ無し)
  ⑥ BALING の Word = v15.18 と 1 バイトも違わない (20 台 · 25 台) · 画面に 「VAN: 25台 → 3ファイルに分けました」 (20 台では出ない)

使い方:  python tests/test_van_split.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.18 を取り出す) · ネット (共通ファイルを読むだけ)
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
OLD_REV = 'b62ba35'   # v15.18
KEY = 'EXAMPLE-IV-901::1'

# 架空の 1 件を n 台で作り、buildReports を動かして ダウンロードの中身を返す
RUN = r"""
async (n)=>{
  const mk=(c)=>{const cv=document.createElement('canvas');cv.width=60;cv.height=40;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,60,40);return cv.toDataURL('image/png');};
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


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.18 を git から取り出せる', bool(old_src), OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_18.html'
    tmp.write_bytes(old_src)

    def ct(i):
        return 'TEST' + str(i).zfill(7)

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errs = []
        name = 'X.00.01-1'   # voNo + '-' + partial

        # ① 20 台 = 1 ファイル · v15.18 とバイトまで同じ
        new20 = run(br, index_path, 20, errs)
        old20 = run(br, tmp, 20, errs)
        fn = {f['name']: f for f in new20['files']}
        fo = {f['name']: f for f in old20['files']}
        check('① 20 台: ファイル名 = 今まで通り (VAN 1 つ + BALING)', sorted(fn) == sorted([name + '_VAN.docx', name + '_BALING.docx']), sorted(fn))
        check('① 20 台: VAN Word = v15.18 と 1 バイトも違わない',
              name + '_VAN.docx' in fn and fn[name + '_VAN.docx']['bytes'] == fo.get(name + '_VAN.docx', {}).get('bytes'),
              (len(fn.get(name + '_VAN.docx', {}).get('bytes', [])), len(fo.get(name + '_VAN.docx', {}).get('bytes', []))))
        check('⑥ 20 台: BALING Word = v15.18 と 1 バイトも違わない',
              fn.get(name + '_BALING.docx', {}).get('bytes') == fo.get(name + '_BALING.docx', {}).get('bytes') and name + '_BALING.docx' in fn)
        check('① 20 台: 分けた知らせは出ない', not new20['info'], new20['info'])
        i20 = van_info(fn[name + '_VAN.docx']['bytes'])
        check('① 20 台: CT 20 本 · 順番どおり', i20['cts'] == [ct(i) for i in range(1, 21)])

        cases = {21: [10, 10, 1], 25: [10, 10, 5], 32: [10, 10, 10, 2]}
        for n, sizes in cases.items():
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
                check('⑥ 25 台: BALING Word = v15.18 と 1 バイトも違わない', nb and nb == ob)
                check('⑥ 25 台: v15.18 は VAN 1 つだった (比べの前提)', [f['name'] for f in o['files'] if '_VAN' in f['name']] == [name + '_VAN.docx'])

        check('ページのエラー 0', not errs, errs[:3])
        br.close()

    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
