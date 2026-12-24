# -*- coding: utf-8 -*-
"""C-02 BALING の日付を 作業日から選ぶ 試験 — v15.24 (REQ 0008 · 형님 D-37 A)
✦ Powered by LEENAI Automation System

要望 (要旨): 作業日が 2 日ある件で BALING の日付が 1 日だけになる — 日付を変えられるようにしてほしい。
確認: その件の写真は 1 通のメール (= 作業日フォルダ 1 つ) に 2 日分が入っていた → D-28 の規則 (フォルダの日付) どおり = 不具合ではない。
直し方: 組 (開梱 · 再梱包) · ヤード全景 · 検査員ごとに この件の作業日から日付を選ぶ欄 (初め = 今の規則の日付)。

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(example.test の値だけ · ログイン · Graph · AI · 保存は通さない) を描いて、実際の選択操作で確かめる。
  ① 作業日 2 日 · セット 1 つ → 初めの日付 = 今の規則 (フォルダの日付) · 選ぶと その組だけ変わる · 欄は #app の中で見える
  ② 選んだあと 写真の選び直し · 組を足す · 組を外す · 未完成のまま作成 でも 選んだ日付が残る (ヤード全景も)
  ③ 選ばなければ Word (VAN · BALING) = v15.23 (git 0c3834b) と 1 バイトも同じ (描くだけ · 2 日 / 1 日)
  ④ 作業日 1 日 → 選ぶ欄なし (日付の文字だけ)
  ⑤ Word の組の順 = 選んだ日付の順 · 写真に入れる日付 = 選んだ日付
  ⑥ 鮮明化ボタン · 使用済 (灰色) はそのまま

使い方:  python tests/test_baling_pick_date.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.23 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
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
OLD_REV = '0c3834b'   # v15.23
KEY = 'EXAMPLE-IV-910::1'
SET1 = '20261217_1507_ab12'   # 1 通のメール = セット 1 つ (2 日分の写真)
D1, D2 = '2026-12-11', '2026-12-17'

# 架空の 1 件を作り、pairBales → 日付 (setBalingDates) まで動かして画面に描く
FAKE = r"""
(sc)=>{
  const mk=(w,h,c)=>{const cv=document.createElement('canvas');cv.width=w;cv.height=h;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,w,h);return cv.toDataURL('image/png');};
  let n=0;
  const ph=(name,setName,type,zip)=>{n++;const u=mk(240,180,'hsl('+(n*37%360)+',60%,50%)');return {id:'t'+n,name,setName,type,item:'OCC',zip,thumb:u,b64:u.split(',')[1],hasDate:false};};
  const S1=sc.set;
  const photos=[ph('OPEN_A.JPG',S1,'open_bale','bara'),ph('OPEN_B.JPG',S1,'open_bale','bara'),ph('OPEN_C.JPG',S1,'open_bale','bara'),
                ph('REB_A.JPG',S1,'rebale','press'),ph('REB_B.JPG',S1,'rebale','press'),ph('REB_C.JPG',S1,'rebale','press'),
                ph('OPEN_D.JPG',S1,'open_bale','bara'),ph('REB_D.JPG',S1,'rebale','press'),
                ph('YARD.JPG',S1,'goods_yard','press'),ph('YARD2.JPG',S1,'goods_yard','press'),ph('INSP.JPG',S1,'inspector','bara')];
  const row={groupKey:sc.key,ivNo:'EXAMPLE-IV-910',partial:'1',voNo:'X.00.00',packer:'example.test',plantJa:'テスト',
             ctList:sc.cts.map(c=>c.ct),workDates:sc.workDates.slice()};
  const rows=sc.cts.map((c,i)=>({no:i+1,item:'OCC',checked:c.checked}));
  const cts=sc.cts.map((c,i)=>({ctNo:c.ct,date:c.date,docRow:rows[i],photos:[],where:'test',seal:'',sealSrc:'',
                              slots:{empty:null,half:null,full:null,right_door:null,inspector:null,cotecna_seal:null},hasDate:{},reads:{}}));
  const need={};rows.forEach(r=>{need[r.item]=(need[r.item]||0)+r.checked;});
  const job={row,state:'run',issues:[],place:'テスト / Test',cts,doc:{rows},baling:{photos:photos.filter(p=>p.name!=='OPEN_D.JPG'&&p.name!=='REB_D.JPG'&&p.name!=='YARD2.JPG'),goods:[],insp:[],pairs:[]}};
  job.spare=photos.filter(p=>p.name==='OPEN_D.JPG'||p.name==='REB_D.JPG'||p.name==='YARD2.JPG');
  S.jobs[row.groupKey]=job;S.inspList=[row];
  const B=job.baling;
  const res=pairBales(B.photos,need);B.need=need;B.pairs=res.pairs;B.short=res.short;
  B.goods=B.photos.filter(p=>p.type==='goods_yard').slice(0,1);B.insp=B.photos.filter(p=>p.type==='inspector').slice(0,1);
  setBalingDates(job,row,rows,[]);
  B.photos.push(...job.spare);   /* 選び直し用の写真 (自動の組には入れない) */
  saveSealRecords=async function(){};   /* 保存はしない */
  document.getElementById('step2').classList.add('active','open');
  job.state=blocking(job).length?'ng':'ok';
  renderJob(job);
  return {pairs:B.pairs.length,issues:job.issues.map(i=>i.level+':'+i.text)};
}
"""

STATE = r"""
(key)=>{
  const j=S.jobs[key],B=j.baling,nm=p=>p?p.name:null;
  const sels=[...document.querySelectorAll('#jobs select.bdate')].map(s=>{const r=s.getBoundingClientRect();
    return {label:s.getAttribute('aria-label'),value:s.value,opts:[...s.options].map(o=>o.value),manual:s.classList.contains('manual'),
            inApp:!!s.closest('#app'),visible:r.width>0&&r.height>0&&getComputedStyle(s).visibility!=='hidden'};});
  return {pairs:B.pairs.map(x=>({open:nm(x.open),rebale:nm(x.rebale),date:x.date,manual:!!x.dateManual})),
          goods:B.goods.map(p=>[p.name,p.date]),insp:B.insp.map(p=>[p.name,p.date]),sels,
          sharpBtns:document.querySelectorAll('#jobs .pair .sharp-btn').length,
          caps:[...document.querySelectorAll('#jobs .pair .cap')].map(c=>c.textContent.trim())};
}
"""

# Word を作る (保存 · 通信は止める) · finalB64 を包んで 写真に入れる日付と順を記録
WORD = r"""
async (key)=>{
  const job=S.jobs[key];
  const got={},calls=[];
  const bv=buildVanDocx,bb=buildBalingDocx,fb=finalB64;
  buildVanDocx=function(){const r=bv.apply(this,arguments);got.van=r;return r;};
  buildBalingDocx=function(){const r=bb();got.baling=r;return r;};
  finalB64=async function(p,date,hasDate,sharp){calls.push([p.name,date]);return fb(p,date,hasDate,sharp);};
  await buildReports(job);
  buildVanDocx=bv;buildBalingDocx=bb;finalB64=fb;
  const pack=async z=>{if(!z)return null;const bl=(z instanceof Blob)?z:new Blob([z]);return Array.from(new Uint8Array(await bl.arrayBuffer()));};
  return {van:await pack(got.van),baling:await pack(got.baling),calls,built:(job.built||[]).map(d=>d.name)};
}
"""

TWO_DAYS = {'key': KEY, 'set': SET1, 'workDates': [D1, D2],
            'cts': [{'ct': 'TEST0000001', 'date': D1, 'checked': 2}, {'ct': 'TEST0000002', 'date': D2, 'checked': 1}]}
ONE_DAY = {'key': KEY, 'set': SET1, 'workDates': [D2],
           'cts': [{'ct': 'TEST0000001', 'date': D2, 'checked': 2}, {'ct': 'TEST0000002', 'date': D2, 'checked': 1}]}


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
    pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash") && typeof pairBales==="function"')
    pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
    return pg


def docx_parts(arr):
    if not arr:
        return {}
    z = zipfile.ZipFile(io.BytesIO(bytes(arr)))
    return {n: z.read(n) for n in sorted(z.namelist())}


def word_same(a, b):
    out = []
    for kind in ('van', 'baling'):
        pa, pb = docx_parts(a[kind]), docx_parts(b[kind])
        out.append((kind, bool(pa) and pa == pb, [n for n in sorted(set(pa) | set(pb)) if pa.get(n) != pb.get(n)][:3]))
    return out


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.23 を git から取り出せる', bool(old_src), OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_23.html'
    tmp.write_bytes(old_src)
    errors = []
    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)

        # ③ 選ばなければ Word = v15.23 (作業日 2 日 · 1 日)
        for label, sc in (('2 日', TWO_DAYS), ('1 日', ONE_DAY)):
            words = {}
            for ver, path in (('new', index_path), ('old', tmp)):
                pg = open_page(br, path, errors if ver == 'new' else [])
                pg.evaluate(FAKE, sc)
                words[ver] = pg.evaluate(WORD, KEY)
                pg.close()
            for kind, same, diff in word_same(words['new'], words['old']):
                check(f'③ 作業日 {label} · 選ばない: {kind} Word = v15.23 と 1 バイトも同じ', same, diff)
            check(f'③ 作業日 {label} · 写真に入れる日付と順 = v15.23 と同じ', words['new']['calls'] == words['old']['calls'], words['new']['calls'][:4])

        # ① 作業日 2 日 · セット 1 つ
        pg = open_page(br, index_path, errors)
        r0 = pg.evaluate(FAKE, TWO_DAYS)
        st = pg.evaluate(STATE, KEY)
        check('① 組 3 (検査数 3) ができる', r0['pairs'] == 3 and len(st['pairs']) == 3, st['pairs'])
        check('① 初めの日付 = 今の規則 (フォルダの日付 12-17) · 手動 0',
              [x['date'] for x in st['pairs']] == [D2] * 3 and not any(x['manual'] for x in st['pairs']), st['pairs'])
        check('① ヤード全景 · 検査員の初めの日付 = 12-17', st['goods'][0][1] == D2 and st['insp'][0][1] == D2, (st['goods'], st['insp']))
        check('① 日付の欄 5 つ (全景 · 検査員 · 組 3)', len(st['sels']) == 5, [s['label'] for s in st['sels']])
        check('① 欄の選択肢 = この件の作業日 2 日 · 初めの値 12-17',
              all(s['opts'] == [D1, D2] and s['value'] == D2 and not s['manual'] for s in st['sels']), st['sels'][:2])
        check('① 欄は #app の中で見える (D-19)', all(s['inApp'] and s['visible'] for s in st['sels']), st['sels'])
        # 組 #2 を 12-11 に (本当の選択操作)
        pg.evaluate("(k)=>{S.jobs[k].built=null;}", KEY)
        pg.select_option('select.bdate[aria-label="組 2 の日付"]', D1)
        # 選ぶと afterEdit が Word を作り直す — 終わるのを待つ (重ねて作らない)
        pg.wait_for_function("(k)=>S.jobs[k].built&&S.jobs[k].built.length", arg=KEY)
        st = pg.evaluate(STATE, KEY)
        check('① 組 #2 を選ぶ → #2 だけ 12-11 · 手動の印', [(x['date'], x['manual']) for x in st['pairs']] == [(D2, False), (D1, True), (D2, False)], st['pairs'])
        s2 = [s for s in st['sels'] if s['label'] == '組 2 の日付'][0]
        check('① 画面の欄も 12-11 · 手動の色 · 「手動」 の字', s2['value'] == D1 and s2['manual'] and '手動' in st['caps'][3], (s2, st['caps'][3]))
        check('⑥ 鮮明化ボタンは今まで通り (全景 · 検査員 · 組 3 × 2 = 8)', st['sharpBtns'] == 8, st['sharpBtns'])

        # ⑤ Word の順 · 写真に入れる日付
        w = pg.evaluate(WORD, KEY)
        bal = [c for c in w['calls'] if not c[0].startswith('CT')]
        order = [c for c in bal if c[0].startswith(('OPEN', 'REB'))]
        p2 = st['pairs'][1]
        check('⑤ Word の最初の組 = 12-11 を選んだ組 #2 (日付の順)', order[:2] == [[p2['open'], D1], [p2['rebale'], D1]], order[:2])
        check('⑤ ほかの組 = 12-17 · 元の順 (#1 → #3)', [c[1] for c in order[2:]] == [D2] * 4 and order[2][0] == st['pairs'][0]['open'], order[2:])
        check('⑤ BALING Word ができる', 'X.00.00-1_BALING.docx' in w['built'], w['built'])

        # ② 選び直し · 組を足す · 外す · ヤード全景
        pg.evaluate("(k)=>{openBalingPicker(k,'open',1);const i=PKB.list.findIndex(p=>p.name==='OPEN_D.JPG');pickBalingPhoto(i);}", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② 組 #2 の開梱を選び直しても 12-11 のまま', st['pairs'][1]['open'] == 'OPEN_D.JPG' and st['pairs'][1]['date'] == D1 and st['pairs'][1]['manual'], st['pairs'][1])
        pg.evaluate("(k)=>{addPair(k);closePicker();openBalingPicker(k,'rebale',3);const i=PKB.list.findIndex(p=>p.name==='REB_D.JPG');pickBalingPhoto(i);}", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② 組を足しても #2 = 12-11 · ほか = 自動の日付', len(st['pairs']) == 4 and st['pairs'][1]['date'] == D1 and st['pairs'][3]['rebale'] == 'REB_D.JPG'
              and [x['date'] for i, x in enumerate(st['pairs']) if i != 1 and i != 3] == [D2, D2], st['pairs'])
        pg.select_option('select.bdate[aria-label="Goods at Yard の日付"]', D1)
        pg.evaluate("(k)=>{openBalingPicker(k,'goods',0);const i=PKB.list.findIndex(p=>p.name==='YARD2.JPG');pickBalingPhoto(i);}", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② ヤード全景を 12-11 に → 写真を選び直しても 12-11 · 検査員は 12-17', st['goods'] == [['YARD2.JPG', D1]] and st['insp'][0][1] == D2, (st['goods'], st['insp']))
        pg.evaluate("(k)=>{openBalingPicker(k,'insp',0);const i=PKB.list.findIndex(p=>p.name==='YARD.JPG');pickBalingPhoto(i);}", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② 前のヤード全景の写真を検査員にしても 選んだ日付は移らない (12-17)', st['insp'] == [['YARD.JPG', D2]], st['insp'])
        pg.evaluate("(k)=>removePair(k,0)", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② 組 #1 を外す → 元の #2 (いま #1) = 12-11 のまま', st['pairs'][0]['open'] == 'OPEN_D.JPG' and st['pairs'][0]['date'] == D1, st['pairs'])
        pg.evaluate("(k)=>{const B=S.jobs[k].baling;B.pairs.splice(2,1);recheckBaling(S.jobs[k]);forceBaling(k);}", KEY)
        st = pg.evaluate(STATE, KEY)
        check('② 未完成のまま作成 (枠を作り直す) でも 12-11 のまま', any(x['open'] == 'OPEN_D.JPG' and x['date'] == D1 for x in st['pairs']), st['pairs'])
        pg.close()

        # ④ 作業日 1 日 → 欄なし
        pg = open_page(br, index_path, errors)
        pg.evaluate(FAKE, ONE_DAY)
        st = pg.evaluate(STATE, KEY)
        check('④ 作業日 1 日: 日付の欄 0 · 日付の文字は出る', not st['sels'] and all(D2 in c for c in st['caps']), st['caps'])
        pg.close()

        # ⑥ 使用済 (灰色) は今まで通り
        pg = open_page(br, index_path, errors)
        pg.evaluate(FAKE, TWO_DAYS)
        pg.select_option('select.bdate[aria-label="組 1 の日付"]', D1)
        g = pg.evaluate("(k)=>{openBalingPicker(k,'open',0);const r=[...document.querySelectorAll('#pickerGrid > div')].filter(d=>d.classList.contains('used')).length;closePicker();return r;}", KEY)
        check('⑥ 使用済 (灰色) = 全景 1 · 検査員 1 · 組 3 × 2 = 8 枚', g == 8, g)
        pg.close()
        br.close()

    check('ページのエラー 0', not errors, errors[:2])
    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
