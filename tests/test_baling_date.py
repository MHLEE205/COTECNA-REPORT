# -*- coding: utf-8 -*-
"""C-02 BALING の組 · 日付の試験 — v15.16 (REQ 0002 #1 「BAILING の中、日付が合わない」)
✦ Powered by LEENAI Automation System

原因 (v15.15 以前): pairBales が番号で組めなかった開梱 · 再梱包を、セット (作業日フォルダ _BALING/YYYYMMDD_…) を
混ぜて名前順で組んでいた · 組の日付は CHECK LIST の順の CT 作業日で、写真のフォルダの日付ではなかった。

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(example.test の値だけ · Graph / AI / 保存は通さない) で pairBales → 日付 → Word (buildReports) を動かす。
比べる相手 = v15.15 (git の 57bde69:index.html) · 同じ入力で 出力が同じ / 違うことを確かめる。

v15.17 (REQ 0005 「X.13.100569-P3_BALING の自動写真が反映されません」): v15.16 は組を「同じセット」(C-01 がメール 1 通ごとに
作るセット) の中だけで組んだので、FUJI のように同じ日にメールを何通かに分けて送る業者で 開梱 · 再梱包が別セットになり 組が 0 になった。
組の単位を 作業日 (セット名の先頭 8 桁 · pairKey) に直したことを ⑧ ~ ⑫ で確かめる (比べる相手 = v15.16 · b4b652f)。

使い方:  python tests/test_baling_date.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.15 を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import io
import json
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
OLD_REV = '57bde69'   # v15.15
OLD16_REV = 'b4b652f'   # v15.16

# 架空の 1 件を作り、pairBales → 日付 → (必要なら) Word まで動かして結果を返す
RUN = r"""
async (sc)=>{
  const mk=(w,h,c)=>{const cv=document.createElement('canvas');cv.width=w;cv.height=h;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,w,h);return cv.toDataURL('image/png').split(',')[1];};
  let n=0;
  const ph=(name,setName,type,extra)=>{n++;return Object.assign({id:'t'+n,name,setName,type,item:sc.item||'',zip:'',
    b64:mk(240,160,'hsl('+(n*37%360)+',60%,50%)'),hasDate:sc.hasDate===false?false:true},extra||{});};
  const photos=sc.photos.map(a=>ph(a[0],a[1],a[2]));
  const row={groupKey:'EXAMPLE-IV-'+sc.id+'::1',ivNo:'EXAMPLE-IV-'+sc.id,partial:'1',voNo:'X.00.00',packer:'example.test',plantJa:'テスト',
             ctList:sc.cts.map(c=>({ctNo:c.ct,date:c.date})),workDates:sc.workDates.slice()};
  const rows=sc.cts.map((c,i)=>({no:i+1,item:sc.item||'',checked:c.checked}));
  const cts=sc.cts.map((c,i)=>({ctNo:c.ct,date:c.date,docRow:rows[i],photos:[],where:'test',seal:'',sealSrc:'',
                              slots:{empty:null,half:null,full:null,right_door:null,inspector:null,cotecna_seal:null},hasDate:{},reads:{}}));
  const need={};rows.forEach(r=>{need[r.item]=(need[r.item]||0)+r.checked;});
  const job={row,state:'run',issues:[],place:'テスト / Test',cts,doc:{rows},baling:{photos,goods:[],insp:[],pairs:[]}};
  S.jobs[row.groupKey]=job;S.inspList=[row];
  const B=job.baling;
  const res=pairBales(B.photos,need);B.need=need;B.pairs=res.pairs;B.short=res.short;
  B.goods=photos.filter(p=>p.type==='goods_yard').slice(0,1);B.insp=photos.filter(p=>p.type==='inspector').slice(0,1);
  const docDates=sc.docDates||[];
  if(typeof setBalingDates==='function'){setBalingDates(job,row,rows,docDates);}
  else{ /* v15.15 の同じ処理 (prepareBaling の最後 · そのまま写し) */
    const dates=uniq(row.workDates.concat(docDates)).sort();
    const seqByItem={};
    rows.slice().sort((a,b)=>(a.no||0)-(b.no||0)).forEach(r=>{
      const c=job.cts.find(x=>x.docRow===r);
      for(let i=0;i<(r.checked||0);i++)(seqByItem[r.item||'']=seqByItem[r.item||'']||[]).push((c&&c.date)||'');
    });
    B.seqByItem=seqByItem;B.dates=dates;
    assignPairDates(B);
    B.goods.concat(B.insp).forEach(p=>{p.date=dates[0]||'';});
    if(B.pairs.some(x=>!x.date)||B.goods.concat(B.insp).some(p=>!p.date))addIssue(job,'red','BALING 写真の検査日が分かりません',{kind:'date'});
  }
  const nm=p=>p?p.setName+'/'+p.name:null;
  const out={pairs:B.pairs.map(x=>({open:nm(x.open),rebale:nm(x.rebale),date:x.date})),short:B.short,
             goods:B.goods.map(p=>p.date),insp:B.insp.map(p=>p.date),
             issues:job.issues.map(i=>i.level+':'+i.text)};
  if(sc.draftEmpty)B.pairs=[];   /* 担当者が組を全部消したあと (draftPairs が組を作る) */
  if(sc.draft){ /* 未完成のまま作る (draftPairs) の枠 */
    out.draft=draftPairs(B).map(x=>({open:nm(x.open),rebale:nm(x.rebale),date:x.date}));
  }
  if(sc.word){ /* Word を作る (保存 · 通信は止める) */
    const got={};
    const bv=buildVanDocx,bb=buildBalingDocx;
    buildVanDocx=function(){const r=bv();got.van=r;return r;};
    buildBalingDocx=function(){const r=bb();got.baling=r;return r;};
    saveSealRecords=async function(){};
    job.state='ok';
    document.getElementById('step2').classList.add('active','open');
    await buildReports(job);
    buildVanDocx=bv;buildBalingDocx=bb;
    const pack=async z=>{if(!z)return null;const bl=(z instanceof Blob)?z:new Blob([z]);return Array.from(new Uint8Array(await bl.arrayBuffer()));};
    out.word={van:await pack(got.van),baling:await pack(got.baling)};
  }
  return out;
}
"""

S1 = '20261130_EXAMPLE_P1'
S2 = '20261201_EXAMPLE_P1'
CT2 = [{'ct': 'TEST0000001', 'date': '2026-12-01', 'checked': 2}, {'ct': 'TEST0000002', 'date': '2026-11-30', 'checked': 2}]

F1 = '20261209_1420_ab12'   # FUJI 形: 同じ日のメール 3 通 (C-01 のセット名 = YYYYMMDD_HHMM_hash)
F2 = '20261209_2133_cd34'
F3 = '20261209_2134_ef56'
F4 = '20261210_0905_aa11'
F5 = '20261210_1130_bb22'

SCENARIOS = {
    # ① セット 2 つ · 番号なし · 各 開梱 2 · 再梱包 2 — CHECK LIST の順 (12-01 が先) はフォルダの日付と逆
    'two_sets': {'id': 'A', 'item': 'OCC', 'workDates': ['2026-11-30', '2026-12-01'], 'cts': CT2, 'photos': [
        ['OPEN_A.JPG', S1, 'open_bale'], ['OPEN_B.JPG', S1, 'open_bale'], ['REB_A.JPG', S1, 'rebale'], ['REB_B.JPG', S1, 'rebale'],
        ['OPEN_A.JPG', S2, 'open_bale'], ['OPEN_B.JPG', S2, 'open_bale'], ['REB_A.JPG', S2, 'rebale'], ['REB_B.JPG', S2, 'rebale'],
        ['YARD.JPG', S2, 'goods_yard'], ['INSP.JPG', S1, 'inspector']]},
    # ② 番号の合う組 (各セットの中で 1 · 2) — 組み方は v15.15 と同じ
    'numbered': {'id': 'B', 'item': 'OCC', 'workDates': ['2026-11-30', '2026-12-01'], 'cts': CT2, 'photos': [
        ['OPEN 1.JPG', S1, 'open_bale'], ['OPEN 2.JPG', S1, 'open_bale'], ['REB 2.JPG', S1, 'rebale'], ['REB 1.JPG', S1, 'rebale'],
        ['OPEN 1.JPG', S2, 'open_bale'], ['OPEN 2.JPG', S2, 'open_bale'], ['REB 1.JPG', S2, 'rebale'], ['REB 2.JPG', S2, 'rebale']]},
    # ③ セット名に日付なし (CT フォルダから来た写真) — 日付は v15.15 と同じ規則
    'no_date_set': {'id': 'C', 'item': 'OCC', 'workDates': ['2026-11-30', '2026-12-01'], 'cts': CT2, 'photos': [
        ['OPEN_A.JPG', 'TEST0000001', 'open_bale'], ['OPEN_B.JPG', 'TEST0000001', 'open_bale'],
        ['REB_A.JPG', 'TEST0000001', 'rebale'], ['REB_B.JPG', 'TEST0000001', 'rebale'],
        ['OPEN_C.JPG', 'TEST0000002', 'open_bale'], ['OPEN_D.JPG', 'TEST0000002', 'open_bale'],
        ['REB_C.JPG', 'TEST0000002', 'rebale'], ['REB_D.JPG', 'TEST0000002', 'rebale'],
        ['YARD.JPG', 'TEST0000002', 'goods_yard'], ['INSP.JPG', 'TEST0000001', 'inspector']]},
    # ④ フォルダの日付が作業日に無い — v15.15 の規則 + 黄
    'date_not_work': {'id': 'D', 'item': 'OCC', 'workDates': ['2026-11-30', '2026-12-01'], 'cts': CT2, 'photos': [
        ['OPEN_A.JPG', '20261205_EXAMPLE_P1', 'open_bale'], ['OPEN_B.JPG', '20261205_EXAMPLE_P1', 'open_bale'],
        ['REB_A.JPG', '20261205_EXAMPLE_P1', 'rebale'], ['REB_B.JPG', '20261205_EXAMPLE_P1', 'rebale'],
        ['OPEN_C.JPG', S1, 'open_bale'], ['OPEN_D.JPG', S1, 'open_bale'], ['REB_C.JPG', S1, 'rebale'], ['REB_D.JPG', S1, 'rebale'],
        ['YARD.JPG', '20261205_EXAMPLE_P1', 'goods_yard'], ['INSP.JPG', S1, 'inspector']]},
    # ⑤ セット 1 つの IV (作業日 1 日) — Word が v15.15 と 1 文字も違わない (日付を写真に入れる形 hasDate=false)
    'one_set_word': {'id': 'E', 'item': 'OCC', 'hasDate': False, 'word': True, 'workDates': ['2026-11-30'],
                     'cts': [{'ct': 'TEST0000001', 'date': '2026-11-30', 'checked': 2}, {'ct': 'TEST0000002', 'date': '2026-11-30', 'checked': 1}],
                     'photos': [['OPEN_A.JPG', S1, 'open_bale'], ['OPEN_B.JPG', S1, 'open_bale'], ['OPEN 3.JPG', S1, 'open_bale'],
                                ['REB_B.JPG', S1, 'rebale'], ['REB_A.JPG', S1, 'rebale'], ['REB 3.JPG', S1, 'rebale'],
                                ['YARD.JPG', S1, 'goods_yard'], ['INSP.JPG', S1, 'inspector']]},
    # ⑤-2 セット 1 つ · 名前に日付なし · 作業日 2 日 (CHECK LIST の順も日付順) — Word が v15.15 と同じ
    'one_set_nodate_word': {'id': 'F', 'item': 'OCC', 'hasDate': False, 'word': True, 'workDates': ['2026-11-30', '2026-12-01'],
                            'cts': [{'ct': 'TEST0000001', 'date': '2026-11-30', 'checked': 1}, {'ct': 'TEST0000002', 'date': '2026-12-01', 'checked': 1}],
                            'photos': [['OPEN_A.JPG', 'NOPARTIAL_SET', 'open_bale'], ['OPEN_B.JPG', 'NOPARTIAL_SET', 'open_bale'],
                                       ['REB_A.JPG', 'NOPARTIAL_SET', 'rebale'], ['REB_B.JPG', 'NOPARTIAL_SET', 'rebale'],
                                       ['YARD.JPG', 'NOPARTIAL_SET', 'goods_yard'], ['INSP.JPG', 'NOPARTIAL_SET', 'inspector']]},
    # ⑦ 2 セットで写真が足りない (未完成の枠) — 違うセットを同じ枠に入れない
    'draft_two_sets': {'id': 'G', 'item': 'OCC', 'draft': True, 'workDates': ['2026-11-30', '2026-12-01'],
                       'cts': [{'ct': 'TEST0000001', 'date': '2026-11-30', 'checked': 3}],
                       'photos': [['OPEN_A.JPG', S1, 'open_bale'], ['OPEN_B.JPG', S1, 'open_bale'], ['REB_A.JPG', S2, 'rebale'],
                                  ['OPEN_C.JPG', S2, 'open_bale'], ['REB_C.JPG', S1, 'rebale']]},
    # ⑧ FUJI の形 (REQ 0005): 同じ日にメール 3 通 = セット 3 つ · 開梱 3 (1420) · 再梱包 2 (2133) + 1 (2134) · 検査数 3
    'fuji_same_day': {'id': 'H', 'item': 'OCC', 'workDates': ['2026-12-09', '2026-12-10'],
                      'cts': [{'ct': 'TEST0000001', 'date': '2026-12-09', 'checked': 3}],
                      'photos': [['バラ１.jpg', F1, 'open_bale'], ['バラ2.jpg', F1, 'open_bale'], ['バラ3.jpg', F1, 'open_bale'],
                                 ['a81c.jpg', F2, 'rebale'], ['c2e9.jpg', F2, 'rebale'], ['e5d0.jpg', F3, 'rebale'],
                                 ['ベーラー.jpg', F1, 'goods_yard'], ['検査員.jpg', F1, 'inspector']]},
    # ⑧-2 番号の組: 同じセットの同じ番号が先 · 無ければ同じ日の別セットの同じ番号
    'fuji_numbered': {'id': 'L', 'item': 'OCC', 'workDates': ['2026-12-09'],
                      'cts': [{'ct': 'TEST0000001', 'date': '2026-12-09', 'checked': 2}],
                      'photos': [['OPEN 1.JPG', F1, 'open_bale'], ['OPEN 2.JPG', F1, 'open_bale'],
                                 ['REB 2.JPG', F2, 'rebale'], ['REB 1.JPG', F3, 'rebale'], ['REB 1.JPG', F1, 'rebale']]},
    # ⑨ 別の日のセット同士 (開梱 = 12-09 · 再梱包 = 12-10) — 今まで通り組まない
    'diff_day': {'id': 'I', 'item': 'OCC', 'workDates': ['2026-12-09', '2026-12-10'],
                 'cts': [{'ct': 'TEST0000001', 'date': '2026-12-09', 'checked': 2}],
                 'photos': [['OPEN_A.JPG', F1, 'open_bale'], ['OPEN_B.JPG', F2, 'open_bale'],
                            ['REB_A.JPG', F4, 'rebale'], ['REB_B.JPG', F4, 'rebale']]},
    # ⑩ CT フォルダ (日付の無いセット名) 同士 — 開梱 = CT1 · 再梱包 = CT2 は組まない
    'ct_cross': {'id': 'J', 'item': 'OCC', 'workDates': ['2026-12-09'],
                 'cts': [{'ct': 'TEST0000001', 'date': '2026-12-09', 'checked': 2}],
                 'photos': [['OPEN_A.JPG', 'TEST0000001', 'open_bale'], ['OPEN_B.JPG', 'TEST0000001', 'open_bale'],
                            ['REB_A.JPG', 'TEST0000002', 'rebale'], ['REB_B.JPG', 'TEST0000002', 'rebale']]},
    # ⑫ 未完成の枠 (担当者が組を消したあと) — 同じ日の別セットは同じ枠 · 別の日は入れない
    'draft_same_day': {'id': 'K', 'item': 'OCC', 'draft': True, 'draftEmpty': True, 'workDates': ['2026-12-09', '2026-12-10'],
                       'cts': [{'ct': 'TEST0000001', 'date': '2026-12-09', 'checked': 3}],
                       'photos': [['OPEN_A.JPG', F1, 'open_bale'], ['OPEN_B.JPG', F1, 'open_bale'], ['OPEN_C.JPG', F4, 'open_bale'],
                                  ['REB_A.JPG', F2, 'rebale'], ['REB_C.JPG', F5, 'rebale']]},
}


def run_page(index_path, names):
    out = {}
    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        for name in names:
            pg = br.new_page(viewport={'width': 1280, 'height': 900})
            errors = []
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
            r = pg.evaluate(RUN, SCENARIOS[name])
            r['errors'] = errors
            out[name] = r
            pg.close()
        br.close()
    return out


def docx_parts(arr):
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
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_15.html'
    tmp.write_bytes(old_src)
    names = list(SCENARIOS)
    new = run_page(index_path, names)
    old = run_page(tmp, names) if old_src else {}
    check('v15.15 を git から取り出せる', bool(old_src), OLD_REV)
    old16_src = subprocess.run(['git', '-C', str(repo), 'show', OLD16_REV + ':index.html'], capture_output=True).stdout
    tmp16 = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_16.html'
    tmp16.write_bytes(old16_src)
    old16 = run_page(tmp16, names) if old16_src else {}
    check('v15.16 を git から取り出せる', bool(old16_src), OLD16_REV)

    # ① セット 2 つ · 番号なし
    a = new['two_sets']
    same_set = all(x['open'] and x['rebale'] and x['open'].split('/')[0] == x['rebale'].split('/')[0] for x in a['pairs'])
    check('① 4 組とも 同じセットの開梱 · 再梱包', len(a['pairs']) == 4 and same_set, a['pairs'])
    check('① 組の日付 = 各フォルダの日付', all(x['date'] == ('2026-11-30' if x['open'].startswith(S1) else '2026-12-01') for x in a['pairs']),
          [(x['open'], x['date']) for x in a['pairs']])
    check('① 足りない組 0', not a['short'], a['short'])
    if old:
        o = old['two_sets']
        bad = [x for x in o['pairs'] if x['open'].split('/')[0] != x['rebale'].split('/')[0]
               or x['date'] != ('2026-11-30' if x['open'].startswith(S1) else '2026-12-01')]
        check('① (参考) v15.15 は同じ入力で セットが混ざる / 日付が合わない (直した症状の再現)', bool(bad), bad[:2])

    # ⑥ ヤード全景 · 検査員 = 写真のフォルダの日付
    check('⑥ ヤード全景 = 20261201 フォルダ → 2026-12-01', a['goods'] == ['2026-12-01'], a['goods'])
    check('⑥ 検査員 = 20261130 フォルダ → 2026-11-30', a['insp'] == ['2026-11-30'], a['insp'])

    # ② 番号の合う組 = v15.15 と同じ組
    b = new['numbered']
    pr = lambda r: [(x['open'], x['rebale']) for x in r['pairs']]
    if old:
        check('② 番号の合う組 = v15.15 と同じ組み方', pr(b) == pr(old['numbered']), pr(b))
    check('② 番号の合う組の日付 = 各フォルダの日付',
          all(x['date'] == ('2026-11-30' if x['open'].startswith(S1) else '2026-12-01') for x in b['pairs']), [x['date'] for x in b['pairs']])

    # ③ セット名に日付なし = v15.15 と同じ日付
    c = new['no_date_set']
    if old:
        oc = old['no_date_set']
        check('③ 日付なしセット: 組の日付 = v15.15 と同じ', [x['date'] for x in c['pairs']] == [x['date'] for x in oc['pairs']],
              [x['date'] for x in c['pairs']])
        check('③ 日付なしセット: ヤード全景 · 検査員 = v15.15 と同じ (最初の検査日)', c['goods'] == oc['goods'] and c['insp'] == oc['insp'],
              (c['goods'], c['insp']))
    check('③ CT フォルダ同士は混ぜない (同じ CT の中で組む)',
          all(x['open'].split('/')[0] == x['rebale'].split('/')[0] for x in c['pairs']), pr(c))
    check('③ 黄 (日付が作業日に無い) は出ない', not any('作業日にありません' in t for t in c['issues']), c['issues'])

    # ④ フォルダの日付が作業日に無い
    d = new['date_not_work']
    dd = {x['open'].split('/')[0]: x['date'] for x in d['pairs']}
    seq = ['2026-12-01', '2026-12-01', '2026-11-30', '2026-11-30']
    in1205 = [x for x in d['pairs'] if x['open'].startswith('20261205')]
    check('④ 作業日に無いフォルダの組 = CHECK LIST の順の日付 (v15.1 の規則)',
          all(x['date'] == seq[i] for i, x in enumerate(d['pairs']) if x['open'].startswith('20261205')) and len(in1205) == 2,
          [(x['open'], x['date']) for x in d['pairs']])
    check('④ 作業日にあるフォルダの組 = フォルダの日付', dd.get(S1) == '2026-11-30', dd)
    msg = 'yellow:BALING 20261205_EXAMPLE_P1 の日付 2026-12-05 が作業日にありません (CHECK LIST の順で日付を入れました)'
    check('④ 黄 1 行 (組)', d['issues'].count(msg) == 1, d['issues'])
    check('④ ヤード全景 (作業日に無いフォルダ) = 最初の検査日 + 黄',
          d['goods'] == ['2026-11-30'] and any('(最初の検査日を入れました)' in t for t in d['issues']), (d['goods'], d['issues']))
    check('④ 赤は出ない', not any(t.startswith('red:') for t in d['issues']), d['issues'])

    # ⑤ セット 1 つの IV: Word が v15.15 と同じ
    for k in ('one_set_word', 'one_set_nodate_word'):
        e = new[k]
        check(f'⑤ {k}: BALING Word ができる', bool(e.get('word', {}).get('baling')), '')
        if old:
            for kind in ('van', 'baling'):
                pa, pb = docx_parts(e['word'][kind]), docx_parts(old[k]['word'][kind])
                diff = [n for n in sorted(set(pa) | set(pb)) if pa.get(n) != pb.get(n)]
                check(f'⑤ {k}: {kind} Word の中身 (xml · 写真 {len(pa)} 部分) = v15.15 と同じ', pa and not diff, diff[:3])

    # ⑦ 未完成の枠 — 違うセットを同じ枠に入れない
    g = new['draft_two_sets']
    mixed = [x for x in g['draft'] if x['open'] and x['rebale'] and x['open'].split('/')[0] != x['rebale'].split('/')[0]]
    check('⑦ 未完成の枠: 違うセットの開梱 · 再梱包を同じ枠に入れない', not mixed and len(g['draft']) == 3, g['draft'])
    check('⑦ 組 (pairBales): 同じセットの 2 組だけ · 足りない 1', len(g['pairs']) == 2 and g['short'] == {'OCC': 1}, (g['pairs'], g['short']))

    # ⑧ FUJI の形 (REQ 0005)
    h = new['fuji_same_day']
    check('⑧ FUJI 形: 組 3 (同じ日の別セットの再梱包と組む)', len(h['pairs']) == 3 and all(x['open'] and x['rebale'] for x in h['pairs']), h['pairs'])
    check('⑧ FUJI 形: 足りない組 0 (組が足りません 0)', not h['short'], h['short'])
    check('⑧ FUJI 形: 組の日付 = 2026-12-09', [x['date'] for x in h['pairs']] == ['2026-12-09'] * 3, [x['date'] for x in h['pairs']])
    check('⑧ FUJI 形: 赤 0', not any(t.startswith('red:') for t in h['issues']), h['issues'])
    check('⑧ FUJI 形: 同じ写真を 2 回使わない', len({x['rebale'] for x in h['pairs']}) == 3 and len({x['open'] for x in h['pairs']}) == 3, h['pairs'])
    if old16:
        check('⑧ (参考) v15.16 は同じ入力で 組 0 · 足りない 3 (直した症状の再現)',
              not old16['fuji_same_day']['pairs'] and old16['fuji_same_day']['short'] == {'OCC': 3}, old16['fuji_same_day']['short'])

    h2 = new['fuji_numbered']
    check('⑧-2 番号の組: OPEN 1 = 同じセットの REB 1 · OPEN 2 = 同じ日の別セットの REB 2',
          pr(h2) == [(F1 + '/OPEN 1.JPG', F1 + '/REB 1.JPG'), (F1 + '/OPEN 2.JPG', F2 + '/REB 2.JPG')] and not h2['short'], pr(h2))

    # ⑨ 別の日のセット同士は組まない (① と同じ考え)
    i9 = new['diff_day']
    check('⑨ 別の日のセット同士: 組 0 · 足りない 2', not i9['pairs'] and i9['short'] == {'OCC': 2}, (i9['pairs'], i9['short']))

    # ⑩ CT フォルダ同士は混ぜない
    j10 = new['ct_cross']
    check('⑩ 別の CT フォルダ同士: 組 0 · 足りない 2', not j10['pairs'] and j10['short'] == {'OCC': 2}, (j10['pairs'], j10['short']))
    if old16:
        check('⑩ 日付なしセット (③): 組 = v15.16 と同じ', pr(new['no_date_set']) == pr(old16['no_date_set']), pr(new['no_date_set']))

    # ⑪ セット 1 つの IV: Word が v15.16 と同じ · 既存の場面の組も v15.16 と同じ
    if old16:
        for k in ('one_set_word', 'one_set_nodate_word'):
            for kind in ('van', 'baling'):
                pa, pb = docx_parts(new[k]['word'][kind]), docx_parts(old16[k]['word'][kind])
                diff = [n for n in sorted(set(pa) | set(pb)) if pa.get(n) != pb.get(n)]
                check(f'⑪ {k}: {kind} Word の中身 = v15.16 と 1 バイトも同じ', pa and not diff, diff[:3])
        for k in ('two_sets', 'numbered', 'no_date_set', 'date_not_work', 'draft_two_sets'):
            same = pr(new[k]) == pr(old16[k]) and [x['date'] for x in new[k]['pairs']] == [x['date'] for x in old16[k]['pairs']] \
                and new[k]['short'] == old16[k]['short'] and new[k].get('draft') == old16[k].get('draft')
            check(f'⑪ {k}: 組 · 日付 · 未完成の枠 = v15.16 と同じ (日が違うセット / CT フォルダ)', same, pr(new[k]))

    # ⑫ 未完成の枠も 同じ作業日どうし
    g12 = new['draft_same_day']
    day = lambda v: v.split('/')[0][:8]
    mixed = [x for x in g12['draft'] if x['open'] and x['rebale'] and day(x['open']) != day(x['rebale'])]
    full = [x for x in g12['draft'] if x['open'] and x['rebale']]
    check('⑫ 未完成の枠: 別の日を同じ枠に入れない', not mixed and len(g12['draft']) == 3, g12['draft'])
    check('⑫ 未完成の枠: 同じ日の別セット (12-09 1420 + 2133 · 12-10 0905 + 1130) を同じ枠に 2 つ', len(full) == 2, g12['draft'])
    if old16:
        check('⑫ (参考) v15.16 は 同じ日でもセットが違うと枠に入れない (組 0)',
              not [x for x in old16['draft_same_day']['draft'] if x['open'] and x['rebale']], old16['draft_same_day']['draft'])

    errs = [(k, v['errors']) for k, v in new.items() if v['errors']]
    check('ページのエラー 0', not errs, errs[:2])
    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
