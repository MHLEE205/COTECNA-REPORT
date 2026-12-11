# -*- coding: utf-8 -*-
"""C-02 BALING の組 · 日付の試験 — v15.16 (REQ 0002 #1 「BAILING の中、日付が合わない」)
✦ Powered by LEENAI Automation System

原因 (v15.15 以前): pairBales が番号で組めなかった開梱 · 再梱包を、セット (作業日フォルダ _BALING/YYYYMMDD_…) を
混ぜて名前順で組んでいた · 組の日付は CHECK LIST の順の CT 作業日で、写真のフォルダの日付ではなかった。

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、架空の 1 件
(example.test の値だけ · Graph / AI / 保存は通さない) で pairBales → 日付 → Word (buildReports) を動かす。
比べる相手 = v15.15 (git の 57bde69:index.html) · 同じ入力で 出力が同じ / 違うことを確かめる。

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

    errs = [(k, v['errors']) for k, v in new.items() if v['errors']]
    check('ページのエラー 0', not errs, errs[:2])
    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
