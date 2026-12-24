# -*- coding: utf-8 -*-
"""C-02 リスト照会の行 = IV × Partial × 営業所 の試験 — v15.26 (REQ 0011)
✦ Powered by LEENAI Automation System

要望: 同じ IV · 同じ Partial に 営業所が 3 か所あるのに 一覧が 1 行 · CT 数が 3 か所の合計になる。
原因: fetchList の行のキーが IV::Partial だけで 営業所が入っていなかった (期間外の CT を補う所も同じ)。
直し: キー = IV::Partial::営業所GUID (営業所の無い CT = 空 = 営業所なしの 1 行)。

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で index.html を開き、
架空の COMPASS 応答 (EXAMPLE 番号 · TEST コンテナ · example.test の値だけ) を dvGet の代わりに返して fetchList を実際に動かす。
ログイン · COMPASS · Graph · AI · 保存は通さない (seal 記録の保存は 偽の grPutJson で中身だけ受け取る)。
  ① 1 IV · 1 Partial · 営業所 3 か所 → 3 行 · 行ごとに その営業所の CT だけ · CT 数が合う · 営業所名が合う
  ② 営業所 1 か所の IV → v15.25 (git HEAD~ の版) と同じ一覧 (キー以外の中身が同じ) · Word が 1 バイトも違わない
  ③ 期間外の CT も 自分の営業所の行へ (期間内に CT の無い営業所の CT は v15.25 と同じく足さない)
  ④ 営業所の無い CT → 営業所なしの行 (v15.25 と同じ 1 行の中身)
  ⑤ 行を選ぶ (チェック → selectedKeys) · 作り直し (rerunJob) · jobId · seal 記録 (キー iv|partial|ct · 営業所(JP) = その行) · 検査場所 (plantEnOf) が行で合う
  ⑥ 同じ Partial の別の営業所の行 (siblingRows) · 画面の外の要素 0 (#app の外の創作 0)

使い方:  python tests/test_plant_split.py [index.html のパス]
必要: Python Playwright と Chromium · git (前の版を取り出す) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ
"""
import os
import pathlib
import subprocess
import sys
import tempfile
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
INDEX = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')
OLD_REV = '00d9ae5'   # v15.25 (この直しの前)

# 架空の COMPASS — 営業所 GUID は 'plant-a' 等 · IV は EXAMPLE-IV-* · CT は TEST*******
FAKE = r"""
(cfg)=>{
  const P=(g,partial,plant,date,bkg)=>({crcf9_container_informationid:'id-'+g,crcf9_container_no:g,crcf9_partial_no:partial,
    crcf9_work_date:date+'T00:00:00Z',crcf9_seal_no:'',_crcf9_booking_id_value:bkg,_crcf9_purchase_contract_id_value:'pc-1',
    _crcf9_parker_plant_id_value:plant});
  const inPeriod=cfg.inPeriod.map(a=>P(...a));
  const extra=cfg.extra.map(a=>P(...a));
  const bkgs={'bkg-1':{cr49f_bookingid:'bkg-1',cr49f_invoice_no:'EXAMPLE-IV-1',cr49f_booking_no:'EXAMPLE-BKG-1',_cr49f_region_japan_id_value:'rg-1',_cr49f_sale_contract_id_value:'sc-1'},
              'bkg-2':{cr49f_bookingid:'bkg-2',cr49f_invoice_no:'EXAMPLE-IV-2',cr49f_booking_no:'EXAMPLE-BKG-2',_cr49f_region_japan_id_value:'rg-1',_cr49f_sale_contract_id_value:'sc-1'}};
  const plants={'plant-a':'テスト営業所A','plant-b':'テスト営業所B','plant-c':'テスト営業所C','plant-d':'テスト営業所D'};
  window.__dv=[];
  dvGet=async function(url){
    const u=decodeURIComponent(url);window.__dv.push(u);
    if(u.includes('crcf9_container_informations?')){
      const m=u.match(/_crcf9_booking_id_value eq ([\w-]+)/);
      if(m)return {value:inPeriod.concat(extra).filter(c=>c._crcf9_booking_id_value===m[1])};
      return {value:inPeriod};
    }
    let m=u.match(/cr49f_bookings\(([\w-]+)\)/);if(m)return bkgs[m[1]];
    if(u.includes('cr49f_purchase_contracts('))return {cr49f_purchase_contractid:'pc-1',_cr49f_packer_id_value:'pk-1'};
    if(u.includes('cr49f_packers('))return {cr49f_packer:'example.test'};
    if(u.includes('cr49f_sale_contracts('))return {cr49f_sale_contract_id:'sc-1',cr49f_sale_contract_no:'VO NO. X.00.01'};
    if(u.includes('cr49f_s_is?'))return {value:[]};
    if(u.includes('crcf9_region_japans('))return {crcf9_pol:'TEST'};
    m=u.match(/crcf9_packer_plants\(([\w-]+)\)/);if(m)return {crcf9_plant:plants[m[1]]||''};
    throw new Error('unexpected '+u);
  };
  grList=async function(){return null;};grListItem=async function(){return [];};grJsonPath=async function(){return null;};
  /* ログイン済みの扱い (共通の auth.status は写しを返すので getter を差し替える · トークンは使わない) */
  Object.defineProperty(LEENAI.auth,'status',{configurable:true,get(){return {dataverse:'ok',graph:'ok'};}});
  window.alert=function(m){window.__alert=m;};
  document.getElementById('dateFrom').value='2026-01-01';document.getElementById('dateTo').value='2026-01-31';
}
"""

FETCH = r"""
async ()=>{
  await fetchList();
  return {alert:window.__alert||'',status:LEENAI.auth.status.dataverse,
    rows:S.inspList.map(r=>({groupKey:r.groupKey,ivNo:r.ivNo,partial:r.partial,plantGuid:r.plantGuid,plantJa:r.plantJa,voNo:r.voNo,bkgNo:r.bkgNo,
      packer:r.packer,pol:r.pol,workDates:r.workDates.slice(),cts:r.ctList.map(c=>c.ctNo),dates:r.ctList.map(c=>c.date),noCt:r.noCtIds.length})),
    log:document.getElementById('fetchLog').textContent,
    table:[...document.querySelectorAll('#listBody tr')].map(tr=>tr.textContent.replace(/\s+/g,' ').trim()),
    keys:[...document.querySelectorAll('.row-chk')].map(c=>c.dataset.key)};
}
"""

# 3 か所 · 期間外の CT · 営業所なしの CT
CFG_MULTI = {
    'inPeriod': [
        ['TEST0000001', '1', 'plant-a', '2026-01-10', 'bkg-1'],
        ['TEST0000002', '1', 'plant-a', '2026-01-11', 'bkg-1'],
        ['TEST0000003', '1', 'plant-b', '2026-01-10', 'bkg-1'],
        ['TEST0000004', '1', 'plant-c', '2026-01-12', 'bkg-1'],
        ['TEST0000005', '1', '', '2026-01-12', 'bkg-1'],
    ],
    'extra': [
        ['TEST0000006', '1', 'plant-b', '2026-02-05', 'bkg-1'],   # 期間外 · 営業所B の行へ
        ['TEST0000007', '1', 'plant-d', '2026-02-06', 'bkg-1'],   # 期間外 · 期間内に CT の無い営業所 → 足さない
    ],
}
# 営業所 1 か所 (v15.25 と同じになるはず)
CFG_ONE = {
    'inPeriod': [
        ['TEST0000011', '2', 'plant-a', '2026-01-10', 'bkg-2'],
        ['TEST0000012', '2', 'plant-a', '2026-01-11', 'bkg-2'],
        ['TEST0000013', '3', 'plant-a', '2026-01-12', 'bkg-2'],
    ],
    'extra': [['TEST0000014', '2', 'plant-a', '2026-02-01', 'bkg-2']],
}
# 営業所の無い CT だけ
CFG_NOPLANT = {
    'inPeriod': [['TEST0000021', '1', '', '2026-01-10', 'bkg-1'], ['TEST0000022', '1', '', '2026-01-11', 'bkg-1']],
    'extra': [],
}

# 行を選ぶ · 作り直し · seal 記録 · jobId
OPS = r"""
async ()=>{
  const out={};
  document.querySelectorAll('.row-chk').forEach(c=>{c.checked=true;});onChkChange();
  out.selected=S.selectedKeys.slice();
  out.btn=document.getElementById('proceedBtn').textContent;
  out.jobIds=S.inspList.map(r=>jobId({row:r}));
  out.sib=S.inspList.map(r=>siblingRows(r).map(x=>x.plantJa).sort());
  /* 作り直し: runJob を差し替えて 受け取った行を見る */
  const got=[];const orig=runJob;
  runJob=async function(row){got.push(row.groupKey);};
  for(const r of S.inspList)await rerunJob(r.groupKey);
  runJob=orig;out.rerun=got;
  /* seal 記録: 読み込み · 保存を偽物に (中身だけ受け取る) */
  const puts=[];
  /* 偽の保存先: 前に保存した中身を読み直す (v15.22 の 「件数が減ったら保存しない」 を通るように) */
  let store={records:{}};
  loadSealMaster=async function(){return JSON.parse(JSON.stringify(store));};
  grPutJson=async function(path,data){store=JSON.parse(JSON.stringify(data));puts.push(JSON.parse(JSON.stringify(data)));};
  for(const r of S.inspList){
    const job={row:r,cts:r.ctList.map(c=>({ctNo:c.ctNo,seal:'SEAL-'+c.ctNo,date:c.date})),place:'example.test / '+(r.plantJa||'—')};
    await saveSealRecords(job);
  }
  /* 検査場所 (営業所の英語名) = その行の営業所 (seal 記録の 営業所(JP) → 営業所(EN) から) */
  out.place=[];for(const r of S.inspList)out.place.push([r.plantJa,await plantEnOf(r.plantJa)]);
  out.seal=puts.map(m=>({key:m.key,records:Object.entries(m.records).map(([k,v])=>[k,v.iv_no,v.partial,v.ct_no,v.plant_jp,v.plant_en])}));
  return out;
}
"""

# 営業所 1 か所の件で Word を作る (test_van_split と同じ作り方)
WORD = r"""
async ()=>{
  const mk=(c)=>{const cv=document.createElement('canvas');cv.width=60;cv.height=45;const x=cv.getContext('2d');x.fillStyle=c;x.fillRect(0,0,60,45);return cv.toDataURL('image/png');};
  let k=0;
  const ph=(id,name,extra)=>{k++;const u=mk('hsl('+(k*37%360)+',60%,50%)');return Object.assign({id,name,thumb:u,b64:u.split(',')[1],hasDate:true},extra||{});};
  const row=S.inspList[0];
  const cts=row.ctList.map((c,i)=>{const cp=[ph('c'+i+'a','A.JPG'),ph('c'+i+'b','B.JPG')];
    return {ctNo:c.ctNo,date:c.date,photos:cp,where:'test',seal:'SEAL'+i,sealSrc:'',slots:{empty:cp[0],half:cp[1],full:null,right_door:null,inspector:null,cotecna_seal:null},
      hasDate:{empty:true,half:true,full:true,right_door:true,inspector:true,cotecna_seal:true},reads:{}};});
  const bp=[ph('b1','YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:'2026-01-10'}),
            ph('b2','INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:'2026-01-10'}),
            ph('b3','OPEN 1.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b4','REB 1.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'})];
  const job={row,state:'ok',issues:[],place:'example.test / Test',cts,
    baling:{photos:bp,need:{'OCC':1},short:{},goods:[bp[0]],insp:[bp[1]],
            pairs:[{open:bp[2],rebale:bp[3],item:'OCC',num:1,date:'2026-01-10'}],dates:['2026-01-10'],seqByItem:{}}};
  S.jobs={};S.jobs[row.groupKey]=job;
  saveSealRecords=async function(){};
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  await buildReports(job);
  const files=[];
  for(const d of (job.built||[])){const b=await (await fetch(d.url)).arrayBuffer();files.push({name:d.name,bytes:Array.from(new Uint8Array(b))});}
  return files;
}
"""

OUTSIDE = r"""
()=>[...document.body.children].filter(e=>e.id!=='app'&&!['SCRIPT','STYLE','LINK','NOSCRIPT','TEMPLATE'].includes(e.tagName)
  &&!/^ln-|^leenai|^LEENAI/i.test(e.id||'')&&getComputedStyle(e).display!=='none').map(e=>e.tagName+'#'+e.id)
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
    pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash") && typeof fetchList==="function"')
    pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
    return pg


def fetch(br, index_path, cfg, errors, more=None):
    pg = open_page(br, index_path, errors)
    pg.evaluate(FAKE, cfg)
    r = pg.evaluate(FETCH)
    if more:
        r['more'] = pg.evaluate(more)
    r['outside'] = pg.evaluate(OUTSIDE)
    pg.close()
    return r


def strip_key(rows):
    return [{k: v for k, v in r.items() if k != 'groupKey'} for r in rows]


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.25 を git から取り出せる', bool(old_src) and b"version:'15.25'" in old_src, OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_25.html'
    tmp.write_bytes(old_src)

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errs = []

        # ① ③ ④ ⑤ ⑥ 3 か所
        nw = fetch(br, index_path, CFG_MULTI, errs, OPS)
        check('fetchList が動く (COMPASS ログイン扱い · alert 0)', nw['status'] == 'ok' and not nw['alert'], nw['alert'])
        rows = {r['plantJa']: r for r in nw['rows']}
        check('① 3 か所 + 営業所なし = 4 行', len(nw['rows']) == 4, [(r['plantJa'], r['cts']) for r in nw['rows']])
        check('① 営業所A の行 = A の CT 2 本だけ', rows.get('テスト営業所A', {}).get('cts') == ['TEST0000001', 'TEST0000002'])
        check('① 営業所C の行 = C の CT 1 本だけ', rows.get('テスト営業所C', {}).get('cts') == ['TEST0000004'])
        check('① 行のキー = IV::Partial::営業所GUID',
              sorted(r['groupKey'] for r in nw['rows']) == sorted(['EXAMPLE-IV-1::1::plant-a', 'EXAMPLE-IV-1::1::plant-b', 'EXAMPLE-IV-1::1::plant-c', 'EXAMPLE-IV-1::1::']))
        check('① 画面の表 = 4 行 · 営業所名が出る', len(nw['table']) == 4 and all(any(n in t for t in nw['table']) for n in ('テスト営業所A', 'テスト営業所B', 'テスト営業所C')), nw['table'])
        check('① 画面のチェックの data-key = 行のキー', nw['keys'] == [r['groupKey'] for r in nw['rows']])
        check('① ログ = 4 件 (IV × Partial × 営業所)', '4 件 (IV × Partial × 営業所)' in nw['log'], nw['log'][-80:])
        check('③ 期間外の CT (営業所B) = 営業所B の行へ', rows.get('テスト営業所B', {}).get('cts') == ['TEST0000003', 'TEST0000006']
              and rows['テスト営業所B']['workDates'] == ['2026-01-10', '2026-02-05'])
        check('③ 期間内に CT の無い営業所 (D) の期間外 CT は足さない (v15.25 の Partial と同じ扱い)',
              'テスト営業所D' not in rows and not any('TEST0000007' in r['cts'] for r in nw['rows']))
        check('④ 営業所の無い CT = 営業所なしの行 (営業所名 空)', rows.get('', {}).get('cts') == ['TEST0000005'] and rows[''].get('plantGuid') == '')
        m = nw['more']
        check('⑤ 全部チェック → selectedKeys = 4 行のキー', sorted(m['selected']) == sorted(r['groupKey'] for r in nw['rows']), m['btn'])
        check('⑤ jobId が行ごとに別', len(set(m['jobIds'])) == 4, m['jobIds'])
        check('⑤ 作り直し (rerunJob) = 押した行のキーで その行', m['rerun'] == [r['groupKey'] for r in nw['rows']])
        seal_ok = len(m['seal']) == 4 and all(s['key'] == 'iv_no|partial|ct_no' for s in m['seal'])
        recs = {rec[0]: rec for s in m['seal'] for rec in s['records']}
        check('⑤ seal 記録の形 = 今まで通り (key iv_no|partial|ct_no · 1 行 1 回)', seal_ok, [s['key'] for s in m['seal']])
        check('⑤ seal 記録のキー = IV|Partial|CT · 営業所(JP) = その CT の営業所',
              recs.get('EXAMPLE-IV-1|1|TEST0000001', [None] * 6)[4] == 'テスト営業所A'
              and recs.get('EXAMPLE-IV-1|1|TEST0000003', [None] * 6)[4] == 'テスト営業所B'
              and recs.get('EXAMPLE-IV-1|1|TEST0000004', [None] * 6)[4] == 'テスト営業所C'
              and recs.get('EXAMPLE-IV-1|1|TEST0000004', [None] * 6)[5] == 'テスト営業所C', recs)
        check('⑤ 検査場所 plantEnOf = その行の営業所の英語名 (営業所なしの行 = 空)',
              all((en == ja) if ja else en == '' for ja, en in m['place']), m['place'])
        check('⑥ siblingRows = 同じ IV · Partial の ほかの営業所の行', m['sib'][0] == sorted(r['plantJa'] for r in nw['rows'][1:]) and all(len(s) == 3 for s in m['sib']), m['sib'])
        check('⑥ #app の外に見える要素 0', not nw['outside'], nw['outside'])

        # v15.25 は同じデータで 1 行 (原因の再現)
        od = fetch(br, tmp, CFG_MULTI, errs)
        check('原因の再現: v15.25 は 同じデータで 1 行 · CT 7 本 (3 か所 + 営業所なし + 期間外 2 本の合計) · 営業所 = 最初の CT の営業所',
              len(od['rows']) == 1 and od['rows'][0]['plantJa'] == 'テスト営業所A' and len(od['rows'][0]['cts']) == 7,
              [(r['plantJa'], len(r['cts'])) for r in od['rows']])

        # ② 営業所 1 か所 → v15.25 と同じ
        n1 = fetch(br, index_path, CFG_ONE, errs)
        o1 = fetch(br, tmp, CFG_ONE, errs)
        check('② 営業所 1 か所: 行の中身 (キー以外) = v15.25 と同じ', strip_key(n1['rows']) == strip_key(o1['rows']), (n1['rows'], o1['rows']))
        check('② 営業所 1 か所: 画面の表の文字 = v15.25 と同じ', n1['table'] == o1['table'])
        check('② 営業所 1 か所: キー = v15.25 のキー + ::営業所', [r['groupKey'] for r in n1['rows']] == [r['groupKey'] + '::plant-a' for r in o1['rows']])

        # ② Word のバイト
        def word(path):
            pg = open_page(br, path, errs)
            pg.evaluate(FAKE, CFG_ONE)
            pg.evaluate(FETCH)
            f = pg.evaluate(WORD)
            pg.close()
            return f
        wn, wo = word(index_path), word(tmp)
        check('② 営業所 1 か所: Word のファイル名 = v15.25 と同じ', [f['name'] for f in wn] == [f['name'] for f in wo] and len(wn) == 2, [f['name'] for f in wn])
        check('② 営業所 1 か所: Word (VAN · BALING) = v15.25 と 1 バイトも違わない',
              len(wn) == len(wo) and all(a['bytes'] == b['bytes'] for a, b in zip(wn, wo)))

        # ④ 営業所なしだけ → v15.25 と同じ 1 行
        n0 = fetch(br, index_path, CFG_NOPLANT, errs)
        o0 = fetch(br, tmp, CFG_NOPLANT, errs)
        check('④ 営業所の無い CT だけ: 1 行 · 中身 = v15.25 と同じ', len(n0['rows']) == 1 and strip_key(n0['rows']) == strip_key(o0['rows']))

        check('画面のエラー 0', not errs, errs[:3])
        br.close()

    ng = [n for n, ok in results if not ok]
    print(f'\n{len(results) - len(ng)}/{len(results)} PASS')
    return 0 if not ng else 1


if __name__ == '__main__':
    sys.exit(main(INDEX))
