# -*- coding: utf-8 -*-
"""C-02 写真の日付が入らない (「分からない」を「日付あり」と見ていた) の試験 — v15.27 (REQ 0010)
✦ Powered by LEENAI Automation System

要望 (要旨): BALING を作ったら 写真の右下に日付が無い。
原因: 写真に日付の文字があるか (hasDate) の「分からない」を v15.26 までは「ある」(true) にしていた → finalB64 が日付を入れない。
  穴 1 BALING の AI の答えがずれた組 · AI 分類の失敗 → null → true (prepareBaling)
  穴 2 検査番号の無いセット (unsure) = 初めから true
  穴 3 人が選んだ BALING 写真 (CT フォルダの写真 · PC の写真) = null → true (pickBalingPhoto)
  穴 4 人が選んだ VAN 写真 = いつも true (pickPhoto)
  穴 5 AI が has_date を返さない (undefined) → true (classifyVan · classifyBaling)
  穴 6 入れる日付が分からない (date 無し) → 黙って日付なし
直し方: true / false / null の 3 つ · 作る前に 使う写真の null だけ AI に聞き直す · それでも分からなければ入れる (黄) ·
        写真ごとに「日付 自動 / 入れる / 入れない」· 日付が分からない写真は赤。

本物の LEENAI_COMMON を読み込んだ状態で index.html (v15.27) と v15.26 (git d25f6be) を開き、架空の件 (example.test の値 ·
架空の番号だけ · ログイン · Graph · 保存は通さない · AI は架空の関数) と 架空の写真 (canvas) で確かめる。
  ① 穴 1 ~ 6: v15.26 で日付が入らないことを先に再現 → v15.27 で入る (6 = 赤で止まる)
  ② AI が true の写真 = 日付を二度入れない · Word が v15.26 と 1 バイトも同じ · 聞き直しなし
  ③ AI が false の写真 = 今まで通り入れる · Word が v15.26 と 1 バイトも同じ
  ④ ボタン 3 つの値 (自動 → 入れる → 入れない → 自動) · 写真を選び直すと 自動 · #app の中で見える · 写真選びは開かない
  ⑤ 聞き直しの失敗 → 入れる + 黄 · 聞き直しで true → 入れない · 聞き直すのは使う写真の null だけ (1 回)
  ⑥ 入れる日付が分からない → 赤 (レポートを作らない) · 「確認した」で作る
  ⑦ 組の日付を選び直す (v15.24) → 写真の日付の文字も変わる
  ⑧ 鮮明化 ON → 鮮明化 → 日付 の順のまま
  ⑨ VAN 16 台 → 10 · 6 · 写真選びの 使用済 (灰色) はそのまま

使い方:  python tests/test_date_unknown.py [index.html のパス]
必要: Python Playwright と Chromium · git (v15.26 を取り出す) · ネット (共通ファイルを読むだけ)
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
OLD_REV = 'd25f6be'   # v15.26
KEY = 'EXAMPLE-IV-920::1'
SLOTS = ['empty', 'half', 'full', 'right_door', 'inspector', 'cotecna_seal']
D1, D2 = '2026-01-01', '2026-01-02'
SET1 = '20260101_0900_aa11'

MAKE = r"""
(n)=>{
  const out=[];
  for(let i=0;i<n;i++){
    const cv=document.createElement('canvas');cv.width=480;cv.height=360;const x=cv.getContext('2d');
    x.fillStyle='hsl('+(i*41%360)+',40%,45%)';x.fillRect(0,0,480,360);
    x.fillStyle='#ddd';x.font='bold 40px Arial';x.fillText('TEST '+i,30,160);
    out.push(cv.toDataURL('image/jpeg',0.9).split(',')[1]);
  }
  return out;
}
"""

# 架空の AI: 答え方を __ai.fn で決める · 呼ばれた回数と写真の数を残す
AI = r"""
()=>{
  window.__ai={calls:[],fn:null};
  callAI=async function(content,max){
    const txt=content.filter(c=>c.type==='text').map(c=>c.text).join('\n');
    const ids=[...txt.matchAll(/\[(F\d+) \| ([^|]*?) \|/g)].map(m=>({id:m[1],file:m[2].split('/').pop()}));
    const kind=/撮影日付の文字 \(カメラが/.test(txt)?'date':/全部選んで/.test(txt)?'find':/6 枠/.test(txt)?'van':'baling';
    __ai.calls.push({kind,n:ids.length,files:ids.map(x=>x.file)});
    if(!__ai.fn)throw new Error('AI なし (試験)');
    return __ai.fn(kind,ids,txt);
  };
  return true;
}
"""

# 架空の件: CT nCt 本 + BALING (全景 · 検査員 · 組 1) — 日付の有無 (hd) は試験ごとに入れる
FAKE = r"""
([jp,nCt,hd,dates])=>{
  let n=0;
  const ph=(id,name,extra)=>{const b=jp[n%jp.length];n++;return Object.assign({id,name,thumb:'data:image/jpeg;base64,'+b,b64:b},extra||{});};
  const cts=[];
  for(let k=1;k<=nCt;k++){
    const no=String(k).padStart(7,'0');
    const cp=[1,2,3,4,5,6,7].map(i=>ph('c'+k+'_'+i,'CT'+k+'_'+i+'.JPG'));
    const h={};['empty','half','full','right_door','inspector','cotecna_seal'].forEach((s,i)=>{h[s]=hd.van[i];if(hd.van[i]!==undefined)cp[i].hasDate=hd.van[i];});
    cts.push({ctNo:'TEST'+no,date:dates[0],photos:cp,where:'test',seal:'JP-0000'+String(k).padStart(3,'0'),sealSrc:'',
      slots:{empty:cp[0],half:cp[1],full:cp[2],right_door:cp[3],inspector:cp[4],cotecna_seal:cp[5]},hasDate:h,reads:{},
      sharp:{right_door:false,cotecna_seal:false}});
  }
  const bp=[ph('b1','YARD.JPG',{setName:'20260101_0900_aa11',type:'goods_yard',zip:'press',date:dates[0]}),
            ph('b2','INSP.JPG',{setName:'20260101_0900_aa11',type:'inspector',zip:'bara',date:dates[0]}),
            ph('b3','OPEN 1.JPG',{setName:'20260101_0900_aa11',type:'open_bale',zip:'bara'}),
            ph('b4','REB 1.JPG',{setName:'20260101_0900_aa11',type:'rebale',zip:'press'}),
            ph('b5','SPARE.JPG',{setName:'TEST0000001',type:'other'})];
  bp.forEach((p,i)=>{if(i<4&&hd.bal[i]!==undefined)p.hasDate=hd.bal[i];});
  const row={groupKey:'EXAMPLE-IV-920::1',ivNo:'EXAMPLE-IV-920',partial:'1',voNo:'X.00.00',packer:'example.test',
             plantJa:'テスト',ctList:cts.map(c=>c.ctNo),workDates:dates.slice()};
  const job={row,state:'ok',issues:[],place:'テスト / Test',cts,
    baling:{photos:bp,need:{'OCC':1},short:{},goods:[bp[0]],insp:[bp[1]],
            pairs:[{open:bp[2],rebale:bp[3],item:'OCC',num:1,date:dates[0]}],dates:dates.slice(),seqByItem:{}}};
  S.jobs[row.groupKey]=job; S.inspList=[row];
  saveSealRecords=async function(){};
  document.getElementById('step2').classList.add('active','open');
  renderJob(job);
  return true;
}
"""

WORD = r"""
async ()=>{
  const job=S.jobs['EXAMPLE-IV-920::1'];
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
          issues:job.issues.map(i=>({l:i.level,t:i.text,k:i.kind||'',ack:i.ack,id:i.id}))};
}
"""

# 写真の元 · 日付を入れた形 (p は job の中の写真を返す式)
FORMS = r"""
async ([expr,date,sharp])=>{
  const job=S.jobs['EXAMPLE-IV-920::1'];const p=eval(expr);
  const src=sharp?await enhancePhoto(p.b64):p.b64;
  return {raw:src,stamped:await stampDate(src,date)};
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
    pg.evaluate(AI)
    return pg


def parts(arr):
    if not arr:
        return {}
    z = zipfile.ZipFile(io.BytesIO(bytes(arr)))
    return {n: z.read(n) for n in sorted(z.namelist())}


def b(x):
    return base64.b64decode(x)


# 写真 1 枚を Word で見る: 'raw' (日付なし) · 'stamped' (日付あり) · 'other'
def which(pg, word, where, expr, date, sharp=False):
    if where.startswith('van:'):
        med = parts(word['van'][0]).get('word/media/van_1_' + where[4:] + '.jpg')
    else:
        pb = parts(word['baling'])
        f = pg.evaluate(FORMS, [expr, date, sharp])
        meds = [v for k, v in pb.items() if k.startswith('word/media/')]
        return 'stamped' if b(f['stamped']) in meds else 'raw' if b(f['raw']) in meds else 'none'
    f = pg.evaluate(FORMS, [expr, date, sharp])
    if med is None:
        return 'none'
    return 'stamped' if med == b(f['stamped']) else 'raw' if med == b(f['raw']) else 'other'


def main(index_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok)))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail != '' else ''))

    repo = HERE.parent
    old_src = subprocess.run(['git', '-C', str(repo), 'show', OLD_REV + ':index.html'], capture_output=True).stdout
    check('v15.26 を git から取り出せる', b'15.26' in old_src, OLD_REV)
    tmp = pathlib.Path(tempfile.mkdtemp()) / 'index_v15_26.html'
    tmp.write_bytes(old_src)

    T6 = [True] * 6
    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        errors, errs_old = [], []
        pg = open_page(br, index_path, errors)
        og = open_page(br, tmp, errs_old)
        check('v15.27 の関数がある (triDate · settleDates · askHasDate · toggleDate · toggleBalDate)',
              pg.evaluate("()=>['triDate','settleDates','askHasDate','toggleDate','toggleBalDate','dateBtn'].every(f=>typeof window[f]==='function')"))
        check('版 = 15.27 以上 (v15.28 から: 次の版でも通る)', pg.evaluate("()=>{const m=document.documentElement.outerHTML.match(/version:'15\\.(\\d+)'/);return !!m&&+m[1]>=27;}"))
        jp = pg.evaluate(MAKE, 8)

        def both(fn):
            return fn(og), fn(pg)

        # ── 穴 5: classifyVan が has_date を返さない ──
        VAN_NOHD = r"""
        async (jp)=>{
          __ai.fn=(k,ids,txt)=>JSON.stringify({slots:{empty:1,half:2,full:3,right_door:4,inspector:5,cotecna_seal:6},seal_read:null,ct_read:null,board_read:null,baling:[],note:''});
          const c={ctNo:'TEST0000001',docSeal:'',photos:jp.slice(0,6).map((b,i)=>({id:'v'+i,name:'V'+i+'.JPG',ai:b,b64:b}))};
          const r=await classifyVan(c,'X.00.00','1');
          __ai.fn=(k,ids,txt)=>JSON.stringify({slots:{empty:1,half:2,full:3,right_door:4,inspector:5,cotecna_seal:6},has_date:{empty:true,half:false,full:'yes'},baling:[]});
          const r2=await classifyVan(c,'X.00.00','1');
          return [r.hasDate,r2.hasDate];
        }"""
        o, n = both(lambda g: g.evaluate(VAN_NOHD, jp))
        check('① 穴 5 (VAN): v15.26 = has_date 無しでも 全部 true (日付が入らない) を再現', list(o[0].values()) == T6, o[0])
        check('① 穴 5 (VAN): v15.27 = 答え無し → null · true / false はそのまま · true/false 以外 → null',
              list(n[0].values()) == [None] * 6 and [n[1][s] for s in SLOTS] == [True, False, None, None, None, None], n)

        # ── 穴 1 · 2 · 5: prepareBaling (AI の答えがずれた組 · 失敗 · 答え無し · 検査番号の無いセット) ──
        PREP = r"""
        async ([jp,mode])=>{
          const blobOf=b=>new Blob([Uint8Array.from(atob(b),c=>c.charCodeAt(0))],{type:'image/jpeg'});
          const sets=mode==='unsure'?{S1:{name:'20260101_0900_aa11'}}:{S1:{name:'20260101_0900_aa11'}};
          grListItem=async id=>{
            if(id==='BF')return [{id:'S1',name:'20260101_0900_aa11',folder:{}}];
            if(id==='S1')return ['YARD 1.JPG','INSP 1.JPG','OPEN 1.JPG','REB 1.JPG'].map((nm,i)=>({id:'q'+i,name:nm,file:{}}));
            return [];
          };
          grBlob=async id=>blobOf(jp[+id.slice(1)]);
          const row={groupKey:'EXAMPLE-IV-921::1',ivNo:'EXAMPLE-IV-921',partial:'1',voNo:'X.00.00',packer:'example.test',plantJa:'テスト',ctList:[],workDates:['2026-01-01']};
          S.inspList=mode==='unsure'?[row,Object.assign({},row,{groupKey:'EXAMPLE-IV-921::2',partial:'2'})]:[row];
          const kinds={baling:[{set:'20260101_0900_aa11',partial:mode==='unsure'?null:'1',item:'OCC',photos:[]}],containers:[]};
          const job={row,issues:[],cts:[],doc:{rows:[{no:1,item:'OCC',checked:1}]},baling:{photos:[],goods:[],insp:[],pairs:[]}};
          const ty={'YARD 1.JPG':'goods_yard','INSP 1.JPG':'inspector','OPEN 1.JPG':'open_bale','REB 1.JPG':'rebale'};
          __ai.fn=(k,ids,txt)=>{
            if(k==='find')return '{"pick":[]}';
            if(mode==='fail')throw new Error('AI 500 (試験)');
            if(mode==='shift')return JSON.stringify(ids.map((x,i)=>({id:'F9'+i,file:x.file,type:'other'})));
            if(mode==='nohd')return JSON.stringify(ids.map(x=>({id:x.id,file:x.file,type:ty[x.file],item:'OCC',sharp:3})));
            return JSON.stringify(ids.map(x=>({id:x.id,file:x.file,type:ty[x.file],item:'OCC',has_date:true,sharp:3})));
          };
          await prepareBaling(job,row,[{id:'BF',name:'_BALING',folder:{}}],kinds,[]);
          return job.baling.photos.map(p=>p.hasDate===undefined?'undef':p.hasDate);
        }"""
        for mode, label in (('shift', '穴 1 AI の答えがずれた組'), ('fail', '穴 1 AI 分類の失敗'), ('nohd', '穴 5 BALING の has_date 無し'), ('unsure', '穴 2 検査番号の無いセット')):
            o, n = both(lambda g: g.evaluate(PREP, [jp, mode]))
            check('① %s: v15.26 = 全部 true (日付が入らない) を再現' % label, o == [True] * 4, o)
            check('① %s: v15.27 = 全部 null (分からない)' % label, n == [None] * 4, n)
        o, n = both(lambda g: g.evaluate(PREP, [jp, 'ok']))
        check('② AI が has_date:true と答えた BALING 写真 = 両方 true', o == n == [True] * 4, (o, n))

        # ── null の写真を Word にすると: v15.26 = 日付なし · v15.27 = 聞き直し (false) → 日付あり ──
        def build(g, hd, dates=(D1,), fn=None):
            g.evaluate(FAKE, [jp, 1, hd, list(dates)])
            g.evaluate("(f)=>{__ai.calls=[];__ai.fn=f?eval(f):null;}", fn)
            return g.evaluate(WORD)
        NUL = {'van': [None] * 6, 'bal': [None] * 4}
        ASK_FALSE = "(k,ids)=>JSON.stringify(ids.map(x=>({id:x.id,file:x.file,has_date:false})))"
        wo = build(og, NUL)
        wn = build(pg, NUL, fn=ASK_FALSE)
        J = "S.jobs['EXAMPLE-IV-920::1']"
        ro = [which(og, wo, 'van:' + s, J + ".cts[0].slots." + s, D1) for s in SLOTS]
        rn = [which(pg, wn, 'van:' + s, J + ".cts[0].slots." + s, D1) for s in SLOTS]
        check('① 分からない (null) の VAN 6 枠: v15.26 = 日付なし を再現', ro == ['raw'] * 6, ro)
        check('① 分からない (null) の VAN 6 枠: v15.27 = 聞き直し (無い) → 日付あり', rn == ['stamped'] * 6, rn)
        bo = [which(og, wo, 'bal', J + ".baling.photos[%d]" % i, D1) for i in range(4)]
        bn = [which(pg, wn, 'bal', J + ".baling.photos[%d]" % i, D1) for i in range(4)]
        check('① 分からない (null) の BALING 4 枚: v15.26 = 日付なし を再現', bo == ['raw'] * 4, bo)
        check('① 分からない (null) の BALING 4 枚: v15.27 = 日付あり', bn == ['stamped'] * 4, bn)
        calls = pg.evaluate("()=>__ai.calls")
        check('⑤ 聞き直しは 日付だけの短い質問 · 1 回 · 使う写真 10 枚だけ (使わない写真 · VAN の 7 枚目は聞かない)',
              [c['kind'] for c in calls] == ['date'] and calls[0]['n'] == 10 and 'SPARE.JPG' not in calls[0]['files'] and 'CT1_7.JPG' not in calls[0]['files'], calls)
        w2 = pg.evaluate(WORD)
        check('⑤ 2 回目の作成では聞き直さない (同じ写真)', pg.evaluate("()=>__ai.calls.length") == 1)
        check('⑤ 聞き直しで分かった → 黄なし', not [i for i in wn['issues'] if i['k'] == 'date_unknown'], wn['issues'])

        # ── 穴 4: VAN の写真を人が選ぶ ──
        PICK_VAN = r"""
        ()=>{const j=S.jobs['EXAMPLE-IV-920::1'];const c=j.cts[0];
          openPicker('EXAMPLE-IV-920::1',0,'empty');pickPhoto(6);   /* 7 枚目 (AI の答えが無い写真) */
          return c.hasDate.empty===undefined?'undef':c.hasDate.empty;}"""
        o = (og.evaluate(FAKE, [jp, 1, {'van': [False] * 6, 'bal': [False] * 4}, [D1]]), og.evaluate(PICK_VAN))[1]
        n = (pg.evaluate(FAKE, [jp, 1, {'van': [False] * 6, 'bal': [False] * 4}, [D1]]), pg.evaluate(PICK_VAN))[1]
        check('① 穴 4 VAN の写真を選ぶ: v15.26 = いつも true を再現', o is True, o)
        check('① 穴 4 VAN の写真を選ぶ: v15.27 = 分からない (null)', n is None, n)
        og.evaluate("()=>{__ai.fn=null;}")
        pg.evaluate("(f)=>{__ai.calls=[];__ai.fn=eval(f);}", ASK_FALSE)
        wo, wn = og.evaluate(WORD), pg.evaluate(WORD)
        a = which(og, wo, 'van:empty', J + ".cts[0].slots.empty", D1)
        c = which(pg, wn, 'van:empty', J + ".cts[0].slots.empty", D1)
        check('① 穴 4: v15.26 = 選んだ写真に日付なし · v15.27 = 日付あり', a == 'raw' and c == 'stamped', (a, c))

        # ── 穴 3: BALING の写真を人が選ぶ (CT フォルダの写真 · PC の写真) ──
        PICK_BAL = r"""
        async ([kind,b64])=>{const j=S.jobs['EXAMPLE-IV-920::1'];const B=j.baling;
          if(kind==='pc'){
            openBalingPicker('EXAMPLE-IV-920::1','goods',0);
            const f=new File([Uint8Array.from(atob(b64),c=>c.charCodeAt(0))],'PCYARD.JPG',{type:'image/jpeg'});
            await addLocalBalingPhotos([f]);
          }else openBalingPicker('EXAMPLE-IV-920::1','goods',0);
          const i=PKB.list.findIndex(p=>kind==='pc'?p.local:p.name==='CT1_7.JPG');
          pickBalingPhoto(i);
          return B.goods[0].hasDate===undefined?'undef':B.goods[0].hasDate;}"""
        for kind, label in (('ct', 'CT フォルダの写真'), ('pc', 'PC の写真')):
            og.evaluate(FAKE, [jp, 1, {'van': [True] * 6, 'bal': [True] * 4}, [D1]])
            pg.evaluate(FAKE, [jp, 1, {'van': [True] * 6, 'bal': [True] * 4}, [D1]])
            o = og.evaluate(PICK_BAL, [kind, jp[7]])
            n = pg.evaluate(PICK_BAL, [kind, jp[7]])
            check('① 穴 3 BALING で %s を選ぶ: v15.26 = true を再現 · v15.27 = null' % label, o is True and n is None, (o, n))
            og.evaluate("()=>{__ai.fn=null;}")
            pg.evaluate("(f)=>{__ai.calls=[];__ai.fn=eval(f);}", ASK_FALSE)
            wo, wn = og.evaluate(WORD), pg.evaluate(WORD)
            a = which(og, wo, 'bal', J + ".baling.goods[0]", D1)
            c = which(pg, wn, 'bal', J + ".baling.goods[0]", D1)
            check('① 穴 3 (%s): v15.26 = 日付なし · v15.27 = 日付あり' % label, a == 'raw' and c == 'stamped', (a, c))

        # ── 穴 6: 入れる日付が分からない ──
        def nodate(g):
            g.evaluate(FAKE, [jp, 1, {'van': T6, 'bal': [True, False, True, True]}, [D1]])
            g.evaluate("()=>{S.jobs['EXAMPLE-IV-920::1'].baling.insp[0].date='';__ai.fn=null;}")
            return g.evaluate(WORD)
        wo, wn = nodate(og), nodate(pg)
        a = which(og, wo, 'bal', J + ".baling.insp[0]", D1)
        check('① 穴 6: v15.26 = 日付の分からない写真を黙って日付なしで作る (問題の表示なし) を再現',
              wo['built'] and a == 'raw' and not wo['issues'], (a, wo['issues']))
        red = [i for i in wn['issues'] if i['k'] == 'nodate']
        check('⑥ v15.27 = 赤「日付が分からないため写真に入れられません — 日付を選んでください」 (写真 · 組の名前) · レポートを作らない',
              not wn['built'] and wn['state'] == 'ng' and len(red) == 1 and red[0]['l'] == 'red'
              and red[0]['t'].startswith('日付が分からないため写真に入れられません — 日付を選んでください') and 'BALING 検査員 (INSP.JPG)' in red[0]['t'], wn)
        txt = pg.evaluate("()=>document.querySelector('#jobs .issues').textContent")
        check('⑥ 赤は画面に出る', '日付が分からないため' in txt, txt[:120])
        pg.evaluate("(id)=>{S.jobs['EXAMPLE-IV-920::1'].issues.find(i=>i.id===id).ack=true;}", red[0]['id'])
        w = pg.evaluate(WORD)
        check('⑥ 「確認した」の後は作る (その写真は日付なし)', w['built'] and which(pg, w, 'bal', J + ".baling.insp[0]", D1) == 'raw'
              and len([i for i in w['issues'] if i['k'] == 'nodate']) == 1, w['issues'])
        pg.evaluate(FAKE, [jp, 1, {'van': T6, 'bal': [True] * 4}, [D1]])
        pg.evaluate("()=>{S.jobs['EXAMPLE-IV-920::1'].baling.insp[0].date='';}")
        w = pg.evaluate(WORD)
        check('⑥ 日付が要らない写真 (日付あり) は 日付が分からなくても赤にしない', w['built'] and not [i for i in w['issues'] if i['k'] == 'nodate'], w['issues'])

        # ── ② ③ 分かっている写真は v15.26 と 1 バイトも同じ · 聞き直しなし ──
        for hd, label in (({'van': T6, 'bal': [True] * 4}, '② 全部 true'), ({'van': [False] * 6, 'bal': [False] * 4}, '③ 全部 false'),
                          ({'van': [True, False, True, False, True, False], 'bal': [False, True, False, True]}, '②③ true · false 混ざり')):
            wo = build(og, hd)
            wn = build(pg, hd)
            check('%s: VAN · BALING の Word が v15.26 と 1 バイトも同じ' % label, wn['van'] and wn['van'] == wo['van'] and wn['baling'] and wn['baling'] == wo['baling'])
            check('%s: 聞き直しなし · 黄なし' % label, pg.evaluate("()=>__ai.calls.length") == 0 and not [i for i in wn['issues'] if i['k'] in ('date_unknown', 'nodate')])
        wn = build(pg, {'van': T6, 'bal': [True] * 4})
        check('② true の写真 = 日付を二度入れない (元の写真のまま)', which(pg, wn, 'van:empty', J + ".cts[0].slots.empty", D1) == 'raw'
              and which(pg, wn, 'bal', J + ".baling.goods[0]", D1) == 'raw')

        # ── ⑤ 聞き直しの失敗 · 聞き直しで true ──
        wn = build(pg, NUL)   # AI なし = 失敗
        rn = [which(pg, wn, 'van:' + s, J + ".cts[0].slots." + s, D1) for s in SLOTS]
        y = [i for i in wn['issues'] if i['k'] == 'date_unknown']
        check('⑤ 聞き直しの失敗 → 日付を入れる', rn == ['stamped'] * 6 and which(pg, wn, 'bal', J + ".baling.goods[0]", D1) == 'stamped', rn)
        check('⑤ 聞き直しの失敗 → 黄「日付の有無を確認できなかったため日付を入れました」 (止めない)',
              wn['built'] and len(y) == 1 and y[0]['l'] == 'yellow' and y[0]['t'].startswith('日付の有無を確認できなかったため日付を入れました'), y)
        wn = build(pg, NUL, fn="(k,ids)=>JSON.stringify(ids.map(x=>({id:x.id,file:x.file,has_date:null})))")
        check('⑤ 聞き直しでも分からない (null) → 入れる + 黄', which(pg, wn, 'van:half', J + ".cts[0].slots.half", D1) == 'stamped'
              and [i for i in wn['issues'] if i['k'] == 'date_unknown'])
        wn = build(pg, NUL, fn="(k,ids)=>JSON.stringify(ids.map(x=>({id:x.id,file:x.file,has_date:true})))")
        check('⑤ 聞き直しで「ある」 → 入れない · 黄なし', which(pg, wn, 'van:half', J + ".cts[0].slots.half", D1) == 'raw'
              and which(pg, wn, 'bal', J + ".baling.goods[0]", D1) == 'raw' and not [i for i in wn['issues'] if i['k'] == 'date_unknown'])
        wn = build(pg, NUL, fn="(k,ids)=>JSON.stringify(ids.map((x,i)=>({id:x.id,file:i===0?'OTHER.JPG':x.file,has_date:true})))")
        check('⑤ 聞き直しの答えのファイル名が違う写真は使わない (分からない → 入れる)', len([i for i in wn['issues'] if i['k'] == 'date_unknown']) == 1)

        # ── ④ ボタン ──
        pg.evaluate(FAKE, [jp, 1, {'van': T6, 'bal': [False] * 4}, [D1]])
        pg.evaluate("()=>{__ai.calls=[];__ai.fn=null;}")
        BTN = r"""()=>[...document.querySelectorAll('#jobs .date-btn')].map(b=>{const r=b.getBoundingClientRect();
            return {t:b.textContent,cls:b.className,inApp:!!b.closest('#app'),vis:r.width>0&&r.height>0&&getComputedStyle(b).visibility!=='hidden'}})"""
        bt = pg.evaluate(BTN)
        check('④ 日付ボタン = VAN 6 枠 + BALING 4 枚 · 全部「日付 自動」', len(bt) == 10 and all(x['t'] == '日付 自動' for x in bt), bt)
        check('④ ボタンは #app の中で見える (D-19)', all(x['inApp'] and x['vis'] for x in bt), bt)
        sq = []
        for _ in range(3):
            pg.click('.slot >> nth=0 >> .date-btn')
            sq.append(pg.evaluate("()=>document.querySelector('.slot .date-btn').textContent"))
        check('④ 押すと 入れる → 入れない → 自動', sq == ['日付 入れる', '日付 入れない', '日付 自動'], sq)
        check('④ 押しても写真選びは開かない', not pg.evaluate("()=>document.getElementById('picker').classList.contains('on')"))
        pg.click('.slot >> nth=0 >> .date-btn')   # 空 (AI = 日付あり) → 入れる
        for _ in range(2):                         # 全景 (AI = 日付なし) → 入れない (キーボード · 押すたびに描き直すので毎回 focus)
            pg.focus('.bcell >> nth=0 >> .date-btn')
            pg.keyboard.press('Enter')
        st = pg.evaluate("()=>[document.querySelector('.slot .date-btn').textContent,document.querySelector('.bcell .date-btn').textContent,document.getElementById('picker').classList.contains('on')]")
        check('④ キーボード (Enter) でも切り替わる · 写真選びは開かない', st == ['日付 入れる', '日付 入れない', False], st)
        w = pg.evaluate(WORD)
        check('④ 「入れる」 = AI が「ある」と言った写真にも入れる', which(pg, w, 'van:empty', J + ".cts[0].slots.empty", D1) == 'stamped')
        check('④ 「入れない」 = AI が「無い」と言った写真にも入れない', which(pg, w, 'bal', J + ".baling.goods[0]", D1) == 'raw')
        check('④ 自動のまま = AI のとおり (半分 = 日付あり → 入れない · 検査員 = 日付なし → 入れる)',
              which(pg, w, 'van:half', J + ".cts[0].slots.half", D1) == 'raw' and which(pg, w, 'bal', J + ".baling.insp[0]", D1) == 'stamped')
        check('④ 手動の時は聞き直さない', pg.evaluate("()=>__ai.calls.length") == 0)
        pg.evaluate("()=>{openPicker('EXAMPLE-IV-920::1',0,'empty');pickPhoto(0);openBalingPicker('EXAMPLE-IV-920::1','goods',0);pickBalingPhoto(PKB.list.findIndex(p=>p.name==='YARD.JPG'));}")
        st = pg.evaluate("()=>[document.querySelector('.slot .date-btn').textContent,document.querySelector('.bcell .date-btn').textContent]")
        check('④ 写真を選び直すと 自動 に戻る (VAN · BALING)', st == ['日付 自動', '日付 自動'], st)

        # ── ⑦ 組の日付を選び直す → 写真の日付の文字も変わる ──
        pg.evaluate(FAKE, [jp, 1, {'van': T6, 'bal': [False] * 4}, [D1, D2]])
        pg.evaluate("()=>{__ai.fn=null;}")
        w1 = pg.evaluate(WORD)
        a = which(pg, w1, 'bal', J + ".baling.pairs[0].open", D1)
        pg.select_option('select.bdate[aria-label="組 1 の日付"]', D2)
        pg.wait_for_timeout(300)
        w2 = pg.evaluate(WORD)
        c = which(pg, w2, 'bal', J + ".baling.pairs[0].open", D2)
        d = which(pg, w2, 'bal', J + ".baling.pairs[0].rebale", D2)
        check('⑦ 組 1 の日付を選び直す → 開梱 · 再梱包の日付の文字 = 選んだ日付', a == 'stamped' and c == 'stamped' and d == 'stamped', (a, c, d))

        # ── ⑧ 鮮明化 ON → 鮮明化 → 日付 ──
        pg.evaluate(FAKE, [jp, 1, {'van': [False] * 6, 'bal': [False] * 4}, [D1]])
        pg.evaluate("()=>{const c=S.jobs['EXAMPLE-IV-920::1'].cts[0];c.sharp={right_door:true,cotecna_seal:false};}")
        w = pg.evaluate(WORD)
        check('⑧ 鮮明化 ON の写真 = 鮮明化 → 日付 の順', which(pg, w, 'van:right_door', J + ".cts[0].slots.right_door", D1, True) == 'stamped')
        pg.evaluate(FAKE, [jp, 1, {'van': [None] * 6, 'bal': [False] * 4}, [D1]])
        pg.evaluate("()=>{const c=S.jobs['EXAMPLE-IV-920::1'].cts[0];c.sharp={right_door:true,cotecna_seal:false};__ai.fn=null;}")
        w = pg.evaluate(WORD)
        check('⑧ 分からない (null) + 鮮明化 ON = 鮮明化 → 日付', which(pg, w, 'van:right_door', J + ".cts[0].slots.right_door", D1, True) == 'stamped')

        # ── ⑨ VAN 16 台 · 使用済 (灰色) ──
        pg.evaluate(FAKE, [jp, 16, {'van': T6, 'bal': [True] * 4}, [D1]])
        w = pg.evaluate(WORD)
        cnt = [sum(1 for k in parts(z) if k.startswith('word/media/van_')) for z in w['van']]
        check('⑨ VAN 16 台 → 2 ファイル (10 台 · 6 台)', len(w['van']) == 2 and cnt == [60, 36] and w['split'] == {'total': 16, 'files': 2}, (cnt, w['split']))
        pg.click('.slot >> nth=0')
        g = pg.evaluate("()=>[...document.querySelectorAll('#pickerGrid > div')].map(d=>d.classList.contains('used'))")
        check('⑨ 写真選び: 枠に使った写真 = 灰色 · 使っていない 1 枚 = そのまま', g == [True] * 6 + [False], g)
        pg.keyboard.press('Escape')

        og.close()
        check('v15.26 の画面でエラーなし', not errs_old, errs_old)
        check('画面のエラーなし', not errors, errors)
        br.close()

    ok = sum(1 for _, r in results if r)
    print('\n%d / %d PASS' % (ok, len(results)))
    return ok == len(results)


if __name__ == '__main__':
    sys.exit(0 if main(INDEX) else 1)
