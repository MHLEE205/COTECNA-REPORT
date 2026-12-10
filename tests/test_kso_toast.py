# -*- coding: utf-8 -*-
"""C-02 KSO申請 (kso.html) のエラーのお知らせ・黙った失敗の試験 — R3
✦ Powered by LEENAI Automation System

本物の LEENAI_COMMON (Pages の leenai-common.js / .css) を読み込んだ状態で kso.html を開き、
ログイン後と同じ画面 (#app を表示) にしてから、エラーになる操作を架空の値 (example.test) で起こし、
お知らせ (トースト) に「見える背景色」が付くかを computed style で確かめる。

原因 (v0.2.3 以前): LX.toast(msg, 'error') → 共通は class 'ln-toast ln-error' を付けるが、
共通 CSS にあるのは ln-ok / ln-warn / ln-danger / ln-info だけ。ln-error は無いので背景なし
(透明) の白い文字になり、エラーが見えなかった。

また、申請状態の自動確認 (20 秒ごと) の失敗・終わり、書類作成後の読み直しの失敗が
どこにも出なかったので、「記録」に出ることも確かめる。
書き込み (SharePoint・COMPASS) は一切しない: 通信は共通ファイルの GET 以外すべて止め、
書き込みに届く前の関数は架空の関数に差し替える。

使い方:  python tests/test_kso_toast.py [kso.html のパス]
必要: Python Playwright と Chromium (この PC に既にあるもの) · ネット (共通ファイルを読むだけ)
共通ファイルを手元の写しで試すとき: 環境変数 LEENAI_COMMON_DIR=フォルダ (leenai-common.js / .css)
"""
import os
import re
import sys
import pathlib
from playwright.sync_api import sync_playwright

HERE = pathlib.Path(__file__).resolve().parent
KSO = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else HERE.parent / 'kso.html'
INDEX = KSO.parent / 'index.html'
COMMON_DIR = os.environ.get('LEENAI_COMMON_DIR')

TOAST_RE = re.compile(r"(?:LX|LEENAI)\.toast\([^;]*?,\s*'([a-z]+)'\s*\)")

# 一番新しいトースト: class と computed の背景色
LAST_TOAST = r"""
()=>{
  const ts=[...document.querySelectorAll('.ln-toast')];
  const t=ts[ts.length-1];
  if(!t) return null;
  const cs=getComputedStyle(t);
  return {cls:t.className,bg:cs.backgroundColor,color:cs.color,text:t.textContent};
}
"""
LAST_LOG = "()=>{const b=document.getElementById('k-log');const d=b.lastElementChild;return d?{text:d.textContent,cls:d.className}:{text:'',cls:''};}"
TYPE_BG = r"""
(types)=>{  /* 共通 CSS は別サイトなので規則は読めない → 実際に要素を置いて computed の背景色を見る */
  const w=document.createElement('div');w.className='ln-toast-wrap';document.body.appendChild(w);
  const out={};
  for(const t of types){const el=document.createElement('div');el.className='ln-toast ln-'+t;w.appendChild(el);out[t]=getComputedStyle(el).backgroundColor;}
  w.remove();
  return out;
}
"""


def transparent(bg):
    return bg in ('rgba(0, 0, 0, 0)', 'transparent', '')


def run(kso_path):
    results = []

    def check(name, ok, detail=''):
        results.append((name, bool(ok), detail))
        print(('PASS ' if ok else 'FAIL ') + name + ('  ' + str(detail) if detail else ''))

    with sync_playwright() as p:
        br = p.chromium.launch(headless=True)
        pg = br.new_page(viewport={'width': 1280, 'height': 900})
        errors = []
        pg.on('pageerror', lambda e: errors.append(str(e)))

        def route(r):  # 共通ファイルの GET だけ許す (ログイン · COMPASS · Graph · AI は止める)
            u = r.request.url
            if '/LEENAI_COMMON/' in u:
                if COMMON_DIR:
                    f = pathlib.Path(COMMON_DIR) / u.rsplit('/', 1)[-1].split('?')[0]
                    ctype = 'text/css' if f.suffix == '.css' else 'application/javascript'
                    return r.fulfill(path=str(f), content_type=ctype)
                return r.continue_()
            if u.startswith('file:') or u.startswith('data:'):
                return r.continue_()
            return r.abort()
        pg.route('**/*', route)
        pg.goto(kso_path.as_uri())
        pg.wait_for_function('window.LEENAI && document.getElementById("ln-splash")')
        pg.evaluate("()=>{document.getElementById('ln-splash').style.display='none';document.getElementById('app').style.display='';}")
        # 外へ出る関数はすべて架空 (書き込みに届かない) · 自動確認の setInterval は手で回す
        pg.evaluate(r"""()=>{
          gfetch=async()=>{throw new Error('TEST 通信なし (example.test)');};
          LX.loading.show=()=>{};LX.loading.update=()=>{};LX.loading.hide=()=>{};
          window.__ticks=[];window.setInterval=(fn)=>{window.__ticks.push(fn);return window.__ticks.length;};
          window.clearInterval=()=>{};
        }""")

        # 0) 静的: kso.html と index.html のトーストの種類がすべて共通 CSS に背景色付きである
        bg = pg.evaluate(TYPE_BG, ['ok', 'warn', 'danger', 'info', 'error'])
        check('共通 CSS: ok · warn · danger · info に背景色 · error には無い (原因の前提)',
              all(not transparent(bg[t]) for t in ('ok', 'warn', 'danger', 'info')) and transparent(bg['error']), bg)
        for f in (kso_path, INDEX):
            if not f.exists():
                check('ファイルがある: ' + f.name, False)
                continue
            used = sorted(set(TOAST_RE.findall(f.read_text(encoding='utf-8-sig'))))
            ubg = pg.evaluate(TYPE_BG, used)
            missing = [t for t in used if transparent(ubg[t])]
            check(f'{f.name} のトーストの種類がすべて共通 CSS で背景色付き', not missing, {'使う': used, '背景なし': missing})

        def toast_case(name, js, want_text):
            pg.evaluate("()=>document.querySelectorAll('.ln-toast').forEach(t=>t.remove())")
            pg.evaluate(js)
            pg.wait_for_timeout(150)
            t = pg.evaluate(LAST_TOAST)
            ok = bool(t) and want_text in t['text'] and not transparent(t['bg']) and 'ln-danger' in t['cls']
            check(name + ' — エラーのお知らせに背景色', ok, t)

        # 1) KSO申請 (形の正しくない IV) — 919 行あたり
        toast_case('KSO申請 IV の形', "()=>launchApply('bad iv','x','')", '形が正しくありません')
        # 2) ③ ダウンロード (settings 空) — 945 行あたり
        toast_case('アプリのダウンロード 設定なし', "()=>{S.M={settings:{}};return downloadApp();}", 'app_download_sp_path')
        # 3) ③ ダウンロード (通信の失敗) — 964 行あたり
        toast_case('アプリのダウンロード 失敗', "()=>{S.M={settings:{app_download_sp_path:'example.test/app.exe'}};return downloadApp();}", 'TEST 通信なし')
        # 4) 一覧の読み込み失敗 — 817 行あたり
        toast_case('一覧の読み込み失敗', "()=>{S.M=null;loadMasters=async()=>{throw new Error('TEST マスタ読めず');};return loadList();}", 'TEST マスタ読めず')
        # 5) 完了の勾の保存失敗 — 860 行あたり
        toast_case('完了の勾の保存失敗', "()=>{saveDone=async()=>{throw new Error('TEST 完了リスト');};return toggleSiteDone('EXAMPLE-IV-001','x',true);}", 'TEST 完了リスト')
        # 6) IV の詳細の読み込み失敗 — 992 行あたり
        toast_case('IV の詳細の読み込み失敗', "()=>{document.getElementById('k-iv').value='EXAMPLE-IV-001';return loadIv();}", 'TEST マスタ読めず')
        # 7) 書類作成の失敗 — 1075 行あたり (保存の前の画像読み込みで失敗させる)
        fake_rows = r"""()=>{
          S.M={settings:{doc_logo_image:'example.test/logo.png'}};
          S.d={iv:'EXAMPLE-IV-001'};
          S.rows=[{p:{plant:'テスト',plant_id:'x',items:['TEST'],dates:[]},f:{path:'example.test/f',missing:[]},v:{},probs:[],
                   st:{IV:false,PL:false,ESL:false,ZIP:'',sample:{ok:false,names:[]}}}];
          spPut=async()=>{throw new Error('TEST 書き込みは呼ばれないはず');};
          spMkdir=async()=>{throw new Error('TEST 書き込みは呼ばれないはず');};
          refreshDetail=async()=>{};refreshListIv=async()=>{};
        }"""
        pg.evaluate(fake_rows)
        toast_case('書類作成の失敗', "()=>makeDocs([0])", 'TEST 通信なし')
        log = pg.evaluate("()=>document.getElementById('k-log').textContent")
        check('書類作成の失敗で書き込みには届かない', '書き込みは呼ばれないはず' not in log, log[-80:])

        # 8) 書類作成後の読み直しの失敗 → 記録と画面 (前は捕まらない例外で何も出なかった)
        pg.evaluate("()=>{loadImage=async()=>null;KsoDocs.makeIV=KsoDocs.makePL=KsoDocs.makeESL=()=>({bytes:async()=>new Uint8Array(1)});"
                    "spPut=async()=>{};refreshDetail=async()=>{throw new Error('TEST 読み直し');};}")
        pg.evaluate("()=>document.querySelectorAll('.ln-toast').forEach(t=>t.remove())")
        pg.evaluate("()=>makeDocs([0]).catch(e=>{})")
        pg.wait_for_timeout(150)
        last = pg.evaluate(LAST_LOG)
        t = pg.evaluate(LAST_TOAST)
        check('書類作成後の読み直し失敗を記録に err', 'TEST 読み直し' in last['text'] and last['cls'] == 'err', last)
        check('書類作成後の読み直し失敗を画面に (背景色付き)', bool(t) and 'TEST 読み直し' in t['text'] and not transparent(t['bg']), t)

        # 9) 申請状態の自動確認: 失敗は 1 回だけ記録 · 40 分 (120 回) で終わったことも記録
        pg.evaluate("()=>{refreshListIv=async()=>{throw new Error('TEST 状態読めず');};window.__ticks=[];startPoll('EXAMPLE-IV-001','x');}")
        pg.evaluate("async()=>{await window.__ticks[0]();await window.__ticks[0]();}")
        txt = pg.evaluate("()=>document.getElementById('k-log').textContent")
        check('自動確認の失敗を記録 (1 回だけ)', txt.count('申請状態を読めませんでした') == 1, txt.count('申請状態を読めませんでした'))
        pg.evaluate("async()=>{for(let i=0;i<119;i++)await window.__ticks[0]();}")
        last = pg.evaluate(LAST_LOG)
        check('自動確認の終わり (40 分) を記録', '自動確認' in last['text'] and '一覧を更新' in last['text'], last)

        # 10) 正常のお知らせ (ok) も背景色付き
        pg.evaluate("()=>document.querySelectorAll('.ln-toast').forEach(t=>t.remove())")
        pg.evaluate("()=>LX.toast('TEST ok','ok')")
        t = pg.evaluate(LAST_TOAST)
        check('ok のお知らせにも背景色', bool(t) and not transparent(t['bg']), t)

        check('ページのエラー 0', not errors, errors[:3])
        br.close()
    bad = [r for r in results if not r[1]]
    print(f'\n{len(results) - len(bad)} / {len(results)} PASS')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(run(KSO))
