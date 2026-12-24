#!/usr/bin/env python3
"""把「卡諾報導公司」Artifact 的頁面與新聞轉成 GitHub 版（news/）。

用法：python tools/build_news.py <index.html> <news.json>
  index.html：Artifact 的頁面；news.json：{articles:[...], site:{...}}，只放已發布的新聞。
上傳的圖片（asset:<id>）要另外存成 news/img/up/<id>.jpg。
GitHub 版只有讀者頁面；撰稿與發布在 Artifact 的後台。
"""
import json
import re
import sys
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "news"
URL = "https://xavier71212.github.io/minecraft-world-wiki/news/"
DESK = "https://claude.ai/artifact/Bag2niPJYE5h3mHLNupAvP#admin"
s = Path(sys.argv[1]).read_text(encoding="utf-8")
data = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))


def r(a, b, n=1):
    global s
    if s.count(a) != n:
        raise SystemExit(f"頁面已改版，找不到要替換的內容（{s.count(a)} 處）：{a[:80]}")
    s = s.replace(a, b)


desc = "卡諾報導公司 Canal Reporting Company：報導虛構世界「文明區域」的國際新聞，有中文、英文與托拉語。"
s, n = re.subn(r'<meta name="claude:search"[^>]*>', f'''<meta name="description" content="{desc}">
<link rel="canonical" href="{URL}">
<link rel="icon" type="image/svg+xml" href="logo.svg">
<link rel="apple-touch-icon" href="icon.png">
<meta property="og:type" content="website"><meta property="og:site_name" content="卡諾報導公司"><meta property="og:title" content="卡諾報導公司 Canal Reporting Company">
<meta property="og:description" content="{desc}"><meta property="og:url" content="{URL}"><meta property="og:image" content="{URL}cover.png">
<meta name="twitter:card" content="summary_large_image">''', s)
assert n == 1
r("?'/_blob/'+m[1]:''", "?'img/up/'+m[1]+'.jpg':''")
r("fetch('news.json'+FQ)", "fetch('news.json?t='+Math.floor(Date.now()/6e4))")
r("bak=true;note(t('old'))", "bak=false")
r("clearTimeout(bt);adminKnown=true;return backup()", "clearTimeout(bt);return backup()")
r('<a href="#admin" id="toadmin"></a>', f'<a href="{DESK}" id="toadmin"></a>')
r("['admin',t('login')]].map(([k,n])=>`<a href=\"#${k}\">${E(n)}</a>`)", f"['admin',t('login')]].map(([k,n])=>`<a href=\"${{k==='admin'?'{DESK}':'#'+k}}\">${{E(n)}}</a>`)")
r("if(h==='admin')H=", "if(h==='admin'){location.href='" + DESK + "';return}else if(h==='\\0')H=")
r("請確認網路連線，或登入 Claude 後重新打開本頁。", "請確認網路連線，再重新整理本頁。")
r("Check your connection, or sign in to Claude and open the page again.", "Check your connection and reload the page.")
r("  V.innerHTML=H;", "  document.title=(tp==='a'&&live().some(x=>x.id===k)?L_(live().find(x=>x.id===k)).title+'｜':'')+t('name');\n  V.innerHTML=H;")
r('<main id="view">', '<noscript><p class="w">請開啟 JavaScript 以閱讀新聞。Please turn on JavaScript to read the news.</p></noscript>\n<main id="view">')
arts = sorted(data["articles"], key=lambda a: a["date"], reverse=True)
lost = [a["id"] for a in arts if str(a.get("image", "")).startswith("asset:") and not (OUT / "img/up" / (a["image"][6:] + ".jpg")).exists()]
if lost:
    raise SystemExit("這些新聞的上傳圖片還沒存到 news/img/up/：" + "、".join(lost))
OUT.mkdir(exist_ok=True)
(OUT / "index.html").write_text(s, encoding="utf-8")
(OUT / "news.json").write_text(json.dumps({"articles": arts, "site": data.get("site", {})}, ensure_ascii=False, indent=1), encoding="utf-8")
print(f"完成：{len(arts)} 則新聞")
