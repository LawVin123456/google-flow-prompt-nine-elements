#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""產生 index.html。內容全部取自投影片 v3 (pptx) 的文字與備忘稿，提示詞用程式直接抽出，避免手打錯字。
用法：python3 tools/build.py /path/to/deck.pptx  （輸出到上一層 index.html）"""
import sys, re, html, os
from pptx import Presentation

DECK = sys.argv[1] if len(sys.argv) > 1 else '/workspace/flow-prompt-kai/Google-Flow-Prompt-Nine-Elements-Kai-sample-v3.pptx'
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'index.html')
prs = Presentation(DECK)
slides = list(prs.slides)

def walk(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from walk(sh.shapes)
        else:
            yield sh

def paras(n, prefix, exact_start=True):
    """第 n 頁中，文字以 prefix 開頭的文字框，回傳段落清單。"""
    for sh in walk(slides[n-1].shapes):
        if sh.has_text_frame:
            t = sh.text_frame.text
            if t.startswith(prefix):
                return [p.text for p in sh.text_frame.paragraphs if p.text.strip() != '' or True]
    raise KeyError((n, prefix))

def notes(n):
    s = slides[n-1]
    return s.notes_slide.notes_text_frame.text.split('\n') if s.has_notes_slide else []

e = html.escape

def bold_labels(text):
    out = []
    for ln in text.split('\n'):
        m = re.match(r'^([^：\n【】［］]{1,8})：(.*)$', ln)
        out.append(f'<b class="k">{e(m.group(1))}：</b>{e(m.group(2))}' if m else e(ln))
    return '\n'.join(out)

PROMPT_IDS = []
def P(pid, label, text, bold=False, cls='', btn='一鍵複製'):
    PROMPT_IDS.append(pid)
    body = bold_labels(text) if bold else e(text)
    return (f'<div class="pblock {cls}" data-prompt="{pid}">'
            f'<div class="phead"><span class="plabel">{e(label)}</span>'
            f'<button type="button" class="copy-btn" data-label="{e(btn)}" aria-label="{e(btn)}：{e(label)}">'
            f'<span class="copy-txt">{e(btn)}</span></button></div>'
            f'<pre class="ptext" id="{pid}" tabindex="0">{body}</pre></div>')

def IMG(name, alt, ar=None, cap=None, cls='', eager=False, pos=None):
    st = ''
    if ar: st += f'aspect-ratio:{ar};'
    if pos: st += f'object-position:{pos};'
    lz = '' if eager else ' loading="lazy"'
    c = f'<figcaption>{e(cap)}</figcaption>' if cap else ''
    return f'<figure class="photo {cls}"><img src="assets/img/{name}" alt="{e(alt)}"{lz} decoding="async"' + (f' style="{st}"' if st else '') + f'>{c}</figure>'

def CAVEAT(t='以上課當天畫面為準'):
    return f'<p class="caveat">⚠ {e(t)}</p>'

def CARD(head, body_html, color='o', cls=''):
    return f'<div class="card c-{color} {cls}"><h3>{head}</h3><div class="cb">{body_html}</div></div>'

def UL(items):
    return '<ul class="dots">' + ''.join(f'<li>{e(i)}</li>' for i in items) + '</ul>'

def lines(txt):  # 多行 → <br>
    return '<br>'.join(e(x) for x in txt.split(' | ') if x)

def NOTE(n, skip_prefixes=('資料來源',), cut_after=None, cut_from=None):
    ls = notes(n)
    if cut_from is not None:
        idx = next((i for i, l in enumerate(ls) if l.startswith(cut_from)), None)
        if idx is not None: ls = ls[:idx]
    ls = [l for l in ls if l.strip() and not any(l.startswith(p) for p in skip_prefixes)]
    return ('<details class="more"><summary>老師口述重點（點開看）</summary>' +
            ''.join(f'<p>{e(l)}</p>' for l in ls) + '</details>')

S = []   # (title, html)
def slide(title, inner, cls='', hero=False):
    n = len(S) + 1
    head = '' if hero else (f'<header class="sh"><span class="num" aria-hidden="true">{n}</span><h2>{e(title)}</h2></header>')
    S.append((title, f'<section class="slide {cls}" id="s{n}" data-title="{e(title)}" aria-label="第 {n} 頁：{e(title)}">'
                     f'<div class="wrap">{head}{inner}</div></section>'))

# ============ 1 封面 ============
slide('封面', f'''
<div class="hero-grid">
  <div class="hero-text">
    <p class="kicker">社區大學 AI 漫劇實作課・手機／平板 Flow</p>
    <h1>Google Flow<br>提示詞九件套</h1>
    <p class="hero-sub">讓 AI 漫劇從「許願」變「下指令」</p>
    <p class="lecturer">講師 林文彬</p>
    <p><a class="go" href="#2">開始上課 ›</a></p>
    <p class="hint">用下方「上一頁／下一頁」、手機左右滑動，或電腦鍵盤 ← → 翻頁；每段提示詞都有「一鍵複製」。</p>
  </div>
  <div class="hero-photos">
    {IMG('g1-s1-classroom.jpg','教室裡三位學員一起看平板與筆電','4/3',eager=True,pos='50% 30%',cls='hp-main')}
    {IMG('lin-scene-taipei-nightmarket.jpg','示範角色林曉晴站在台北夜市裡，穿芥末黃外套、背紅色斜背包','3/4',cap='示範角色：林曉晴',eager=True,pos='50% 20%',cls='hp-inset')}
  </div>
</div>''', cls='hero', hero=True)

# ============ 2 點數 ============
slide('先看點數，再按生成', f'''
<p class="lede">免費版每天 50 點，用不完不累積<br>Veo 3.1 Lite 每 8 秒 10 點 ≈ 一天 5 支</p>
<div class="cols c2">
  <div>
    <div class="chips">
      <div class="chip c-o"><b>50 點</b><span>免費版・每天</span></div>
      <div class="chip c-y"><b>不累積</b><span>隔天不保留</span></div>
      <div class="chip c-b"><b>10 點</b><span>每 8 秒（Veo 3.1 Lite）</span></div>
      <div class="chip c-g"><b>≈ 5 支</b><span>一天大約可做</span></div>
    </div>
    <h3 class="h3">提示詞寫對，就是省點數：</h3>
    {UL(['重生一次，就再扣 10 點','許願式亂寫 → 抽好幾次才像樣','九件套寫清楚 → 一次就接近想要的畫面'])}
    {CAVEAT('點數與扣點方式以上課當天畫面為準')}
  </div>
  {IMG('g1-s2-check-credits.jpg','一位學員在教室裡看手機，準備查看點數','4/3',pos='50% 30%')}
</div>
{NOTE(2)}''')

# ============ 3 許願 vs 指令 ============
p3 = '\n'.join(paras(3, '近景，鏡頭緩慢推進'))
slide('許願式 vs 下指令式', f'''
<p class="lede">同一句「女孩在夜市吃蚵仔煎」，差在結構，不在字數。<br>左邊像隨手拍、右邊像電影劇照——差別就是九件套。</p>
<div class="cols c2">
  <div class="card c-o"><h3>許願式</h3>{IMG('g1-s3-wish-bland.jpg','許願式範例：光線平淡的室內，女生用筷子吃蚵仔煎，像隨手拍','16/9')}
    <div class="cb"><p>只寫一句「女孩在夜市吃蚵仔煎」</p>{UL(['光沒方向、主角像貼上去','像學生作業'])}</div></div>
  <div class="card c-y"><h3>下指令式</h3>{IMG('g1-s3-command-cinematic.jpg','下指令式範例：林曉晴在夜市蚵仔煎攤前吃蚵仔煎，暖光照亮臉部，像電影劇照','16/9')}
    <div class="cb"><p>九件套逐項寫清楚（見下方提示詞）</p>{UL(['光有來源、主角清楚','像電影劇照'])}</div></div>
</div>
<h3 class="h3">下指令式提示詞</h3>
{P('p3-command','下指令式提示詞（中文範例）',p3,bold=True)}
{NOTE(3)}''')

# ============ 4 三層 ============
slide('九件套＝三層結構', f'''
<p class="lede">九件套：鏡頭類型・主體描述・動作動態・環境氛圍・光影風格・鏡頭語言・畫質參數・電影參考・負面提示詞 → 分成三層</p>
{IMG('g2-s4-director-phone.jpg','夜市裡一位拿手機的人和林曉晴在蚵仔煎攤旁','16/9',cls='wide')}
<div class="cols c3">
  {CARD('① 拍什麼', UL(['主體描述：誰、長什麼樣','動作動態：做什麼、怎麼動']) + '<p class="miss">缺了：沒有主角</p>','o')}
  {CARD('② 怎麼拍', UL(['鏡頭類型：遠全中近特','鏡頭語言：運鏡、角度、構圖','環境氛圍：在哪、什麼氣氛','光影風格：光從哪裡來']) + '<p class="miss">缺了：像監視器畫面</p>','y')}
  {CARD('③ 拍成什麼樣', UL(['畫質參數：比例、色溫、質感','電影參考：借風格不抄畫面','負面提示詞：避免什麼']) + '<p class="miss">缺了：像隨手拍</p>','b')}
</div>
{NOTE(4)}''')

# ============ 5 主體五欄位 ============
p5 = '\n'.join(paras(5, '身份：'))
slide('主體五欄位：林曉晴角色檔案', f'''
<p class="lede">模型沒有記憶、每格都重畫 → 給它一份身份檔案，每鏡完整貼上</p>
<div class="cols c2 top">
  <div class="five">
    <div class="f f-o"><b>① 身份類別</b><span>越窄越好，排除九成可能</span></div>
    <div class="f f-y"><b>② 形態比例</b><span>給數字：身高、頭身比</span></div>
    <div class="f f-b"><b>③ 材質質感</b><span>材質＋工藝＋光影反應</span></div>
    <div class="f f-g"><b>④ 色彩＋錨點</b><span>錨點寫死：右眼角小痣</span></div>
    <div class="f f-o"><b>⑤ 服飾配飾</b><span>必加「沒有多餘配飾」</span></div>
  </div>
  {IMG('g2-s5-lin-fullbody-market.jpg','林曉晴全身照：芥末黃針織開襟外套、白上衣、深藍直筒牛仔褲、白色球鞋、紅色斜背包','3/4',pos='50% 20%',cls='tall')}
</div>
<h3 class="h3">角色檔案（整段複製，每鏡完整貼上）</h3>
{P('p5-profile','林曉晴角色檔案',p5,bold=True)}
<p class="small">162 公分、7.5 頭身是示範用的數字。</p>
{NOTE(5)}''')

# ============ 6 Flow 備忘錄 ============
p6 = '\n'.join(paras(6, '【角色】'))
slide('主體在 Flow：備忘錄＋參考圖', f'''
<p class="lede">角色檔案寫一次存起來 → 每一鏡完整貼上 → 加參考圖保持一致</p>
<div class="cols c2 top">
  <div class="stack">
    {CARD('① 存進手機備忘錄','<p>一個角色存一則備忘錄<br>林曉晴、陳柏宇、阿伯各一則</p>','o')}
    {CARD('② 每鏡完整貼上','<p>長按複製，整段貼進每一鏡<br>不寫「同上」，模型沒有記憶</p>','y')}
    {CARD('③ 加角色參考圖','<p>在 Flow 加入參考圖（素材）<br>外觀更一致</p>' + CAVEAT(),'b')}
    {CARD('常見錯誤：寫「同上」','<p>下一鏡模型就忘了她的長相<br>外觀漂移、衣服換色</p>','r')}
  </div>
  {IMG('g2-s6-lin-reference.jpg','林曉晴淺灰背景全身照，可當 Flow 角色參考圖','3/4',cap='角色參考圖：林曉晴（淺灰背景全身照，當 Flow 素材用）',pos='50% 20%',cls='tall')}
</div>
<h3 class="h3">每一鏡的提示詞長這樣</h3>
{P('p6-shot','一鏡的完整樣子（中文範例）',p6)}
{NOTE(6)}''')

# ============ 7 動作 ============
p7 = paras(7, '一鏡一動作')[0]
slide('動作：一鏡一個明確動作', f'''
<p class="lede">模型不懂「悲傷」，只會算軌跡。</p>
{CAVEAT('起訖畫面功能以上課當天畫面為準')}
<div class="cols c2 top">
  <div class="stack">
    {CARD('① 一鏡一個動作','<p>只寫一個明確動作<br>複雜動作拆成多鏡</p>','o')}
    {CARD('② 起始＋結束畫面','<p>給開頭、結尾兩張圖<br>中間軌跡交給模型</p>','y')}
    {CARD('③ 難關：外觀與物理','<p>外觀漂移：臉、衣服變了<br>物理不合理：穿模、失重</p>','b')}
    {CARD('④ 難關：細節與多人','<p>手指、嘴巴容易畫壞<br>多人互動最難，先單人</p>','g')}
  </div>
  <div>
    {IMG('g3-s7-lin-arrive.jpg','林曉晴跑到夜市蚵仔煎攤前，手扶攤台','3/4',pos='50% 25%',cls='tall')}
    <p class="example">{e(p7.replace(' | ','')) if ' | ' in p7 else e(p7)}</p>
  </div>
</div>
{NOTE(7)}''')

# ============ 8 景別 ============
slide('景別五級：從遠看到近', f'''
<p class="lede">同一個夜市攤位，五種景別各有任務</p>
<div class="tiles t5">
  <figure class="tile">{IMG('g3-s8-shot1-extreme-long.jpg','遠景：整條夜市街','3/4')}<figcaption><b>遠景</b><span>定調：交代在哪<br>整條夜市街</span></figcaption></figure>
  <figure class="tile">{IMG('g3-s8-shot2-full.jpg','全景：林曉晴全身和蚵仔煎攤位','3/4')}<figcaption><b>全景</b><span>動作＋環境<br>全身＋攤位</span></figcaption></figure>
  <figure class="tile">{IMG('g3-s8-shot3-medium.jpg','中景：林曉晴腰部以上，端著蚵仔煎','3/4')}<figcaption><b>中景</b><span>敘事主力<br>腰部以上</span></figcaption></figure>
  <figure class="tile">{IMG('g3-s8-shot4-close.jpg','近景：林曉晴胸口以上','3/4')}<figcaption><b>近景</b><span>看情緒<br>胸口以上</span></figcaption></figure>
  <figure class="tile">{IMG('g3-s8-shot5-extreme-close.jpg','特寫：筷子夾起蚵仔煎','3/4')}<figcaption><b>特寫</b><span>看細節<br>筷子夾起蚵仔煎</span></figcaption></figure>
</div>
<p class="key"><b>重點</b>景別要量化：「中景，人物占畫面 60%、環境 40%」</p>
{NOTE(8)}''')

# ============ 9 運鏡 ============
moves = [l for l in paras(9, '推：') if l.strip()]
blocks9 = ''
for i, ln in enumerate(moves):
    lab, txt = ln.split('：', 1)
    blocks9 += P(f'p9-{i+1}', f'運鏡「{lab}」', txt, cls='pline')
slide('運鏡：七基本＋三特殊', f'''
<p class="lede">七基本：推・拉・搖・移・跟・升降・甩<br>三特殊：環繞・變焦・希區考克</p>
<div class="cols c2 top">
  <div>
    <h3 class="h3">可複製的中文運鏡句（一鏡只放一種）</h3>
    <div class="plines">{blocks9}</div>
  </div>
  <div class="stack">
    {IMG('g3-s9-tracking.jpg','夜市裡林曉晴背對鏡頭走向攤位，示意跟拍運鏡','16/9',cap='跟拍示意：鏡頭跟在曉晴身後走過夜市')}
    {CARD('五紀律','<p>一次只做一種<br>起止各留 3 秒<br>速度配節奏<br>廣角加縱深<br>焦點鎖主體</p>','y')}
    <p class="key"><b>提醒</b>別寫「鏡頭動一動」：寫清方向＋速度＋起止</p>
  </div>
</div>
{NOTE(9)}''')

# ============ 10 角度 ============
slide('鏡頭角度六種＋口訣', f'''
<p class="lede">同一個夜市，鏡頭站在哪裡，觀眾就有什麼感覺</p>
<div class="tiles t6">
  <figure class="tile">{IMG('g4-s10-angle1-eye.jpg','平視角度的林曉晴','3/4')}<figcaption><b>平視</b><span>客觀平視<br>與曉晴同高</span></figcaption></figure>
  <figure class="tile">{IMG('g4-s10-angle2-low.jpg','仰視角度拍鐵板後的阿伯','3/4')}<figcaption><b>仰視</b><span>強勢仰視<br>由下往上拍阿伯</span></figcaption></figure>
  <figure class="tile">{IMG('g4-s10-angle3-high.jpg','俯視角度拍走在夜市的林曉晴','3/4')}<figcaption><b>俯視</b><span>渺小俯視<br>由上往下拍曉晴</span></figcaption></figure>
  <figure class="tile">{IMG('g4-s10-angle4-dutch.jpg','傾斜的荷蘭角拍林曉晴','3/4')}<figcaption><b>荷蘭角</b><span>不安荷蘭角<br>畫面傾斜</span></figcaption></figure>
  <figure class="tile">{IMG('g4-s10-angle5-ots.jpg','越過陳柏宇肩膀拍林曉晴','3/4')}<figcaption><b>過肩</b><span>沉浸過肩<br>越過柏宇肩膀</span></figcaption></figure>
  <figure class="tile">{IMG('g4-s10-angle6-pov.jpg','主觀視角：林曉晴眼中的鐵板蚵仔煎','3/4')}<figcaption><b>主觀視角</b><span>沉浸主觀<br>曉晴眼中的鐵板</span></figcaption></figure>
</div>
<p class="key"><b>口訣</b>客觀平視、強勢仰視、渺小俯視、不安荷蘭角、沉浸過肩與主觀</p>
{NOTE(10)}''')

# ============ 11 構圖 ============
c3 = [l for l in paras(11, '構圖：三分法') + paras(11, '構圖：引導線') + paras(11, '構圖：框架')]
c_liu = paras(11, '構圖：留白')[0]
comp = [('三分法', c3[0]), ('引導線', c3[1]), ('框架', c3[2]), ('留白', c_liu)]
blocks11 = ''.join(P(f'p11-{i+1}', f'構圖「{lab}」', t, cls='pline') for i, (lab, t) in enumerate(comp))
sq = ' | '.join(paras(11, '十二法速查'))
slide('構圖十二法：先學這四法', f'''
<p class="lede">先學最常用的四種：三分法・引導線・框架・留白</p>
<div class="cols c2 top">
  <div>
    <h3 class="h3">每一法都寫成一句構圖指令，直接貼進提示詞</h3>
    <div class="plines">{blocks11}</div>
    <div class="card c-b"><h3>十二法速查</h3><div class="cb"><p>{lines(sq.replace(chr(10),' | '))}</p></div></div>
  </div>
  {IMG('g4-s11-thirds.jpg','林曉晴站在夜市畫面右側三分線上，燈串線條把視線引向她','3/4',cap='示範：三分法＋引導線（曉晴站在右側三分線上）',pos='50% 25%',cls='tall')}
</div>
{NOTE(11)}''')

# ============ 12 環境 ============
slide('環境六維：寫清楚在哪拍', f'''
<div class="cols c2 top">
  {IMG('g4-s12-environment.jpg','夜晚台北夜市，阿伯在鐵板前煎蚵仔煎冒著蒸氣，林曉晴站在攤前，人潮走動','16/9',cap='示意：一個畫面同時寫清空間、光影、色彩、動態')}
  <div class="six">
    <div class="d d-o"><b>空間</b><span>在哪、多大，加前中後景</span></div>
    <div class="d d-y"><b>光影</b><span>按秒寫變化 0–3 秒→3–8 秒</span></div>
    <div class="d d-b"><b>色彩</b><span>主色 60–80%、輔色 20–30%</span></div>
    <div class="d d-g"><b>動態</b><span>蒸氣、霓虹、人潮走動</span></div>
    <div class="d d-o"><b>聲音</b><span>環境音＋音效＋音樂基調</span></div>
    <div class="d d-y"><b>風格</b><span>寫實或風格化、年代地域</span></div>
  </div>
</div>
<p class="key"><b>Flow 有聲影片</b>聲音也要寫進去。聲音三層：夜市人聲＋鐵板滋滋聲＋輕快吉他</p>
{NOTE(12)}''')

# ============ 13 布光 ============
slide('布光：四光位＋六種經典', f'''
<p class="lede">四光位：主光・輔光（弱於主光）・輪廓光（從背後勾邊）・背景光</p>
<div class="tiles t6">
  <figure class="tile">{IMG('g5-s13-light1-rembrandt.jpg','林布蘭光示範：臉頰出現三角光斑','3/4')}<figcaption><b>林布蘭光</b><span>側前 45°<br>眼下三角光斑</span></figcaption></figure>
  <figure class="tile">{IMG('g5-s13-light2-butterfly.jpg','蝴蝶光示範：正前上方打光','3/4')}<figcaption><b>蝴蝶光</b><span>正前上方<br>鼻子下方小陰影</span></figcaption></figure>
  <figure class="tile">{IMG('g5-s13-light3-split.jpg','分割光示範：半臉亮半臉暗','3/4')}<figcaption><b>分割光</b><span>正側 90°<br>半臉亮半臉暗</span></figcaption></figure>
  <figure class="tile">{IMG('g5-s13-light4-loop.jpg','環形光示範：柔和自然','3/4')}<figcaption><b>環形光</b><span>最通用<br>柔和自然</span></figcaption></figure>
  <figure class="tile">{IMG('g5-s13-light5-flat.jpg','平光示範：均勻少陰影','3/4')}<figcaption><b>平光</b><span>美妝直播<br>均勻少陰影</span></figcaption></figure>
  <figure class="tile">{IMG('g5-s13-light6-threepoint.jpg','三點布光示範：髮絲有亮邊','3/4')}<figcaption><b>三點布光</b><span>主＋輔＋輪廓<br>髮絲有亮邊</span></figcaption></figure>
</div>
<p class="key"><b>最省錢</b>窗光＝柔光箱＋反光板＋遮光板；軟光溫柔、硬光戲劇</p>
{NOTE(13)}''')

# ============ 14 畫質 ============
slide('畫質只管三件事', f'''
<p class="lede">畫質參數不是拉滿就對。在 Flow 生成前寫好；碼率編碼交給 CapCut 匯出。</p>
<div class="cols c3">
  {CARD('① 先選畫面比例','<p>生成前選好 9:16 直式或 16:9 橫式<br>事後才改會裁到主角，畫幅要先鎖死</p>','o')}
  {CARD('② 色溫＋電影感','<p>寫實 5000–5500K、復古 3200K<br>寫「電影感、真實皮膚紋理、細顆粒」</p>','y')}
  {CARD('③ 避免塑膠臉','<p>避免：塑膠皮膚<br>（銳度、降噪別拉滿）</p>','b')}
</div>
<div class="cols c2">
  {IMG('g5-s14-ratio-devices.jpg','手機直式畫面與平板橫式畫面都顯示夜市裡的林曉晴，比較 9:16 與 16:9','16/9',cap='畫面比例：9:16 與 16:9')}
  {IMG('g3-s8-shot4-close.jpg','林曉晴近景，皮膚質感真實','4/3',cap='真實皮膚，不是塑膠臉',pos='50% 25%')}
</div>
<p class="key"><b>CapCut 匯出參考</b>H.265 上網、全高清碼率 5–8M；碼率、編碼不用在 Flow 煩惱。</p>
{CAVEAT('Flow 比例設定的位置以上課當天畫面為準')}
{NOTE(14)}''')

# ============ 15 電影參考 ============
films = [('《悲情城市》',), ('《那些年，我們一起追的女孩》',), ('《海角七號》',)]
boxes = [sh.text_frame.text for sh in walk(slides[14].shapes) if sh.has_text_frame and sh.text_frame.text.startswith('可參考的風格方向')]
assert len(boxes) == 3

fcards = ''
for (name,), bx, col in zip(films, boxes, ['o', 'y', 'b']):
    a, b = [x.strip() for x in bx.split('\n')[:2]]
    fcards += CARD(e(name), f'<p>{e(a)}</p><p class="apply">{e(b)}</p>', col)
slide('電影參考：抄決策，不抄畫面', f'''
<p class="lede">五維：視覺風格・鏡頭語言・敘事節奏・光影氛圍・畫質質感；最多融合兩部</p>
<div class="cols c2 top">
  <div class="stack">
    {fcards}
  </div>
  <div class="stack">
    {IMG('g5-s15-style-demo.jpg','林曉晴坐在夜市桌邊，沉靜寫實、低飽和暖色調','3/4',cap='風格套用示範：沉靜寫實・低飽和暖色',pos='50% 25%',cls='tall')}
    {CARD('四步驟','<p>選對片 → 挑特徵鮮明的 → 拆解 → 寫成指令</p>','g')}
  </div>
</div>
<p class="small">只談風格方向、不放劇照；參考太多部會互相打架。</p>
{NOTE(15)}''')

# ============ 16 負面提示詞 ============
p16 = paras(16, '避免：')[0]
cats = paras(16, '主體：五官扭曲')[0].split(' | ') if ' | ' in paras(16, '主體：五官扭曲')[0] else paras(16, '主體：五官扭曲')
cats = [x for x in re.split(r'\s*\|\s*|\n', '\n'.join(paras(16, '主體：五官扭曲'))) if x.strip()]
cat_rows = ''.join(f'<li><b>{e(c.split("：",1)[0])}</b>{e(c.split("：",1)[1])}</li>' for c in cats)
fallback = [l for l in notes(16) if l.startswith('通用兜底詞')][0]
slide('負面提示詞：結尾寫「避免：…」', f'''
<p class="lede">Flow 沒有獨立的負面欄位 → 寫在提示詞最後一行</p>
{CAVEAT()}
<div class="cols c2 top">
  <div>
    <h3 class="h3">① 六大類：照這六格挑要避免的</h3>
    <ul class="six-cats">{cat_rows}</ul>
    <h3 class="h3">② 通用兜底詞＋別堆：20–50 個詞</h3>
    {P('p16-avoid','結尾的「避免：…」（中文範例）',p16)}
    <p class="small">{e(fallback)}</p>
    <p class="key"><b>原則</b>致命的放前面、跟正面一一對應、按場景增減；別跟正面矛盾、別硬套模板</p>
  </div>
  {IMG('g6-s16-lin-oyster-omelette.jpg','林曉晴在夜市端著蚵仔煎，手指正常、皮膚真實','3/4',cap='兜底後：手指正常、皮膚真實',pos='50% 30%',cls='tall')}
</div>
{NOTE(16)}''')

# ============ 17 完整範例 ============
p17 = '\n'.join(paras(17, '鏡頭類型：近景，16:9'))
nl = notes(17)
i0 = next(i for i, l in enumerate(nl) if l.startswith('鏡頭類型：近景'))
i1 = next(i for i, l in enumerate(nl) if l.startswith('說明：'))
assert '\n'.join(nl[i0:i1]) == p17, '第 17 頁提示詞與備忘稿不一致'
explain17 = nl[i1]
slide('完整範例：一句話長成九件套', f'''
<p class="lede">同一鏡，一層一層加上去</p>
<div class="cols c4">
  {CARD('① 一句話（許願）','<p>「女孩在夜市吃蚵仔煎」</p><p class="miss">光沒方向、主角像貼上去</p>','r')}
  {CARD('② ＋拍什麼','<p>主體：貼上完整角色檔案<br>動作：一鏡一個動作</p>','o')}
  {CARD('③ ＋怎麼拍','<p>鏡頭類型＋鏡頭語言<br>環境（含聲音）＋光影</p>','y')}
  {CARD('④ ＋拍成什麼樣','<p>畫質＋電影參考<br>最後一行「避免：…」</p>','b')}
</div>
<h3 class="h3">完整 Flow 提示詞（整段複製貼上）</h3>
{P('p17-full','完整九件套提示詞（整段複製貼上）',p17,bold=True)}
<p class="small">角色檔案整段貼上，不寫「同上」；與第 5 頁相同。</p>
<p class="small">{e(explain17)}</p>
{NOTE(17, cut_from='完整提示詞如下')}''')

# ============ 18 ChatGPT ============
p18 = '\n'.join(paras(18, '你是 AI 影片分鏡導演'))
nl = notes(18)
j0 = next(i for i, l in enumerate(nl) if l.startswith('你是 AI 影片分鏡導演'))
j1 = next(i for i, l in enumerate(nl) if l.startswith('拿到結果後'))
assert '\n'.join(nl[j0:j1]) == p18, '第 18 頁範本與備忘稿不一致'
slide('用 ChatGPT 寫九件套', f'''
<p class="lede">先分鏡，再寫提示詞：把故事丟給 ChatGPT，照九件套拆成每一鏡</p>
<div class="cols c2 top">
  <div>
    <h3 class="h3">提示詞範本（整段複製，改［　］裡的內容）</h3>
    {P('p18-template','ChatGPT 提示詞範本',p18)}
  </div>
  <div class="stack">
    {IMG('g6-s18-storyboard-desk.jpg','一位學員在桌前用平板和筆記本寫分鏡','4/3',pos='50% 30%')}
    {CARD('回傳後逐鏡檢查，再貼進 Flow','<ul class="chk"><li>角色外觀每鏡都寫全，沒有「同上」</li><li>台詞是台灣口語、15 字內</li><li>每鏡一個程式碼框，最後有「避免：…」</li></ul>','g')}
  </div>
</div>
{NOTE(18, cut_from='提示詞範本全文如下')}''')

# ============ 19 課堂練習 ============
p19 = '\n'.join(x for ln in paras(19, '鏡頭類型：［景別') for x in ln.split('　') if x.strip())
slide('課堂練習：一鏡九件套', f'''
<p class="lede">每人寫一鏡，用手機／平板 Flow 生成一次（約 10 點）</p>
<div class="cols c2 top">
  <div class="stack">
    {CARD('① 寫','<p>照下方填空寫一鏡<br>角色檔案整段貼上，不寫「同上」</p>','o')}
    {CARD('② 生成','<p>Flow 只生 1 支<br>Veo 3.1 Lite 每 8 秒 10 點；免費每天 50 點不累積</p>','y')}
    {CARD('③ 檢查','<p>哪件沒寫清楚就補哪件<br>對照九件套，改一處再看差在哪</p>','b')}
  </div>
  {IMG('g7-s19-class-practice.jpg','教室裡一位學員用平板練習寫提示詞','3/4',cap='手機／平板就能練',pos='50% 25%',cls='tall')}
</div>
<h3 class="h3">填空模板</h3>
{P('p19-fill','填空模板（每個［　］改成你的內容）',p19,bold=True)}
{CAVEAT('點數與按鈕位置以上課當天畫面為準')}
{NOTE(19, cut_from='填空模板')}''')

# ============ 20 總結 ============
order = [l for l in paras(20, '撰寫順序') ]
slide('總結：模型不是導演，你才是', f'''
<div class="cols c2 top">
  <div>
    <h3 class="h3">撰寫順序（照這個順序寫，就不會漏）</h3>
    <ol class="order">
      <li><b>內容動作</b>主體檔案＋一個動作</li>
      <li><b>鏡頭</b>景別、角度、運鏡</li>
      <li><b>環境光</b>空間、聲音、布光</li>
      <li><b>畫質</b>比例、色溫、避免塑膠臉</li>
      <li><b>電影參考</b>統一風格，最多兩部</li>
      <li><b>負面兜底</b>結尾寫「避免：…」</li>
    </ol>
    <p class="key"><b>管得住結構，管不住審美</b>多看片</p>
    <p class="key"><b>導演是你，不是模型</b>模型是沒主見的攝影、美術、燈光：你不給，它就自己編</p>
  </div>
  {IMG('g7-s20-lin-director.jpg','林曉晴在夜市燈籠下轉身微笑','3/4',pos='50% 25%',cls='tall')}
</div>
{NOTE(20)}''')

# 驗證：撰寫順序文字都對得上投影片
t20 = '\n'.join(order)
for k in ['內容動作','鏡頭','環境光','畫質','電影參考','負面兜底']:
    assert k in t20

# ============ 組頁 ============
toc = ''.join(f'<li><button type="button" data-go="{i+1}"><span class="tn">{i+1}</span><span class="tt">{e(t)}</span></button></li>' for i, (t, _) in enumerate(S))
total = len(S)
page = f'''<!DOCTYPE html>
<html lang="zh-Hant-TW">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Google Flow 提示詞九件套｜社區大學 AI 漫劇實作課</title>
<meta name="description" content="社區大學 AI 漫劇實作課（講師 林文彬）：Google Flow 提示詞九件套，讓 AI 漫劇從「許願」變「下指令」。每段提示詞都能一鍵複製。">
<meta name="theme-color" content="#2b2d33">
<meta property="og:title" content="Google Flow 提示詞九件套">
<meta property="og:description" content="講師 林文彬｜讓 AI 漫劇從「許願」變「下指令」">
<meta property="og:image" content="assets/img/g1-s1-classroom.jpg">
<script>document.documentElement.classList.add('js')</script>
<link rel="stylesheet" href="css/style.css">
</head>
<body>
<div id="progress" aria-hidden="true"><div id="bar"></div></div>
<main id="deck" data-total="{total}">
{chr(10).join(h for _, h in S)}
</main>
<nav id="controls" aria-label="翻頁">
  <button type="button" id="prev" aria-label="上一頁"><span aria-hidden="true">‹</span> 上一頁</button>
  <button type="button" id="tocbtn" aria-haspopup="dialog" aria-label="開啟目錄"><span aria-hidden="true">☰</span> <span id="pgno" aria-live="polite">1 / {total}</span></button>
  <button type="button" id="next" aria-label="下一頁">下一頁 <span aria-hidden="true">›</span></button>
</nav>
<div id="toc" class="toc" role="dialog" aria-modal="true" aria-label="目錄・跳頁" hidden>
  <div class="toc-panel">
    <div class="toc-head"><h2>目錄・跳頁</h2><button type="button" id="tocclose" aria-label="關閉目錄">✕</button></div>
    <ol>{toc}</ol>
  </div>
</div>
<div id="toast" role="status" aria-live="polite"></div>
<noscript><p class="nojs">此教學頁需要開啟 JavaScript 才能翻頁與一鍵複製。</p></noscript>
<script src="js/main.js"></script>
</body>
</html>
'''
open(OUT, 'w', encoding='utf-8').write(page)
print('slides', total, 'prompts', len(PROMPT_IDS), PROMPT_IDS)
