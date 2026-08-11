// Builds the five explanatory diagrams for the chapters that have no figure in
// the source set (ch.6 裏押し, ch.7 カエリ, ch.8 面直し, ch.9 SOP, ch.12 修形).
// Rendered with Chromium at 2x so the text stays crisp in the Word document.
const { chromium } = require("playwright");
const fs = require("fs");

const CSS = `
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:"WenQuanYi Zen Hei","Microsoft YaHei",sans-serif;background:#fff;
     color:#1a1a1a;width:1040px;padding:18px 20px 22px}
.hd{background:#1F3864;color:#fff;padding:9px 14px;border-radius:4px;font-size:19px;font-weight:700}
.sub{color:#555;font-size:12.5px;margin:7px 2px 13px}
.row{display:flex;gap:12px;margin-bottom:12px}
.card{border:1.5px solid #C9D2E0;border-radius:6px;padding:10px 12px;flex:1;background:#fff}
.card.ok{border-color:#2E6B36;background:#F2F8F3}
.card.ng{border-color:#9C2B2B;background:#FBF2F2}
.card.warn{border-color:#B7791F;background:#FDF8EE}
.ct{font-weight:700;font-size:14.5px;margin-bottom:7px}
.ct.ok{color:#2E6B36}.ct.ng{color:#9C2B2B}.ct.warn{color:#B7791F}.ct.b{color:#2F5496}
.tx{font-size:12.5px;line-height:1.65}
.tx b{color:#1F3864}
.lbl{font-size:11.5px;fill:#444}
.lbl.r{fill:#9C2B2B}.lbl.g{fill:#2E6B36}.lbl.b{fill:#2F5496}
.chain{background:#FBF2F2;border-left:5px solid #9C2B2B;border-radius:4px;padding:10px 14px;font-size:13px;line-height:1.9}
.note{background:#EEF2F8;border-left:5px solid #2F5496;border-radius:4px;padding:10px 14px;font-size:13px;line-height:1.75}
.step{display:flex;align-items:stretch;gap:0;margin-bottom:8px}
.sn{background:#1F3864;color:#fff;font-weight:700;font-size:14px;min-width:64px;
    display:flex;align-items:center;justify-content:center;border-radius:4px 0 0 4px}
.sb{border:1.5px solid #C9D2E0;border-left:none;border-radius:0 4px 4px 0;padding:8px 12px;flex:1}
.sb .t{font-weight:700;font-size:13.5px;color:#1F3864;margin-bottom:3px}
.sb .d{font-size:12px;line-height:1.6;color:#333}
.gate{font-size:12px;color:#9C2B2B;font-weight:700;margin:2px 0 8px 74px}
table{border-collapse:collapse;width:100%;font-size:12px}
th{background:#1F3864;color:#fff;padding:5px 8px;text-align:left;font-weight:700}
td{border:1px solid #C9D2E0;padding:5px 8px;vertical-align:top;line-height:1.55}
`;

// ---- shared SVG fragments -------------------------------------------------
const stone = (x, y, w, h = 13) =>
  `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#9aa3ad"/>`;

// Back-of-blade cross-section, spine on the left, edge on the right.
// The back is NOT flat: a narrow rim at the spine, a hollow (裏すき) in the
// middle, and the uraoshi contact band at the edge. Hollow depth is
// exaggerated for legibility — noted in the caption.
function backSection(landW, hollowDepth, label, tone) {
  const x0 = 22, W = 250, top = 26, bot = 62;   // blade body
  const rim = 18;                                // narrow rim at the spine side
  const hx0 = x0 + rim, hx1 = x0 + W - landW;    // hollow span
  const hd = hollowDepth;
  const col = tone === "ok" ? "#2E6B36" : tone === "warn" ? "#B7791F" : "#9C2B2B";
  return `<svg width="300" height="126">
    ${stone(8, 62, 284, 14)}
    <path d="M ${x0} ${top} L ${x0 + W} ${top} L ${x0 + W} ${bot}
             L ${hx1} ${bot}
             C ${hx1 - 22} ${bot} ${hx1 - 26} ${bot - hd} ${(hx0 + hx1) / 2} ${bot - hd}
             C ${hx0 + 26} ${bot - hd} ${hx0 + 22} ${bot} ${hx0} ${bot}
             L ${x0} ${bot} Z"
          fill="#dfe4ea" stroke="#4a535d" stroke-width="1.8"/>
    <line x1="${hx1}" y1="${bot}" x2="${x0 + W}" y2="${bot}" stroke="${col}" stroke-width="5"/>
    <line x1="${x0}" y1="${bot}" x2="${hx0}" y2="${bot}" stroke="${col}" stroke-width="5"/>
    <text class="lbl" x="${(hx0 + hx1) / 2}" y="${bot - hd - 6}" text-anchor="middle">裏すき（背面凹槽）</text>
    <text class="lbl" x="${x0 + W}" y="${top - 8}" text-anchor="end">刃先 ▸</text>
    <text class="lbl" x="${x0}" y="${top - 8}">◂ 刀背</text>
    <text class="lbl" style="fill:${col}" x="${x0 + W - landW / 2}" y="${bot + 22}"
          text-anchor="middle">裏押し带</text>
    <text class="lbl" style="fill:${col};font-weight:700" x="${x0 + W - landW / 2}" y="${bot + 36}"
          text-anchor="middle">${label}</text>
    <text class="lbl" x="150" y="${bot + 52}" text-anchor="middle" style="fill:#888">砥石（凹深经放大表示）</text>
  </svg>`;
}

// ---- diagram definitions --------------------------------------------------
const D = {};

D["fig6-1"] = `
<div class="hd">图 6-1　背面结构与「裏押し（背面平磨）」的失控链条</div>
<div class="sub">柳刃背面不是一整块平面。砥石真正接触的只是凹面外围的一条窄带 —— 这条带的宽度，就是判断背面有没有被磨过头的唯一指标。</div>
<div class="row">
  <div class="card ok"><div class="ct ok">√ 正常：窄而连续的裏押し带</div>
    ${backSection(30, 20, "窄", "ok")}
    <div class="tx">外围一圈窄而连续的研磨带，中间仍然明显保留 <b>裏すき（背面凹槽）</b>。
    这是磨完擦干、在灯光下应该看到的状态。</div></div>
  <div class="card warn"><div class="ct warn">※ 警戒：带开始变宽</div>
    ${backSection(72, 12, "变宽", "warn")}
    <div class="tx">「背面亮亮的平面越来越宽」不是磨得漂亮，而是<b>磨多了</b>。
    出现这个信号就应立即减少裏押し量。</div></div>
  <div class="card ng"><div class="ct ng">× 失控：裏すき 被吃掉</div>
    ${backSection(124, 5, "很宽", "ng")}
    <div class="tx">凹槽被磨浅甚至接近消失。这一步<b>无法靠普通磨刀恢复</b>，
    需要专业 <b>研ぎ師（磨刀师）</b> 重新做裏すき。</div></div>
</div>
<div class="chain">
<b>失控链条（每一步都不可逆）：</b><br>
每做一次裏押し都会永久磨掉一点钢　→　裏押し 区域越来越宽　→　裏すき 越来越浅　→　背面几何被破坏
　→　不仅影响锋利度，还影响<b>食材脱离刀面的性能</b>　→　需要专业重做裏すき
</div>
<div style="height:10px"></div>
<div class="row">
  <div class="card"><div class="ct b">三条铁律</div><div class="tx">
  ① 角度 ＝ <b>0°</b>，刀背面完全平贴，且砥石必须是平的。<br>
  ② 只用 <b>仕上砥（精磨砥石）</b> —— 荒砥、中砥磨削力太强，很容易做过头。<br>
  ③ <b>宁少勿多</b>，达到去毛刺的目的就停，不规定次数。</div></div>
  <div class="card"><div class="ct b">节奏：不是「正面 30 下、背面 30 下」</div><div class="tx">
  柳刃与双刃刀不同，不能理解成「正 1 下 → 背 1 下 × 20」。实际节奏是：<br>
  <b>正面完成精磨 → 背面 0° 轻触处理毛刺 → 检查 → 必要时重复极少次数</b></div></div>
</div>`;

D["fig7-1"] = `
<div class="hd">图 7-1　カエリ（返刃 / 毛刺）的全周期：先要有，再变小，最后必须归零</div>
<div class="sub">同一个东西，在 #1000 是成功信号，在最终阶段是失败残留。分不清这一点，就会出现「刚磨完锋利得吓人，切几刀突然变钝」。</div>
<div class="row">
  <div class="card"><div class="ct b">① 建立期　#1000</div>
  <svg width="290" height="92">
    <path d="M20 20 L215 62 L20 68 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.6"/>
    <path d="M215 62 q16 3 20 13" stroke="#9C2B2B" stroke-width="3" fill="none"/>
    <text class="lbl r" x="196" y="88">カエリ（翻向背面）</text>
    <text class="lbl" x="24" y="16">正面</text>
  </svg>
  <div class="tx"><b>必须出现。</b>从 アゴ（刀根）→ 中段 → 前段 → 切先（刀尖），
  整条刃线都摸到<b>细小而连续</b>的返刃 —— 这是「已经磨到刃口」的唯一可靠信号。
  <br><span style="color:#9C2B2B">× 毛刺越大越好是错的，大毛刺＝多磨掉了钢材。</span></div></div>

  <div class="card"><div class="ct b">② 缩小期　#3000～#6000</div>
  <svg width="290" height="92">
    <path d="M20 20 L215 62 L20 68 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.6"/>
    <path d="M215 62 q7 1 9 5" stroke="#9C2B2B" stroke-width="2" fill="none"/>
    <text class="lbl r" x="204" y="88">返刃越来越小</text>
    <text class="lbl" x="24" y="16">压力逐级降低</text>
  </svg>
  <div class="tx">目标是让它<b>越来越小、越来越难感觉到</b>。
  如果 #6000 还能摸到很大的毛刺，通常说明<b>压力太大或磨得太多</b>。</div></div>

  <div class="card"><div class="ct b">③ 归零期　最终</div>
  <svg width="290" height="92">
    <path d="M20 20 L218 63 L20 68 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.6"/>
    <circle cx="219" cy="63" r="7" fill="none" stroke="#2E6B36" stroke-width="2"/>
    <text class="lbl g" x="196" y="88">两侧几何真正交汇</text>
    <text class="lbl" x="24" y="16">0° 极轻裏押し</text>
  </svg>
  <div class="tx"><b>必须彻底消失。</b>靠 0° 极轻的 <b>裏押し（背面平磨）</b> 去除，
  而不是把它从正面翻到背面、再从背面翻回正面。</div></div>
</div>
<div class="row">
  <div class="card ng"><div class="ct ng">× 为什么留着毛刺＝虚假锋利</div><div class="tx">
  刚磨完时返刃还是直的 → <b>摸起来异常锋利</b>；实际切割后返刃折断或翻倒 → <b>锋利度迅速下降</b>。<br>
  真正稳定的刃口应该是两侧几何真正交汇，<b>而不是靠一片薄薄的钢屑在切</b>。</div></div>
  <div class="card"><div class="ct b">怎么摸（以及绝对不能怎么摸）</div><div class="tx">
  √ 手指从<b>刀背方向垂直向刃口</b>轻滑，感觉到细微的「挂手 / 小台阶」即是返刃。<br>
  <span style="color:#9C2B2B">× <b>绝对不要沿刀刃长度方向左右滑手指</b> —— 会受伤。</span><br>
  分段确认：根部 √　中段 √　前段 √　刀尖 √。<b>哪段没有，只补哪段。</b></div></div>
</div>`;

D["fig8-1"] = `
<div class="hd">图 8-1　面直し（砥石整平）：凹砥石会把自己的曲率复制到刀上</div>
<div class="sub">柳刃的切刃、しのぎ筋（镐线）和裏押し（背面平磨）全部依赖砥面的几何。砥石不平，就谈不上真正的 0° 平贴。</div>
<div class="row">
  <div class="card ok"><div class="ct ok">√ 平整砥石</div>
  <svg width="300" height="96">
    <rect x="16" y="52" width="268" height="16" fill="#9aa3ad"/>
    <line x1="16" y1="52" x2="284" y2="52" stroke="#2E6B36" stroke-width="2.5"/>
    <path d="M30 22 L250 47 L30 51 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.5"/>
    <text class="lbl g" x="150" y="88" text-anchor="middle">切刃整面均匀接触 → 几何被正确维持</text>
  </svg></div>
  <div class="card ng"><div class="ct ng">× 中间凹陷的砥石</div>
  <svg width="300" height="96">
    <path d="M16 52 Q150 76 284 52 L284 68 L16 68 Z" fill="#9aa3ad"/>
    <path d="M16 52 Q150 76 284 52" stroke="#9C2B2B" stroke-width="2.5" fill="none"/>
    <path d="M30 22 L250 47 L30 51 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.5"/>
    <text class="lbl r" x="150" y="88" text-anchor="middle">你在用一个曲面修整刀的几何</text>
  </svg></div>
</div>
<div class="row">
  <div class="card"><div class="ct b">铅笔井字格法：判断砥石平不平</div>
  <svg width="470" height="112">
    ${[0, 1, 2].map((k) => {
      const x = 12 + k * 155;
      const lines = k === 0 ? "all" : k === 1 ? "mid" : "none";
      let g = `<rect x="${x}" y="14" width="132" height="66" rx="3" fill="#e9edf1" stroke="#5a636d"/>`;
      const drawH = (yy, from, to) => `<line x1="${from}" y1="${yy}" x2="${to}" y2="${yy}" stroke="#333" stroke-width="1.6"/>`;
      const drawV = (xx, from, to) => `<line x1="${xx}" y1="${from}" x2="${xx}" y2="${to}" stroke="#333" stroke-width="1.6"/>`;
      if (lines === "all") {
        g += drawH(36, x + 8, x + 124) + drawH(58, x + 8, x + 124) + drawV(x + 44, 20, 74) + drawV(x + 88, 20, 74);
      } else if (lines === "mid") {
        g += drawH(36, x + 40, x + 92) + drawH(58, x + 40, x + 92) + drawV(x + 44, 30, 64) + drawV(x + 88, 30, 64);
      }
      const cap = k === 0 ? "① 画上井字格" : k === 1 ? "② 磨一会：四周先消失" : "③ 铅笔线全部消失";
      const col = k === 1 ? "r" : k === 2 ? "g" : "";
      const sub = k === 1 ? "中间还有＝中间凹了" : k === 2 ? "＝整面已经接触" : "";
      g += `<text class="lbl ${col}" x="${x + 66}" y="94" text-anchor="middle">${cap}</text>`;
      if (sub) g += `<text class="lbl ${col}" x="${x + 66}" y="107" text-anchor="middle">${sub}</text>`;
      return g;
    }).join("")}
  </svg></div>
  <div class="card warn"><div class="ct warn">※ 裏押し 前，优先级最高的一件事</div><div class="tx">
  <b>先确认砥石是平的。</b>正面研磨在凹砥石上还只是效率问题；
  <b>裏押し（背面平磨）</b> 在凹砥石上，等于直接把曲率刻进背面几何，而背面是不可逆的。<br><br>
  <b>修正番手 ≠ 被修砥石番手。</b>Naniwa 的面直し砥石只有 #24 / #60 / #220，
  却正是用来修正砥面的。但 #5000 以上的仕上砥不应把粗金刚石板的表面直接当作最终工作面 ——
  应再用平整的 #1000～#2000 <b>共ズリ（两石互磨）</b> 调理表面。</div></div>
</div>
<div class="note"><b>使用习惯：</b>不要总在砥石正中央工作（中间磨损特别快，很快形成凹槽）。
主动利用整块砥石表面，前、中、后区域都使用。<b>经常检查、小幅整平</b>，比「用十几次 → 凹得很严重 → 一次磨掉很多」合理得多。</div>`;

D["fig9-1"] = `
<div class="hd">图 9-1　一次完整的柳刃磨刀 SOP（右利手、正常变钝、无明显崩口）</div>
<div class="sub">每一步的推进条件是「结果」，不是「次数」。红字是该步不满足时的处理。</div>
${[
  ["STEP 1", "检查", "看四件事：刃先（有无崩口、卷刃）→ 切先（形状是否正常）→ 刃線（有无局部凹陷）→ 裏すき（是否完整）。", "有结构性问题 → 转入第 12 章修形；没有问题 → 不要碰粗砥"],
  ["STEP 2", "面直し（砥石整平）", "铅笔井字格法确认砥面。尤其准备做裏押し时，这一步优先级最高。", "铅笔线未均匀消失 → 继续整平，不要开始磨刀"],
  ["STEP 3", "#1000 建立刃口", "正面朝下，切刃贴住砥石原有角度；分段 アゴ → 中段 → 前段 → 切先，手指跟着研磨位置移动；中等压力。", "哪一段没有カエリ → 只补那一段，不要整把重磨"],
  ["STEP 4", "第一次 裏押し", "换到较细且已整平的砥石，背面 0° 完全平贴，轻压、少量。目的是处理カエリ，不是把背面磨亮。", "裏押し带变宽 → 立即停止"],
  ["STEP 5", "#3000 细化", "回正面，遵循原来的切刃几何，压力比 #1000 小。完成后再做一次非常轻的裏押し。", "锋利度反而下降 → 查刃先接触（见第 10.4 节），不要「再磨 50 下」"],
  ["STEP 6", "#6000～#8000 仕上げ", "继续降低压力。若原刀就是ハマグリ刃，轻微维持它，而不是重新制造一个明显的二次刃角。", "出现一条很窄的亮线 → 抬角过头，正在制造小刃"],
  ["STEP 7", "最终去毛刺 → 验收", "正面极轻 → 背面 0° 极轻裏押し → 必要时重复极少次数。然后强光看刃口 → 摸返刃 → 切纸 → 实际切鱼。", "切纸锋利但切鱼卡 → 是切刃几何问题，不要继续磨刃口"],
].map(([n, t, d, g]) => `<div class="step"><div class="sn">${n}</div><div class="sb"><div class="t">${t}</div><div class="d">${d}</div></div></div><div class="gate">└ ${g}</div>`).join("")}
<div class="note"><b>这不是每次必须执行的固定菜单。</b>刀只是轻微变钝，可以直接从 #3000 甚至 #6000 开始；
只有出现崩口或几何问题，才需要进入粗砥和修形。<b>起点由刀况决定。</b></div>`;

D["fig12-1"] = `
<div class="hd">图 12-1　修形的共同原则：不要磨低点，要降低它周围的高点</div>
<div class="sub">刃線（刃线）低点与刃こぼれ（崩刃 / 缺口）的修复逻辑完全一样，而且都只完成了一半 —— 后半程是重新减薄切刃。</div>
<div class="row">
  <div class="card ng"><div class="ct ng">× 错误：对着低点 / 缺口猛磨</div>
  <svg width="440" height="118">
    <path d="M14 34 L200 34 Q220 34 226 52 Q232 34 250 34 L426 34" stroke="#5a636d" stroke-width="2" fill="none"/>
    <text class="lbl r" x="226" y="70" text-anchor="middle">↑ 只磨这里</text>
    <path d="M14 88 L180 88 Q226 88 226 104 Q226 88 272 88 L426 88" stroke="#9C2B2B" stroke-width="2.4" fill="none"/>
    <text class="lbl r" x="226" y="116" text-anchor="middle">缺口没了，但制造了一个更大的刃线低点</text>
  </svg>
  <div class="tx">低点本身已经离开接触基准，<b>你越用力压它，也不一定磨得到</b>。</div></div>

  <div class="card ok"><div class="ct ok">√ 正确：把周围较高的区域逐渐降低</div>
  <svg width="440" height="118">
    <path d="M14 34 L200 34 Q220 34 226 52 Q232 34 250 34 L426 34" stroke="#5a636d" stroke-width="2" fill="none"/>
    <path d="M60 34 L200 34 Q220 34 226 52" stroke="#2E6B36" stroke-width="1.6" stroke-dasharray="4 3" fill="none"/>
    <path d="M226 52 Q232 34 250 34 L390 34" stroke="#2E6B36" stroke-width="1.6" stroke-dasharray="4 3" fill="none"/>
    <text class="lbl g" x="226" y="70" text-anchor="middle">↑↑ 降低两侧的高点</text>
    <path d="M14 92 L110 92 Q226 92 342 92 L426 92" stroke="#2E6B36" stroke-width="2.4" fill="none"/>
    <text class="lbl g" x="226" y="116" text-anchor="middle">整条刃线被重新连接成连续、平顺的曲线</text>
  </svg>
  <div class="tx">修刃线的本质，是<b>把其他地方磨到与最低点重新协调</b>。
  这也解释了为什么严重低点的修复会损失不少刀宽。</div></div>
</div>
<div class="chain"><b>只完成一半：</b>缺口消失 / 刃线变直之后，刃口整体<b>往上退</b>了 ——
新的刃口位置更靠近刀身，那里的钢<b>更厚</b>。所以必须继续：<br>
刃线修复　→　<b>切刃减薄</b>　→　重新建立刃先　→　仕上げ（精磨）　→　去 カエリ（返刃 / 毛刺）
<br><span style="font-size:12px">这一步很多新手会漏掉，结果是「刃线很直，却更不好切了」。</span></div>
<div style="height:10px"></div>
<table>
  <tr><th style="width:22%">部位</th><th style="width:39%">最常见的磨坏方式</th><th>正确做法</th></tr>
  <tr><td><b>切先（刀尖）</b></td><td>推出砥石边缘、刀尖压力过大、长期错误抬角 → 磨圆、磨低、逐渐消失</td>
      <td>压力明显减轻、手指移到刀尖附近、行程缩短；<b>刀尖始终留在砥石有效平面内</b>，宁可缩短行程。不要只磨尖端，否则越修越短</td></tr>
  <tr><td><b>アゴ（刀根）</b></td><td>每次都从刀根开始、第一段压力最大 → 几十次后累积成局部内凹</td>
      <td>短行程 ＋ 控制压力 ＋ 经常检查刃线；<b>偶尔改变研磨的起始段</b>（如中段 → 刀根 → 前段 → 刀尖）</td></tr>
  <tr><td colspan="3" style="background:#FBF2F2"><b style="color:#9C2B2B">停手边界：</b>
      明显大缺口 / 多个连续崩口 / 刀身弯曲 / 裏すき 已经异常 / 高价本焼柳刃需要大量削钢
      —— 这时已经不是「磨锋利」，而是在重新塑造一把刀，建议交给专业研ぎ師（磨刀师）。</td></tr>
</table>`;

(async () => {
  const b = await chromium.launch({ executablePath: "/opt/pw-browsers/chromium" });
  const p = await b.newPage({ viewport: { width: 1040, height: 900 }, deviceScaleFactor: 2 });
  for (const [name, html] of Object.entries(D)) {
    await p.setContent(`<!doctype html><meta charset="utf-8"><style>${CSS}</style><body>${html}</body>`);
    await p.waitForTimeout(300);
    const el = await p.$("body");
    await el.screenshot({ path: `diagrams/${name}.png` });
    console.log("rendered", name);
  }
  await b.close();
})();
