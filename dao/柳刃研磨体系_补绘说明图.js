// Builds the explanatory diagrams for the chapters with no figure in the source
// set (ch.6 裏押し, ch.7 カエリ, ch.8 面直し, ch.9 SOP, ch.12 修形).
//
// Sizing rule: each image is displayed 17 cm wide in the document, so the
// physical text size is (fontCSS / 1040) * 17 cm. To land body text at ~10 pt
// (0.353 cm) the CSS font must be >= ~21 px — NOT the 12-13 px that looks right
// on screen. Each diagram is therefore split into two shorter parts so the tall
// consequence of big type still fits the page at full width.
const { chromium } = require("playwright");

const W = 1040;
const CSS = `
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:"WenQuanYi Zen Hei","Microsoft YaHei",sans-serif;background:#fff;
     color:#1a1a1a;width:${W}px;padding:22px 24px 26px}
.hd{background:#1F3864;color:#fff;padding:13px 18px;border-radius:5px;font-size:31px;font-weight:700}
.sub{color:#4a4a4a;font-size:20px;line-height:1.55;margin:11px 3px 17px}
.row{display:flex;gap:15px;margin-bottom:15px}
.card{border:2px solid #C9D2E0;border-radius:7px;padding:14px 16px;flex:1;background:#fff}
.card.ok{border-color:#2E6B36;background:#F2F8F3}
.card.ng{border-color:#9C2B2B;background:#FBF2F2}
.card.warn{border-color:#B7791F;background:#FDF8EE}
.ct{font-weight:700;font-size:23px;margin-bottom:10px}
.ct.ok{color:#2E6B36}.ct.ng{color:#9C2B2B}.ct.warn{color:#B7791F}.ct.b{color:#2F5496}
.tx{font-size:20px;line-height:1.7}
.tx b{color:#1F3864}
.lbl{font-size:11.5px;fill:#444}
.lbl.r{fill:#9C2B2B}.lbl.g{fill:#2E6B36}
.chain{background:#FBF2F2;border-left:8px solid #9C2B2B;border-radius:5px;padding:15px 20px;font-size:20.5px;line-height:1.95}
.note{background:#EEF2F8;border-left:8px solid #2F5496;border-radius:5px;padding:15px 20px;font-size:20.5px;line-height:1.8}
.step{display:flex;margin-bottom:9px}
.sn{background:#1F3864;color:#fff;font-weight:700;font-size:21px;min-width:104px;
    display:flex;align-items:center;justify-content:center;border-radius:5px 0 0 5px}
.sb{border:2px solid #C9D2E0;border-left:none;border-radius:0 5px 5px 0;padding:11px 16px;flex:1}
.sb .t{font-weight:700;font-size:21.5px;color:#1F3864;margin-bottom:4px}
.sb .d{font-size:19px;line-height:1.65;color:#333}
.gate{font-size:18.5px;color:#9C2B2B;font-weight:700;margin:3px 0 11px 116px;line-height:1.5}
table{border-collapse:collapse;width:100%;font-size:19px}
th{background:#1F3864;color:#fff;padding:9px 12px;text-align:left;font-weight:700}
td{border:1.5px solid #C9D2E0;padding:9px 12px;vertical-align:top;line-height:1.6}
`;

// SVG helper: author at natural coordinates, emit scaled up so the labels keep
// pace with the enlarged body type.
const K = 1.85;
const svg = (w, h, inner) =>
  `<svg width="${Math.round(w * K)}" height="${Math.round(h * K)}"><g transform="scale(${K})">${inner}</g></svg>`;
const stone = (x, y, w, h = 13) => `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#9aa3ad"/>`;

// Back-of-blade cross-section: narrow rim, hollow (裏すき), uraoshi contact band.
function backSection(landW, hollowDepth, label, tone) {
  const x0 = 14, Wb = 232, top = 22, bot = 58, rim = 16;
  const hx0 = x0 + rim, hx1 = x0 + Wb - landW, hd = hollowDepth;
  const col = tone === "ok" ? "#2E6B36" : tone === "warn" ? "#B7791F" : "#9C2B2B";
  return svg(262, 108, `
    ${stone(4, 58, 254, 13)}
    <path d="M ${x0} ${top} L ${x0 + Wb} ${top} L ${x0 + Wb} ${bot} L ${hx1} ${bot}
             C ${hx1 - 20} ${bot} ${hx1 - 24} ${bot - hd} ${(hx0 + hx1) / 2} ${bot - hd}
             C ${hx0 + 24} ${bot - hd} ${hx0 + 20} ${bot} ${hx0} ${bot} L ${x0} ${bot} Z"
          fill="#dfe4ea" stroke="#4a535d" stroke-width="1.8"/>
    <line x1="${hx1}" y1="${bot}" x2="${x0 + Wb}" y2="${bot}" stroke="${col}" stroke-width="5"/>
    <line x1="${x0}" y1="${bot}" x2="${hx0}" y2="${bot}" stroke="${col}" stroke-width="5"/>
    <text class="lbl" x="${(hx0 + hx1) / 2}" y="${bot - hd - 6}" text-anchor="middle">裏すき（背面凹槽）</text>
    <text class="lbl" x="${x0 + Wb}" y="${top - 7}" text-anchor="end">刃先 ▸</text>
    <text class="lbl" x="${x0}" y="${top - 7}">◂ 刀背</text>
    <text class="lbl" style="fill:${col};font-weight:700" x="${x0 + Wb - landW / 2}" y="${bot + 19}"
          text-anchor="middle">裏押し带 ${label}</text>
    <text class="lbl" x="128" y="${bot + 36}" text-anchor="middle" style="fill:#888">砥石（凹深经放大表示）</text>`);
}

const D = {};

D["fig6-1a"] = `
<div class="hd">图 6-1（一）　背面结构：裏押し带的宽度是唯一指标</div>
<div class="sub">柳刃背面不是一整块平面。砥石真正接触的只是凹面外围的一条窄带 —— 这条带的宽度，就是判断背面有没有被磨过头的唯一指标。</div>
<div class="row">
  <div class="card ok"><div class="ct ok">√ 正常：窄而连续</div>${backSection(28, 19, "窄", "ok")}
    <div class="tx">外围一圈窄而连续的研磨带，中间仍然明显保留 <b>裏すき</b>。这是磨完擦干、在灯光下应该看到的状态。</div></div>
  <div class="card warn"><div class="ct warn">※ 警戒：带开始变宽</div>${backSection(68, 11, "变宽", "warn")}
    <div class="tx">「背面亮亮的平面越来越宽」不是磨得漂亮，而是<b>磨多了</b>。出现这个信号就应立即减少裏押し量。</div></div>
  <div class="card ng"><div class="ct ng">× 失控：裏すき 被吃掉</div>${backSection(116, 4, "很宽", "ng")}
    <div class="tx">凹槽被磨浅甚至接近消失。这一步<b>无法靠普通磨刀恢复</b>，需要专业研ぎ師重新做裏すき。</div></div>
</div>`;

D["fig6-1b"] = `
<div class="hd">图 6-1（二）　裏押し 的失控链条与三条铁律</div>
<div class="chain"><b>失控链条（每一步都不可逆）：</b><br>
每做一次裏押し都会永久磨掉一点钢　→　裏押し 区域越来越宽　→　裏すき 越来越浅　→　背面几何被破坏　→　不仅影响锋利度，还影响<b>食材脱离刀面的性能</b>　→　需要专业重做裏すき</div>
<div style="height:15px"></div>
<div class="row">
  <div class="card"><div class="ct b">三条铁律</div><div class="tx">
  ① 角度 ＝ <b>0°</b>，刀背面完全平贴，且砥石必须是平的。<br>
  ② 只用 <b>仕上砥</b> —— 荒砥、中砥磨削力太强，很容易做过头。<br>
  ③ <b>宁少勿多</b>，达到去毛刺的目的就停，不规定次数。</div></div>
  <div class="card"><div class="ct b">节奏：不是「正面 30 下、背面 30 下」</div><div class="tx">
  柳刃与双刃刀不同，不能理解成「正 1 下 → 背 1 下 × 20」。实际节奏是：<br>
  <b>正面完成精磨 → 背面 0° 轻触处理毛刺 → 检查 → 必要时重复极少次数</b></div></div>
</div>`;

const burr = (k) => svg(268, 86, `
  <path d="M18 18 L206 58 L18 64 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.6"/>
  ${k === 1 ? '<path d="M206 58 q15 3 19 12" stroke="#9C2B2B" stroke-width="3" fill="none"/><text class="lbl r" x="188" y="82">カエリ（翻向背面）</text>'
   : k === 2 ? '<path d="M206 58 q7 1 9 5" stroke="#9C2B2B" stroke-width="2" fill="none"/><text class="lbl r" x="196" y="82">返刃越来越小</text>'
   : '<circle cx="208" cy="58" r="7" fill="none" stroke="#2E6B36" stroke-width="2"/><text class="lbl g" x="186" y="82">两侧几何真正交汇</text>'}`);

D["fig7-1a"] = `
<div class="hd">图 7-1（一）　カエリ 的全周期：先要有，再变小，最后必须归零</div>
<div class="sub">同一个东西，在 #1000 是成功信号，在最终阶段是失败残留。分不清这一点，就会出现「刚磨完锋利得吓人，切几刀突然变钝」。</div>
<div class="row">
  <div class="card"><div class="ct b">① 建立期　#1000</div>${burr(1)}
  <div class="tx"><b>必须出现。</b>从 アゴ → 中段 → 前段 → 切先，整条刃线都摸到<b>细小而连续</b>的返刃 —— 这是「已经磨到刃口」的唯一可靠信号。</div></div>
  <div class="card"><div class="ct b">② 缩小期　#3000～#6000</div>${burr(2)}
  <div class="tx">目标是让它<b>越来越小、越来越难感觉到</b>。如果 #6000 还能摸到很大的毛刺，通常说明<b>压力太大或磨得太多</b>。</div></div>
  <div class="card"><div class="ct b">③ 归零期　最终</div>${burr(3)}
  <div class="tx"><b>必须彻底消失。</b>靠 0° 极轻的 <b>裏押し</b> 去除，而不是把它从正面翻到背面、再从背面翻回正面。</div></div>
</div>`;

D["fig7-1b"] = `
<div class="hd">图 7-1（二）　虚假锋利，以及怎么摸返刃</div>
<div class="row">
  <div class="card ng"><div class="ct ng">× 留着毛刺＝虚假锋利</div><div class="tx">
  刚磨完时返刃还是直的 → <b>摸起来异常锋利</b>；实际切割后返刃折断或翻倒 → <b>锋利度迅速下降</b>。<br><br>
  真正稳定的刃口应该是两侧几何真正交汇，<b>而不是靠一片薄薄的钢屑在切</b>。<br><br>
  <b>× 毛刺越大越好是错的</b> —— 大毛刺只意味着多磨掉了钢材。</div></div>
  <div class="card"><div class="ct b">怎么摸（以及绝对不能怎么摸）</div><div class="tx">
  √ 手指从<b>刀背方向垂直向刃口</b>轻滑，感觉到细微的「挂手 / 小台阶」即是返刃。<br><br>
  <span style="color:#9C2B2B">× <b>绝对不要沿刀刃长度方向左右滑手指</b> —— 会受伤。</span><br><br>
  分段确认：根部 √　中段 √　前段 √　刀尖 √。<b>哪段没有，只补哪段</b> —— 不要因为刀尖没出毛刺就把整把刀重新磨几十次。</div></div>
</div>`;

D["fig8-1a"] = `
<div class="hd">图 8-1（一）　凹砥石会把自己的曲率复制到刀上</div>
<div class="sub">柳刃的切刃、しのぎ筋 和 裏押し 全部依赖砥面的几何。砥石不平，就谈不上真正的 0° 平贴。</div>
<div class="row">
  <div class="card ok"><div class="ct ok">√ 平整砥石</div>${svg(280, 92, `
    <rect x="12" y="50" width="252" height="15" fill="#9aa3ad"/>
    <line x1="12" y1="50" x2="264" y2="50" stroke="#2E6B36" stroke-width="2.5"/>
    <path d="M26 20 L236 45 L26 49 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.5"/>
    <text class="lbl g" x="138" y="84" text-anchor="middle">切刃整面均匀接触 → 几何被正确维持</text>`)}</div>
  <div class="card ng"><div class="ct ng">× 中间凹陷的砥石</div>${svg(280, 92, `
    <path d="M12 50 Q138 74 264 50 L264 65 L12 65 Z" fill="#9aa3ad"/>
    <path d="M12 50 Q138 74 264 50" stroke="#9C2B2B" stroke-width="2.5" fill="none"/>
    <path d="M26 20 L236 45 L26 49 Z" fill="#d7dce2" stroke="#5a636d" stroke-width="1.5"/>
    <text class="lbl r" x="138" y="84" text-anchor="middle">你在用一个曲面修整刀的几何</text>`)}</div>
</div>
<div class="card"><div class="ct b">铅笔井字格法：判断砥石平不平</div>${svg(460, 104, [0, 1, 2].map((k) => {
  const x = 8 + k * 152, mode = k === 0 ? "all" : k === 1 ? "mid" : "none";
  let g = `<rect x="${x}" y="12" width="128" height="62" rx="3" fill="#e9edf1" stroke="#5a636d"/>`;
  const H = (yy, a, b) => `<line x1="${a}" y1="${yy}" x2="${b}" y2="${yy}" stroke="#333" stroke-width="1.6"/>`;
  const V = (xx, a, b) => `<line x1="${xx}" y1="${a}" x2="${xx}" y2="${b}" stroke="#333" stroke-width="1.6"/>`;
  if (mode === "all") g += H(32, x + 8, x + 120) + H(54, x + 8, x + 120) + V(x + 43, 18, 70) + V(x + 85, 18, 70);
  else if (mode === "mid") g += H(32, x + 38, x + 90) + H(54, x + 38, x + 90) + V(x + 43, 26, 62) + V(x + 85, 26, 62);
  const cap = k === 0 ? "① 画上井字格" : k === 1 ? "② 磨一会：四周先消失" : "③ 铅笔线全部消失";
  const col = k === 1 ? "r" : k === 2 ? "g" : "";
  const sub = k === 1 ? "中间还有＝中间凹了" : k === 2 ? "＝整面已经接触" : "";
  g += `<text class="lbl ${col}" x="${x + 64}" y="88" text-anchor="middle">${cap}</text>`;
  if (sub) g += `<text class="lbl ${col}" x="${x + 64}" y="100" text-anchor="middle">${sub}</text>`;
  return g;
}).join(""))}</div>`;

D["fig8-1b"] = `
<div class="hd">图 8-1（二）　裏押し 前的前提，与修正番手的配对</div>
<div class="card warn"><div class="ct warn">※ 裏押し 前，优先级最高的一件事：先确认砥石是平的</div><div class="tx">
正面研磨在凹砥石上还只是效率问题；<b>裏押し</b> 在凹砥石上，等于直接把曲率刻进背面几何 —— 而背面是不可逆的。</div></div>
<div style="height:15px"></div>
<div class="card"><div class="ct b">修正番手 ≠ 被修砥石番手</div><div class="tx">
Naniwa 的面直し砥石只有 #24 / #60 / #220，却正是用来修正砥面的。但 #5000 以上的仕上砥
<b>不应把粗金刚石板的表面直接当作最终工作面</b> —— 应再用平整的 #1000～#2000 <b>共ズリ</b> 调理表面。</div></div>
<div style="height:15px"></div>
<div class="note"><b>使用习惯：</b>不要总在砥石正中央工作（中间磨损特别快，很快形成凹槽）。主动利用整块砥石表面，前、中、后区域都使用。
<b>经常检查、小幅整平</b>，比「用十几次 → 凹得很严重 → 一次磨掉很多」合理得多。</div>`;

const STEPS = [
  ["STEP 1", "检查", "看四件事：刃先 有无崩口、卷刃；切先 形状是否正常；刃線 有无局部凹陷；裏すき 是否完整。", "有结构性问题 → 转入第 12 章修形；没有问题 → 不要碰粗砥"],
  ["STEP 2", "面直し（砥石整平）", "铅笔井字格法确认砥面。尤其准备做裏押し时，这一步优先级最高。", "铅笔线未均匀消失 → 继续整平，不要开始磨刀"],
  ["STEP 3", "#1000 建立刃口", "正面朝下，切刃贴住砥石原有角度；分段 アゴ → 中段 → 前段 → 切先，手指跟着研磨位置移动；中等压力。", "哪一段没有カエリ → 只补那一段，不要整把重磨"],
  ["STEP 4", "第一次 裏押し", "换到较细且已整平的砥石，背面 0° 完全平贴，轻压、少量。目的是处理カエリ，不是把背面磨亮。", "裏押し带变宽 → 立即停止"],
  ["STEP 5", "#3000 细化", "回正面，遵循原来的切刃几何，压力比 #1000 小。完成后再做一次非常轻的裏押し。", "锋利度反而下降 → 查刃先接触（第 10.4 节），不要「再磨 50 下」"],
  ["STEP 6", "#6000～#8000 仕上げ", "继续降低压力。若原刀就是ハマグリ刃，轻微维持它，而不是重新制造一个明显的二次刃角。", "出现一条很窄的亮线 → 抬角过头，正在制造小刃"],
  ["STEP 7", "最终去毛刺 → 验收", "正面极轻 → 背面 0° 极轻裏押し → 必要时重复极少次数。然后强光看刃口 → 摸返刃 → 切纸 → 实际切鱼。", "切纸锋利但切鱼卡 → 是切刃几何问题，不要继续磨刃口"],
];
const stepHtml = (a, b) => STEPS.slice(a, b).map(([n, t, d, g]) =>
  `<div class="step"><div class="sn">${n}</div><div class="sb"><div class="t">${t}</div><div class="d">${d}</div></div></div><div class="gate">└ ${g}</div>`).join("");

D["fig9-1a"] = `
<div class="hd">图 9-1（一）　柳刃磨刀 SOP：STEP 1–4</div>
<div class="sub">假设条件：右利手柳刃、正常变钝、无明显崩口。每一步的推进条件是「结果」，不是「次数」。红字是该步不满足时的处理。</div>
${stepHtml(0, 4)}`;

D["fig9-1b"] = `
<div class="hd">图 9-1（二）　柳刃磨刀 SOP：STEP 5–7</div>
${stepHtml(4, 7)}
<div class="note"><b>这不是每次必须执行的固定菜单。</b>刀只是轻微变钝，可以直接从 #3000 甚至 #6000 开始；
只有出现崩口或几何问题，才需要进入粗砥和修形。<b>起点由刀况决定。</b></div>`;

D["fig12-1a"] = `
<div class="hd">图 12-1（一）　不要磨低点，要降低它周围的高点</div>
<div class="sub">刃線 低点与 刃こぼれ 的修复逻辑完全一样。</div>
<div class="row">
  <div class="card ng"><div class="ct ng">× 错误：对着低点 / 缺口猛磨</div>${svg(420, 112, `
    <path d="M12 30 L188 30 Q208 30 214 48 Q220 30 238 30 L408 30" stroke="#5a636d" stroke-width="2" fill="none"/>
    <text class="lbl r" x="214" y="64" text-anchor="middle">↑ 只磨这里</text>
    <path d="M12 84 L168 84 Q214 84 214 100 Q214 84 260 84 L408 84" stroke="#9C2B2B" stroke-width="2.4" fill="none"/>
    <text class="lbl r" x="214" y="110" text-anchor="middle">缺口没了，但制造了一个更大的刃线低点</text>`)}
  <div class="tx">低点本身已经离开接触基准，<b>你越用力压它，也不一定磨得到</b>。</div></div>
  <div class="card ok"><div class="ct ok">√ 正确：把周围较高的区域逐渐降低</div>${svg(420, 112, `
    <path d="M12 30 L188 30 Q208 30 214 48 Q220 30 238 30 L408 30" stroke="#5a636d" stroke-width="2" fill="none"/>
    <path d="M52 30 L188 30 Q208 30 214 48" stroke="#2E6B36" stroke-width="2" stroke-dasharray="5 3" fill="none"/>
    <path d="M214 48 Q220 30 238 30 L374 30" stroke="#2E6B36" stroke-width="2" stroke-dasharray="5 3" fill="none"/>
    <text class="lbl g" x="214" y="64" text-anchor="middle">↑↑ 降低两侧的高点</text>
    <path d="M12 88 L104 88 Q214 88 324 88 L408 88" stroke="#2E6B36" stroke-width="2.4" fill="none"/>
    <text class="lbl g" x="214" y="110" text-anchor="middle">整条刃线重新连接成连续、平顺的曲线</text>`)}
  <div class="tx">修刃线的本质，是<b>把其他地方磨到与最低点重新协调</b>。这也解释了为什么严重低点的修复会损失不少刀宽。</div></div>
</div>
<div class="chain"><b>只完成一半：</b>缺口消失 / 刃线变直之后，刃口整体<b>往上退</b>了 —— 新的刃口位置更靠近刀身，那里的钢<b>更厚</b>。所以必须继续：<br>
刃线修复　→　<b>切刃减薄</b>　→　重新建立刃先　→　仕上げ　→　去 カエリ</div>`;

D["fig12-1b"] = `
<div class="hd">图 12-1（二）　切先 与 アゴ：最容易被磨坏的两处</div>
<table>
  <tr><th style="width:20%">部位</th><th style="width:38%">最常见的磨坏方式</th><th>正确做法</th></tr>
  <tr><td><b>切先</b></td><td>推出砥石边缘、刀尖压力过大、长期错误抬角 → 磨圆、磨低、逐渐消失</td>
      <td>压力明显减轻、手指移到刀尖附近、行程缩短；<b>刀尖始终留在砥石有效平面内</b>，宁可缩短行程。不要只磨尖端，否则越修越短</td></tr>
  <tr><td><b>アゴ</b></td><td>每次都从刀根开始、第一段压力最大 → 几十次后累积成局部内凹</td>
      <td>短行程 ＋ 控制压力 ＋ 经常检查刃线；<b>偶尔改变研磨的起始段</b>（如中段 → 刀根 → 前段 → 刀尖）</td></tr>
</table>
<div style="height:15px"></div>
<div class="chain"><b>停手边界：</b>明显大缺口 / 多个连续崩口 / 刀身弯曲 / 裏すき 已经异常 / 高价本焼柳刃需要大量削钢
—— 这时已经不是「磨锋利」，而是在重新塑造一把刀，建议交给专业研ぎ師。</div>`;

(async () => {
  const b = await chromium.launch({ executablePath: "/opt/pw-browsers/chromium" });
  const p = await b.newPage({ viewport: { width: W, height: 900 }, deviceScaleFactor: 2 });
  for (const [name, html] of Object.entries(D)) {
    await p.setContent(`<!doctype html><meta charset="utf-8"><style>${CSS}</style><body>${html}</body>`);
    await p.waitForTimeout(250);
    await (await p.$("body")).screenshot({ path: `diagrams/${name}.png` });
    console.log("rendered", name);
  }
  await b.close();
})();
