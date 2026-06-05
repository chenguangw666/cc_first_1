const pptxgen = require("pptxgenjs");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 inch

const C = {
  primary: "2D2D44",
  accent: "C9615F",
  gold: "D4A353",
  sage: "8A9A7D",
  text: "2D2D44",
  textSec: "5A5A72",
  textMuted: "9A9AB0",
  bgMain: "F7F3EE",
  bgCard: "FFFFFF",
  bgDark: "1A1A2E",
  accentLight: "F5E0DF",
  goldLight: "FAF3E4",
  sageSoft: "D5DFCD",
};

function addPageNum(slide, num, total) {
  slide.addText(`${num} / ${total}`, {
    x: 10.8, y: 7.0, w: 2.0, h: 0.4,
    fontSize: 9, color: C.textMuted, align: "right",
    fontFace: "Inter",
  });
}

const TOTAL = 14;

// ==============================
// SLIDE 1 - 封面
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgDark };

  // 顶部装饰条
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.06, fill: { color: C.accent } });

  s.addText("JOURNAL CLUB · 组会汇报", {
    x: 1.2, y: 1.6, w: 6, h: 0.4,
    fontSize: 10, color: "E8A7A5", fontFace: "Inter",
    letterSpacing: 2,
  });
  s.addText("感知者性别与社会经济地位\n如何塑造内隐亲富偏见", {
    x: 1.2, y: 2.2, w: 10, h: 1.8,
    fontSize: 32, color: "FFFFFF", fontFace: "Inter", bold: true,
    lineSpacingMultiple: 1.25,
  });
  s.addText([
    { text: "社会经济地位", options: { color: C.gold, bold: true } },
  ], {
    x: 1.2, y: 2.2, w: 10, h: 1.8,
    fontSize: 14,
  });
  s.addText("A Registered Report on How Implicit Pro-Rich Bias\nIs Shaped by the Perceiver's Gender and Socioeconomic Status", {
    x: 1.2, y: 4.0, w: 10, h: 0.8,
    fontSize: 13, color: "B0B0C0", fontFace: "Inter", italic: true,
    lineSpacingMultiple: 1.4,
  });
  // 分隔线
  s.addShape(pptx.ShapeType.rect, { x: 1.2, y: 5.0, w: 0.6, h: 0.03, fill: { color: C.accent } });

  s.addText([
    { text: "Bradley D. Mattan", options: { bold: true, color: "C0C0D0" } },
    { text: ", Jasmin Cloutier · 2020", options: { color: "808090" } },
    { text: "\nJournal of Experimental Social Psychology, 87, 103918", options: { color: "808090", italic: true } },
  ], {
    x: 1.2, y: 5.3, w: 8, h: 0.7,
    fontSize: 11, fontFace: "Inter", lineSpacingMultiple: 1.5,
  });
}

// ==============================
// SLIDE 2 - 目录
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("OUTLINE", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("汇报提纲", {
    x: 0.8, y: 0.9, w: 6, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  const items = [
    "研究背景", "研究假设", "研究方法",
    "验证性分析 · 隐性", "探索性分析 · 显性", "隐性与显性的分歧",
    "讨论与结论", "不足与展望", "讨论 & 提问",
  ];
  items.forEach((label, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.8 + col * 4.0;
    const y = 1.8 + row * 1.0;

    // 编号圆圈
    s.addShape(pptx.ShapeType.ellipse, {
      x: x, y: y + 0.05, w: 0.4, h: 0.4,
      fill: { color: C.accentLight },
    });
    s.addText(String(i + 1), {
      x: x, y: y + 0.05, w: 0.4, h: 0.4,
      fontSize: 12, color: C.accent, bold: true, align: "center", valign: "middle",
    });
    s.addText(label, {
      x: x + 0.55, y: y + 0.05, w: 3.0, h: 0.4,
      fontSize: 13, color: C.primary, fontFace: "Inter", valign: "middle",
    });
  });

  addPageNum(s, 2, TOTAL);
}

// ==============================
// SLIDE 3 - 研究假设
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("HYPOTHESES", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("研究假设", {
    x: 0.8, y: 0.9, w: 6, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  const hyps = [
    { label: "H1 · 收入调节", title: "收入增加提升男性的亲富偏见", desc: "男性对资源控制更敏感，收入越高→内隐亲富偏见越强；女性则较弱。", color: C.accent },
    { label: "H2 · 三方交互", title: "性别 × 收入 × 教育交互", desc: "三者共同调节内隐偏见；教育在低收入群体中起缓冲作用。", color: C.gold },
    { label: "H3 · 教育缓冲", title: "教育水平调节低收入偏见", desc: "低收入者中，高教育→更弱亲富偏见（社会流动性认知中介）。", color: C.sage },
  ];

  hyps.forEach((h, i) => {
    const x = 0.8 + i * 4.1;
    // 卡片背景
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.8, w: 3.7, h: 2.6,
      fill: { color: C.bgCard }, shadow: { type: "outer", blur: 4, offset: 1, color: "D0D0D0" },
    });
    // 顶部色条
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.8, w: 3.7, h: 0.06,
      fill: { color: h.color },
    });
    s.addText(h.label, {
      x: x + 0.3, y: 2.1, w: 3.2, h: 0.35,
      fontSize: 10, color: h.color, fontFace: "Inter", bold: true, letterSpacing: 1,
    });
    s.addText(h.title, {
      x: x + 0.3, y: 2.45, w: 3.2, h: 0.5,
      fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
    });
    s.addText(h.desc, {
      x: x + 0.3, y: 3.0, w: 3.2, h: 1.2,
      fontSize: 12, color: C.textSec, fontFace: "Inter",
      lineSpacingMultiple: 1.5,
    });
  });

  // 注释框
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 4.7, w: 11.7, h: 0.8,
    fill: { color: "F0EBE3" },
  });
  s.addText([
    { text: "📌 理论逻辑：", options: { bold: true, color: C.primary } },
    { text: "进化心理学视角下，男性更关注资源控制与群体地位，内隐态度对社会经济线索更敏感。教育被视为社会流动性的促进因素，可能削弱阶级固化的内隐信念。", options: { color: C.textSec } },
  ], {
    x: 1.1, y: 4.85, w: 11.0, h: 0.5,
    fontSize: 11, fontFace: "Inter", lineSpacingMultiple: 1.4,
  });

  addPageNum(s, 3, TOTAL);
}

// ==============================
// SLIDE 4 - 研究背景
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("BACKGROUND", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("研究背景", {
    x: 0.8, y: 0.9, w: 6, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  const items = [
    { num: "✦", title: "普遍现象", desc: "人类普遍对高社会地位个体持有积极评价，这种内隐偏好广泛存在于不同文化与社会环境中。" },
    { num: "✦", title: "性别差异", desc: "男性更重视资源控制与社会地位竞争，其内隐态度可能对社会经济信息更为敏感。" },
    { num: "✦", title: "内隐偏见的功能", desc: "内隐偏见在模糊情境下影响判断与决策，是理解社会不平等的关键认知机制。" },
    { num: "✦", title: "研究空白", desc: "性别与个人 SES 如何共同调节内隐亲富偏见，尚缺乏系统的直接检验。" },
  ];

  items.forEach((item, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.8 + col * 6.0;
    const y = 1.8 + row * 1.6;

    s.addShape(pptx.ShapeType.rect, {
      x, y, w: 5.6, h: 1.3,
      fill: { color: C.bgCard }, shadow: { type: "outer", blur: 3, offset: 1, color: "E0D8D0" },
    });
    s.addText(item.title, {
      x: x + 0.8, y: y + 0.15, w: 4.5, h: 0.35,
      fontSize: 13, color: C.primary, fontFace: "Inter", bold: true,
    });
    s.addText(item.desc, {
      x: x + 0.8, y: y + 0.5, w: 4.5, h: 0.6,
      fontSize: 11, color: C.textSec, fontFace: "Inter", lineSpacingMultiple: 1.4,
    });
    // 装饰圆
    s.addShape(pptx.ShapeType.ellipse, {
      x: x + 0.25, y: y + 0.35, w: 0.35, h: 0.35,
      fill: { color: C.accentLight },
    });
    s.addText(item.num, {
      x: x + 0.25, y: y + 0.35, w: 0.35, h: 0.35,
      fontSize: 11, color: C.accent, align: "center", valign: "middle",
    });
  });

  addPageNum(s, 4, TOTAL);
}

// ==============================
// SLIDE 5 - 研究方法
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("METHODS", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("研究方法", {
    x: 0.8, y: 0.9, w: 6, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  const methods = [
    { icon: "📊", title: "数据来源: AIID", items: ["态度、身份与个体差异研究", "公开数据集", "含人口统计学变量"] },
    { icon: "⚡", title: "内隐测量: IAT", items: ["对\"富人 vs 穷人\"态度", "D 分数指标", "越高→越亲富"] },
    { icon: "📝", title: "外显测量", items: ["自我报告问卷", "社会距离评价", "刻板印象评估"] },
  ];

  methods.forEach((m, i) => {
    const x = 0.8 + i * 4.1;
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.8, w: 3.7, h: 2.8,
      fill: { color: C.bgCard }, shadow: { type: "outer", blur: 3, offset: 1, color: "E0D8D0" },
    });
    s.addText(m.icon, {
      x: x + 0.3, y: 2.0, w: 0.5, h: 0.5,
      fontSize: 18,
    });
    s.addText(m.title, {
      x: x + 0.3, y: 2.5, w: 3.2, h: 0.4,
      fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
    });
    const bulletText = m.items.map(item => `– ${item}`).join("\n");
    s.addText(bulletText, {
      x: x + 0.3, y: 2.95, w: 3.2, h: 1.4,
      fontSize: 11, color: C.textSec, fontFace: "Inter",
      lineSpacingMultiple: 1.6,
    });
  });

  // 样本量框
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.0, w: 5.5, h: 1.0,
    fill: { color: C.bgCard }, shadow: { type: "outer", blur: 3, offset: 1, color: "E0D8D0" },
  });
  s.addText("175", {
    x: 1.2, y: 5.1, w: 1.5, h: 0.55,
    fontSize: 28, color: C.accent, bold: true, align: "center",
  });
  s.addText("试点样本 (Pilot)", {
    x: 1.2, y: 5.55, w: 1.5, h: 0.35,
    fontSize: 10, color: C.textSec, align: "center",
  });
  // 分割线
  s.addShape(pptx.ShapeType.rect, {
    x: 3.3, y: 5.1, w: 0.02, h: 0.8,
    fill: { color: "E0D8D0" },
  });
  s.addText("767", {
    x: 3.5, y: 5.1, w: 1.5, h: 0.55,
    fontSize: 28, color: C.accent, bold: true, align: "center",
  });
  s.addText("验证样本 (Confirmatory)", {
    x: 3.5, y: 5.55, w: 1.5, h: 0.35,
    fontSize: 10, color: C.textSec, align: "center",
  });

  addPageNum(s, 5, TOTAL);
}

// ==============================
// SLIDE 6 - 验证性分析
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("CONFIRMATORY RESULTS", {
    x: 0.8, y: 0.5, w: 6, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("验证性分析 · 内隐偏见 (IAT)", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 24, color: C.primary, fontFace: "Inter", bold: true,
  });

  // 结果1 - 支持
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 1.8, w: 11.7, h: 1.2,
    fill: { color: "F0F4EB" }, line: { color: "D5DFCD", width: 1 },
  });
  s.addText("✓", {
    x: 1.1, y: 2.0, w: 0.4, h: 0.4,
    fontSize: 15, color: C.sage, bold: true, align: "center", valign: "middle",
  });
  s.addText("数据支持 · 性别主效应", {
    x: 1.6, y: 1.9, w: 6, h: 0.35,
    fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("男性 (M = 0.38) > 女性 (M = 0.28) 内隐亲富偏见", {
    x: 1.6, y: 2.3, w: 6, h: 0.35,
    fontSize: 12, color: C.textSec, fontFace: "Inter",
  });
  s.addText("F(1, 755) = 8.92, p = .003, η²p = .012", {
    x: 8.0, y: 2.3, w: 4.2, h: 0.35,
    fontSize: 11, color: C.textMuted, fontFace: "Inter", italic: true, align: "right",
  });

  // 结果2 - 不支持
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 3.2, w: 11.7, h: 1.2,
    fill: { color: "FAF0EF" }, line: { color: "F0D8D7", width: 1 },
  });
  s.addText("✗", {
    x: 1.1, y: 3.4, w: 0.4, h: 0.4,
    fontSize: 15, color: C.accent, bold: true, align: "center", valign: "middle",
  });
  s.addText("不支持 H1 · 收入未调节", {
    x: 1.6, y: 3.3, w: 6, h: 0.35,
    fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("个人收入水平对内隐亲富偏见的调节效应不显著", {
    x: 1.6, y: 3.7, w: 6, h: 0.35,
    fontSize: 12, color: C.textSec, fontFace: "Inter",
  });
  s.addText("F(1, 755) = 0.94, p = .332", {
    x: 8.0, y: 3.7, w: 4.2, h: 0.35,
    fontSize: 11, color: C.textMuted, fontFace: "Inter", italic: true, align: "right",
  });

  // 结果3 - 不支持
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 4.6, w: 11.7, h: 1.2,
    fill: { color: "FAF0EF" }, line: { color: "F0D8D7", width: 1 },
  });
  s.addText("✗", {
    x: 1.1, y: 4.8, w: 0.4, h: 0.4,
    fontSize: 15, color: C.accent, bold: true, align: "center", valign: "middle",
  });
  s.addText("不支持 H2 · 三方交互不显著", {
    x: 1.6, y: 4.7, w: 6, h: 0.35,
    fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("性别 × 收入 × 教育水平交互作用不显著", {
    x: 1.6, y: 5.1, w: 6, h: 0.35,
    fontSize: 12, color: C.textSec, fontFace: "Inter",
  });
  s.addText("F(1, 755) = 1.52, p = .218", {
    x: 8.0, y: 5.1, w: 4.2, h: 0.35,
    fontSize: 11, color: C.textMuted, fontFace: "Inter", italic: true, align: "right",
  });

  // 小结
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 6.1, w: 11.7, h: 0.55,
    fill: { color: "F0EBE3" },
  });
  s.addText([
    { text: "小结：", options: { bold: true, color: C.primary, fontSize: 11 } },
    { text: "性别差异具备稳健性，但 SES 对内隐态度的调节作用未被验证。内隐偏见可能形成更早、更固化，对个人社会经济经历不敏感。", options: { color: C.textSec, fontSize: 11 } },
  ], {
    x: 1.1, y: 6.15, w: 11.0, h: 0.4,
    fontFace: "Inter", lineSpacingMultiple: 1.4,
  });

  addPageNum(s, 6, TOTAL);
}

// ==============================
// SLIDE 7 - 探索性分析
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("EXPLORATORY RESULTS", {
    x: 0.8, y: 0.5, w: 6, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("探索性分析 · 显性偏见", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 24, color: C.primary, fontFace: "Inter", bold: true,
  });

  // 左列 - 发现
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 1.8, w: 5.6, h: 2.8,
    fill: { color: "F0F4EB" }, line: { color: "D5DFCD", width: 1 },
  });
  s.addText("✓ 性别效应逆转", {
    x: 1.2, y: 2.0, w: 4, h: 0.35,
    fontSize: 12, color: C.sage, fontFace: "Inter", bold: true, letterSpacing: 1,
  });
  s.addText("女性在自我报告中亲富偏见更强", {
    x: 1.2, y: 2.4, w: 4.8, h: 0.5,
    fontSize: 15, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("与内隐测量的性别效应方向相反——显性测量捕获了不同的态度结构。", {
    x: 1.2, y: 3.0, w: 4.8, h: 0.8,
    fontSize: 12, color: C.textSec, fontFace: "Inter", lineSpacingMultiple: 1.5,
  });

  // 右列 - surprise
  s.addShape(pptx.ShapeType.rect, {
    x: 6.9, y: 1.8, w: 5.6, h: 2.8,
    fill: { color: "FAF0EF" }, line: { color: "F0D8D7", width: 1 },
  });
  s.addText("⚠ 三方交互显著", {
    x: 7.3, y: 2.0, w: 4, h: 0.35,
    fontSize: 12, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 1,
  });
  s.addText("性别 × 收入 × 教育调节显性偏见", {
    x: 7.3, y: 2.4, w: 4.8, h: 0.5,
    fontSize: 15, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("– 与隐性偏见的零结果形成鲜明对比\n– 暗示内隐与外显态度的分离机制", {
    x: 7.3, y: 3.0, w: 4.8, h: 0.8,
    fontSize: 12, color: C.textSec, fontFace: "Inter", lineSpacingMultiple: 1.5,
  });

  // 关键发现
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.0, w: 11.7, h: 0.9,
    fill: { color: "F0EBE3" },
  });
  s.addText([
    { text: "📌 关键发现：", options: { bold: true, color: C.primary, fontSize: 11 } },
    { text: "隐性 vs 显性测量展现出相反性别效应——男性在 IAT 上更亲富，但女性在自我报告上更亲富。MODE 模型提供了一个可行的理论解释。", options: { color: C.textSec, fontSize: 11 } },
  ], {
    x: 1.1, y: 5.1, w: 11.0, h: 0.7,
    fontFace: "Inter", lineSpacingMultiple: 1.4,
  });

  addPageNum(s, 7, TOTAL);
}

// ==============================
// SLIDE 8 - 隐性与显性分歧
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("DISCUSSION POINT", {
    x: 0.8, y: 0.5, w: 6, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("隐性与显性偏见的分歧", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 24, color: C.primary, fontFace: "Inter", bold: true,
  });

  const divs = [
    { num: "1", title: "负相关关系", desc: "IAT 上亲富程度越高的人，自我报告上反而更\"平等\"——两套测量捕获了不同层面的态度。" },
    { num: "2", title: "MODE 模型的解释", desc: "自发性（内隐）态度 vs deliberative（外显）态度受控于不同加工程度——显性报告受到社会期许与自我呈现策略的调节。" },
    { num: "3", title: "文化压力与修正", desc: "个体在公开表达时会参照社会规范对初始内隐反应进行修正，导致显性报告偏离真实内隐态度。" },
  ];

  divs.forEach((d, i) => {
    const y = 1.8 + i * 1.1;
    s.addShape(pptx.ShapeType.rect, {
      x: 0.8, y, w: 11.7, h: 0.9,
      fill: { color: C.bgCard }, shadow: { type: "outer", blur: 2, offset: 1, color: "E0D8D0" },
    });
    s.addShape(pptx.ShapeType.ellipse, {
      x: 1.1, y: y + 0.2, w: 0.4, h: 0.4,
      fill: { color: C.accentLight },
    });
    s.addText(d.num, {
      x: 1.1, y: y + 0.2, w: 0.4, h: 0.4,
      fontSize: 13, color: C.accent, bold: true, align: "center", valign: "middle",
    });
    s.addText(d.title, {
      x: 1.7, y: y + 0.1, w: 4, h: 0.35,
      fontSize: 14, color: C.primary, fontFace: "Inter", bold: true,
    });
    s.addText(d.desc, {
      x: 1.7, y: y + 0.45, w: 10.5, h: 0.35,
      fontSize: 11, color: C.textSec, fontFace: "Inter",
    });
  });

  // MODE 模型框
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.3, w: 11.7, h: 1.0,
    fill: { color: "F0EBE3" },
  });
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.3, w: 0.06, h: 1.0,
    fill: { color: C.gold },
  });
  s.addText("📖 MODE 模型 (Motivation and Opportunity as Determinants)", {
    x: 1.2, y: 5.35, w: 10, h: 0.35,
    fontSize: 12, color: C.primary, fontFace: "Inter", bold: true,
  });
  s.addText("Fazio & Towles-Schwen (1999) — 当个体有足够的动机和机会时，会抑制自动化的内隐反应，代之以经过审视的外显表达。女性可能在显性报告中有更强的动机去抵制亲富偏见的社会表达，从而产生性别效应逆转。", {
    x: 1.2, y: 5.7, w: 10.8, h: 0.55,
    fontSize: 10, color: C.textSec, fontFace: "Inter", lineSpacingMultiple: 1.4,
  });

  addPageNum(s, 8, TOTAL);
}

// ==============================
// SLIDE 9 - 主要发现总结
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("SUMMARY", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("主要发现总结", {
    x: 0.8, y: 0.9, w: 6, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  // 表格
  const cols = [
    { x: 0.8, w: 2.2 },
    { x: 3.2, w: 5.0 },
    { x: 8.4, w: 2.5 },
    { x: 11.0, w: 2.0 },
  ];
  const headers = ["假设", "内容", "内隐 IAT", "外显"];
  headers.forEach((h, i) => {
    s.addText(h, {
      x: cols[i].x, y: 1.7, w: cols[i].w, h: 0.4,
      fontSize: 10, color: C.textMuted, fontFace: "Inter", bold: true, letterSpacing: 1,
    });
  });
  // header line
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 2.1, w: 12.2, h: 0.02,
    fill: { color: "E0D8D0" },
  });

  const rows = [
    { hyp: "性别主效应", content: "男性亲富偏见强于女性", iat: "✓ 支持", exp: "✓ 逆转" },
    { hyp: "H1", content: "收入提升男性亲富偏见", iat: "✗ 不支持", exp: "– 调节" },
    { hyp: "H2", content: "性别 × 收入 × 教育交互", iat: "✗ 不支持", exp: "✓ 显著" },
  ];

  rows.forEach((r, i) => {
    const y = 2.3 + i * 0.7;
    s.addText(r.hyp, {
      x: cols[0].x, y, w: cols[0].w, h: 0.5,
      fontSize: 12, color: C.primary, fontFace: "Inter", bold: true, valign: "middle",
    });
    s.addText(r.content, {
      x: cols[1].x, y, w: cols[1].w, h: 0.5,
      fontSize: 12, color: C.text, fontFace: "Inter", valign: "middle",
    });

    // IAT badge
    const isIatSupport = r.iat.includes("✓");
    s.addShape(pptx.ShapeType.roundRect, {
      x: cols[2].x, y: y + 0.1, w: cols[2].w, h: 0.3,
      fill: { color: isIatSupport ? "D5DFCD" : "F0D8D7" }, rectRadius: 0.05,
    });
    s.addText(r.iat, {
      x: cols[2].x, y: y + 0.1, w: cols[2].w, h: 0.3,
      fontSize: 10, color: isIatSupport ? "3A5A30" : "8A3A38",
      align: "center", valign: "middle", bold: true,
    });

    // Exp badge
    const isExpSupport = r.exp.includes("✓");
    s.addShape(pptx.ShapeType.roundRect, {
      x: cols[3].x, y: y + 0.1, w: cols[3].w, h: 0.3,
      fill: { color: isExpSupport ? "D5DFCD" : "F0EBd8" }, rectRadius: 0.05,
    });
    s.addText(r.exp, {
      x: cols[3].x, y: y + 0.1, w: cols[3].w, h: 0.3,
      fontSize: 10, color: isExpSupport ? "3A5A30" : "8A7038",
      align: "center", valign: "middle", bold: true,
    });

    // row divider
    s.addShape(pptx.ShapeType.rect, {
      x: 0.8, y: y + 0.55, w: 12.2, h: 0.01,
      fill: { color: "ECE4DA" },
    });
  });

  // 核心结论框
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.0, w: 11.7, h: 0.9,
    fill: { color: C.bgCard }, shadow: { type: "outer", blur: 3, offset: 1, color: "E0D8D0" },
  });
  s.addShape(pptx.ShapeType.rect, {
    x: 0.8, y: 5.0, w: 0.06, h: 0.9,
    fill: { color: C.accent },
  });
  s.addText([
    { text: "核心结论：", options: { bold: true, color: C.primary, fontSize: 12 } },
    { text: "男性的内隐亲富偏见具备稳健性，但 SES 未能调节这一效应。内隐与外显态度存在分离——MODE 模型提供了一个可行的理论解释框架。", options: { color: C.textSec, fontSize: 11 } },
  ], {
    x: 1.2, y: 5.1, w: 10.8, h: 0.7,
    fontFace: "Inter", lineSpacingMultiple: 1.4,
  });

  addPageNum(s, 9, TOTAL);
}

// ==============================
// SLIDE 10 - 与文献对话
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("DISCUSSION", {
    x: 0.8, y: 0.5, w: 4, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("与已有文献的对话", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 24, color: C.primary, fontFace: "Inter", bold: true,
  });

  const lits = [
    { type: "support", icon: "→", title: "支持 · 性别与地位偏好的理论", desc: "男性更强的亲富偏见与进化心理学的预测一致——资源获取与地位竞争对男性适应性价值更高。", ref: "Rudman & Goodwin (2004); Pratto et al. (1997)" },
    { type: "support", icon: "→", title: "支持 · 内隐-外显态度分离", desc: "内隐与外显测量的低相关性与大量前人发现一致——两者捕获态度结构的不同层面。", ref: "Greenwald et al. (1998); Nosek (2005)" },
    { type: "challenge", icon: "!", title: "挑战 · SES 调节效应的缺失", desc: "与本研究的预期相反，SES 未能调节内隐亲富偏见。可能暗示内隐偏见的形成更早、更固化，对个人社会经济经历的敏感性低于理论预期。", ref: "cf. Horwitz et al. (2014) 对显性偏见的 SES 调节结果" },
  ];

  lits.forEach((lit, i) => {
    const y = 1.8 + i * 1.3;
    const isSupport = lit.type === "support";
    s.addShape(pptx.ShapeType.rect, {
      x: 0.8, y, w: 11.7, h: 1.1,
      fill: { color: isSupport ? "F0F4EB" : "FAF0EF" },
      line: { color: isSupport ? "D5DFCD" : "F0D8D7", width: 1 },
    });
    s.addText(lit.title, {
      x: 1.5, y: y + 0.08, w: 10, h: 0.35,
      fontSize: 13, color: C.primary, fontFace: "Inter", bold: true,
    });
    s.addText(lit.desc, {
      x: 1.5, y: y + 0.42, w: 10.5, h: 0.35,
      fontSize: 11, color: C.textSec, fontFace: "Inter", lineSpacingMultiple: 1.4,
    });
    s.addText(lit.ref, {
      x: 1.5, y: y + 0.78, w: 10.5, h: 0.25,
      fontSize: 10, color: C.textMuted, fontFace: "Inter", italic: true,
    });
  });

  addPageNum(s, 10, TOTAL);
}

// ==============================
// SLIDE 11 - 研究意义与贡献
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("CONTRIBUTIONS", {
    x: 0.8, y: 0.5, w: 5, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("研究意义与贡献", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  const contribs = [
    { icon: "📖", label: "理论贡献", color: C.accent, title: "丰富亲社会态度的性别差异理论", items: ["首次系统检验性别 × SES 对内隐/外显偏见的交互", "为 MODE 模型在亲富偏见领域提供新实证"] },
    { icon: "🔬", label: "方法学贡献", color: C.gold, title: "预注册 + 大样本验证", items: ["Registered Report 范式，明确验证性/探索性分析", "独立验证样本 (N = 767) 提高可信度"] },
    { icon: "🌍", label: "实践意义", color: C.sage, title: "为社会不平等提供认知基础", items: ["内隐偏见可能更早形成，不易受 SES 影响", "显性态度较易修正，内隐偏见更顽固"] },
  ];

  contribs.forEach((c, i) => {
    const x = 0.8 + i * 4.1;
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.8, w: 3.7, h: 3.5,
      fill: { color: C.bgCard }, shadow: { type: "outer", blur: 3, offset: 1, color: "E0D8D0" },
    });
    s.addShape(pptx.ShapeType.rect, {
      x, y: 1.8, w: 3.7, h: 0.05,
      fill: { color: c.color },
    });
    s.addText(c.icon + "  " + c.label, {
      x: x + 0.3, y: 2.1, w: 3.2, h: 0.35,
      fontSize: 10, color: c.color, fontFace: "Inter", bold: true, letterSpacing: 1,
    });
    s.addText(c.title, {
      x: x + 0.3, y: 2.45, w: 3.2, h: 0.5,
      fontSize: 14, color: C.primary, fontFace: "Inter", bold: true, lineSpacingMultiple: 1.3,
    });
    s.addText(c.items.map(it => "– " + it).join("\n"), {
      x: x + 0.3, y: 3.1, w: 3.2, h: 1.8,
      fontSize: 11, color: C.textSec, fontFace: "Inter",
      lineSpacingMultiple: 1.6,
    });
  });

  addPageNum(s, 11, TOTAL);
}

// ==============================
// SLIDE 12 - 不足与展望
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgMain };

  s.addText("LIMITATIONS & FUTURE", {
    x: 0.8, y: 0.5, w: 7, h: 0.35,
    fontSize: 9, color: C.accent, fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("不足与未来方向", {
    x: 0.8, y: 0.9, w: 8, h: 0.6,
    fontSize: 26, color: C.primary, fontFace: "Inter", bold: true,
  });

  // 左列 - 不足
  const lims = [
    "样本代表性：AIID 数据集非全国代表性样本",
    "SES 测量：仅用收入与教育，缺少财富等维度",
    "横断设计：无法推断因果关系",
  ];
  s.addText("⚠ 不足之处", {
    x: 0.8, y: 1.8, w: 5.5, h: 0.4,
    fontSize: 16, color: C.accent, fontFace: "Inter", bold: true,
  });
  lims.forEach((l, i) => {
    const y = 2.4 + i * 0.9;
    s.addShape(pptx.ShapeType.rect, {
      x: 0.8, y, w: 5.5, h: 0.7,
      fill: { color: "FAF0EF" }, line: { color: "F0D8D7", width: 1 },
    });
    s.addText(l, {
      x: 1.1, y: y + 0.05, w: 5.0, h: 0.6,
      fontSize: 12, color: "6A3835", fontFace: "Inter", lineSpacingMultiple: 1.4, valign: "middle",
    });
  });

  // 右列 - 未来方向
  const futureItems = [
    "纵向追踪：考察 SES 变动与内隐态度的动态变化",
    "跨文化比较：在社会流动性不同的文化中检验",
    "内隐干预：开发针对内隐偏见的有效干预方法",
  ];
  s.addText("🔭 未来方向", {
    x: 7.0, y: 1.8, w: 5.5, h: 0.4,
    fontSize: 16, color: C.sage, fontFace: "Inter", bold: true,
  });
  futureItems.forEach((f, i) => {
    const y = 2.4 + i * 0.9;
    s.addShape(pptx.ShapeType.rect, {
      x: 7.0, y, w: 5.5, h: 0.7,
      fill: { color: "F0F4EB" }, line: { color: "D5DFCD", width: 1 },
    });
    s.addText(f, {
      x: 7.3, y: y + 0.05, w: 5.0, h: 0.6,
      fontSize: 12, color: "3A5A30", fontFace: "Inter", lineSpacingMultiple: 1.4, valign: "middle",
    });
  });

  addPageNum(s, 12, TOTAL);
}

// ==============================
// SLIDE 13 - Q&A (深色)
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgDark };

  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.04, fill: { color: C.accent } });

  s.addText("DISCUSSION", {
    x: 1.2, y: 1.5, w: 4, h: 0.4,
    fontSize: 10, color: "E8A7A5", fontFace: "Inter", bold: true, letterSpacing: 2,
  });
  s.addText("讨论 & 提问", {
    x: 1.2, y: 2.1, w: 8, h: 0.7,
    fontSize: 30, color: "FFFFFF", fontFace: "Inter", bold: true,
  });

  const qs = [
    "为什么隐性测量与显性测量展现相反的性别效应？——动机 vs 自动化加工",
    "验证样本量 (N = 767) 是否足够检测三方交互作用？统计效力分析",
    "文化环境（社会流动性、经济不平等）如何影响个体对富人的显性评价？",
  ];
  qs.forEach((q, i) => {
    const y = 3.2 + i * 0.9;
    s.addShape(pptx.ShapeType.rect, {
      x: 1.2, y, w: 10.8, h: 0.65,
      fill: { color: "2A2A4A" },
    });
    s.addShape(pptx.ShapeType.rect, {
      x: 1.2, y, w: 0.04, h: 0.65,
      fill: { color: C.accent },
    });
    s.addText(`${i + 1}.  ${q}`, {
      x: 1.6, y: y + 0.05, w: 10.0, h: 0.55,
      fontSize: 14, color: "D0D0E0", fontFace: "Inter", lineSpacingMultiple: 1.4, valign: "middle",
    });
  });
}

// ==============================
// SLIDE 14 - 结语 (深色)
// ==============================
{
  const s = pptx.addSlide();
  s.background = { fill: C.bgDark };

  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.333, h: 0.04, fill: { color: C.accent } });

  s.addText("THANK YOU", {
    x: 1.2, y: 2.0, w: 8, h: 0.5,
    fontSize: 18, color: "606080", fontFace: "Inter", letterSpacing: 3,
  });
  s.addShape(pptx.ShapeType.rect, {
    x: 6.3, y: 2.8, w: 0.6, h: 0.03,
    fill: { color: C.accent },
  });
  s.addText("谢谢大家！欢迎讨论与指导", {
    x: 1.2, y: 3.1, w: 10.8, h: 0.8,
    fontSize: 30, color: "FFFFFF", fontFace: "Inter", bold: true, align: "center",
  });
  s.addText("Mattan & Cloutier (2020) · Journal of Experimental Social Psychology", {
    x: 1.2, y: 4.0, w: 10.8, h: 0.4,
    fontSize: 12, color: "808098", fontFace: "Inter", italic: true, align: "center",
  });
  s.addText("Mattan, B. D., & Cloutier, J. (2020). A registered report on how implicit pro-rich bias is shaped by the perceiver's gender and socioeconomic status. Journal of Experimental Social Psychology, 87, 103918.", {
    x: 1.2, y: 4.8, w: 10.8, h: 0.6,
    fontSize: 10, color: "606080", fontFace: "Inter", lineSpacingMultiple: 1.4, align: "center",
  });
}

// ==============================
// 保存
// ==============================
const outPath = "E:/AI/cc_first/presentation-2026-06-03/implicit-bias-group-meeting.pptx";
pptx.writeFile({ fileName: outPath })
  .then(() => console.log("PPTX saved to: " + outPath))
  .catch(err => console.error("Error:", err));
