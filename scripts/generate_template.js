// ============================================================
// 毕业答辩 PPT 生成模板 — PptxGenJS
// 用法：修改下方内容后，node generate_template.js 运行
// 依赖：npm install pptxgenjs
// ============================================================
const pptxgen = require("pptxgenjs");

// ===== 配色（可自定义）=====
const C = {
  navy:   "1B2A4A",  // 主色-藏蓝
  dblue:  "2D4A7A",  // 辅助深蓝
  lblue:  "D6E4F0",  // 浅蓝点缀
  white:  "FFFFFF",  // 白色
  text:   "333333",  // 正文深灰
  accent: "C0392B",  // 强调暗红
  gray:   "888888",  // 页码灰
  lgray:  "E8EDF5",  // 卡片底灰
};
const FONT = "Microsoft YaHei"; // 微软雅黑

// ===== 论文信息（修改此处）=====
const THESIS = {
  title: "论文题目",
  subtitle: "副标题（可选，没有就删掉下面那行）",
  school: "XX大学",
  college: "XX学院",
  advisor: "XX教授",
  author: "XXX",
  date: "2026年5月",
};

// ===== PPT 幻灯片内容（按需修改）=====
const SLIDES = [
  // --- 封面（无需修改）---
  // --- 汇报提纲（无需修改）---
  // --- 第1部分：研究背景与意义 ---
  {
    title: "1  研究背景",
    subtitle: "",
    bullets: [
      "要点1：描述研究的社会/技术背景",
      "要点2：核心问题是什么",
      "要点3：为什么这个问题重要",
    ],
  },
  {
    title: "2  国内外研究现状",
    subtitle: "国内研究",
    bullets: [
      "国内研究要点1",
      "国内研究要点2",
      "局限：现有研究存在的不足",
    ],
  },
  {
    title: "2  国内外研究现状",
    subtitle: "国外研究",
    bullets: [
      "国外研究要点1",
      "国外研究要点2",
    ],
  },
  // --- 第2部分：研究内容与方法 ---
  {
    title: "3  研究内容与方法",
    subtitle: "",
    bullets: [
      "研究内容1：具体做了什么",
      "研究内容2：具体做了什么",
      "研究方法：文献研究法 / 问卷调查法 / 数据分析法",
    ],
  },
  // --- 第3部分：论文结构 ---
  // （自动生成，无需修改）
  // --- 第4部分：研究内容（核心章节）---
  // 按论文第三章、第四章逐节添加
  {
    title: "4  XXXX分析",
    subtitle: "3.1 XXXX",
    bullets: [
      "分析要点1",
      "分析要点2",
      "分析要点3",
    ],
  },
  // --- 第5部分：结论与展望 ---
  {
    title: "5  研究结论",
    subtitle: "",
    bullets: [
      "结论1",
      "结论2",
      "结论3",
    ],
  },
  {
    title: "6  创新点与展望",
    subtitle: "创新点",
    bullets: [
      "创新点1",
      "创新点2",
    ],
  },
  // --- 致谢（无需修改）---
];

// ============================================================
// 以下是生成逻辑，一般不需要修改
// ============================================================
const CHAPTERS = [
  { ch: "第1章", title: "绪论", desc: "背景、意义、方法、结构" },
  { ch: "第2章", title: "理论基础", desc: "核心概念与文献综述" },
  { ch: "第3章", title: "现状分析", desc: "数据收集与问题诊断" },
  { ch: "第4章", title: "方案设计", desc: "优化策略与模型构建" },
  { ch: "第5章", title: "结论", desc: "研究成果与展望" },
];

let slideNum = 0;
function addPg(s) {
  slideNum++;
  s.addText(`${slideNum}/${TOTAL}`, {
    x: 9, y: 5.2, w: 0.8, h: 0.25, fontSize: 8, fontFace: FONT, color: C.gray, align: "right"
  });
}
function tbar(s) { s.addShape("rect", { x: 0, y: 0, w: 10, h: 0.06, fill: { color: C.navy } }); }
function stitle(s, t) { s.addText(t, { x: 0.6, y: 0.25, w: 8.5, h: 0.5, fontSize: 24, fontFace: FONT, color: C.navy, bold: true }); }
function ssub(s, t) { s.addText(t, { x: 0.6, y: 0.8, w: 8.5, h: 0.35, fontSize: 16, fontFace: FONT, color: C.dblue, bold: true }); }
function bullets(s, items, y, w, h) {
  const ls = items.length <= 6 ? 33 : 22; // 1.5x / 1x
  const arr = items.map((item, i) => {
    const last = i === items.length - 1;
    if (typeof item === "string") return { text: item, options: { bullet: true, breakLine: !last, fontSize: 11, fontFace: FONT, color: C.text, lineSpacing: ls } };
    return item.map((p, j) => ({ text: p.text, options: { breakLine: j < item.length - 1 || !last, fontSize: 11, fontFace: FONT, color: C.text, bold: p.bold || false, lineSpacing: ls } }));
  });
  s.addText(arr.flat(), { x: 0.6, y: y || 1.4, w: w || 8.5, h: h || 3.8, valign: "top" });
}

// Count total slides
let TOTAL = 2 + SLIDES.length + 2; // cover + outline + content + conclusion + thanks
const OUTLINE_ITEMS = ["研究背景与意义", "研究内容与方法", "论文结构"];

// Count research content slides
let researchSlides = 0;
SLIDES.forEach(s => {
  if (s.title && s.title.match(/^[4-9]|研究内容|分析|设计|优化/)) researchSlides++;
});
OUTLINE_ITEMS.push("研究内容——核心工作");
OUTLINE_ITEMS.push("研究结论与展望");

async function build() {
  const p = new pptxgen();
  p.layout = "LAYOUT_16x9";

  // COVER
  {
    const s = p.addSlide(); s.background = { color: C.white };
    s.addShape("rect", { x: 0, y: 0, w: 10, h: 1.8, fill: { color: C.navy } });
    s.addShape("rect", { x: 0, y: 1.8, w: 10, h: 0.06, fill: { color: C.accent } });
    s.addText("本科毕业设计答辩", { x: 0.8, y: 0.4, w: 8.5, h: 0.4, fontSize: 16, fontFace: FONT, color: C.lblue, charSpacing: 4 });
    let titleText = THESIS.title;
    if (THESIS.subtitle) titleText += "\n" + THESIS.subtitle;
    s.addText(titleText, { x: 0.8, y: 2.2, w: 8.5, h: 1.2, fontSize: 28, fontFace: FONT, color: C.navy, bold: true });
    s.addText([
      { text: THESIS.school, options: { breakLine: true, fontSize: 14, fontFace: FONT, color: C.text } },
      { text: "学    院：" + THESIS.college, options: { breakLine: true, fontSize: 14, fontFace: FONT, color: C.text } },
      { text: "指导教师：" + THESIS.advisor, options: { breakLine: true, fontSize: 14, fontFace: FONT, color: C.text } },
      { text: "答辩人：" + THESIS.author, options: { fontSize: 14, fontFace: FONT, color: C.text } },
    ], { x: 0.8, y: 3.7, w: 4, h: 1.5 });
    s.addText(THESIS.date, { x: 0.8, y: 5.1, w: 3, h: 0.3, fontSize: 12, fontFace: FONT, color: C.gray });
    addPg(s);
  }

  // OUTLINE
  {
    const s = p.addSlide(); s.background = { color: C.white }; tbar(s);
    stitle(s, "汇报提纲");
    OUTLINE_ITEMS.forEach((t, i) => {
      const y = 1.2 + i * 0.8;
      s.addShape("rect", { x: 0.8, y, w: 0.55, h: 0.5, fill: { color: C.navy } });
      s.addText(`0${i+1}`, { x: 0.8, y, w: 0.55, h: 0.5, fontSize: 16, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle" });
      s.addText(t, { x: 1.6, y, w: 7, h: 0.5, fontSize: 15, fontFace: FONT, color: C.text, valign: "middle" });
    });
    addPg(s);
  }

  // THESIS STRUCTURE SLIDE (auto)
  {
    const s = p.addSlide(); s.background = { color: C.white }; tbar(s);
    stitle(s, "论文结构");
    CHAPTERS.forEach((c, i) => {
      const y = 1.2 + i * 0.85;
      s.addShape("rect", { x: 0.6, y, w: 0.7, h: 0.55, fill: { color: C.navy } });
      s.addText(c.ch, { x: 0.6, y, w: 0.7, h: 0.55, fontSize: 11, fontFace: FONT, color: C.white, bold: true, align: "center", valign: "middle" });
      s.addText(c.title, { x: 1.5, y, w: 2.5, h: 0.55, fontSize: 14, fontFace: FONT, color: C.navy, bold: true, valign: "middle" });
      s.addText(c.desc, { x: 4.2, y, w: 5.3, h: 0.55, fontSize: 11, fontFace: FONT, color: C.text, valign: "middle" });
    });
    addPg(s);
  }

  // CONTENT SLIDES
  SLIDES.forEach(slide => {
    const s = p.addSlide(); s.background = { color: C.white }; tbar(s);
    stitle(s, slide.title);
    if (slide.subtitle) ssub(s, slide.subtitle);
    const y = slide.subtitle ? 1.3 : 1.3;
    bullets(s, slide.bullets, y);
    addPg(s);
  });

  // CONCLUSION (auto from last content)
  {
    const s = p.addSlide(); s.background = { color: C.white }; tbar(s);
    stitle(s, "研究结论");
    bullets(s, [
      "（在此填写论文的核心结论1）",
      "（在此填写论文的核心结论2）",
      "（在此填写论文的核心结论3）",
    ]);
    addPg(s);
  }

  // THANKS
  {
    const s = p.addSlide(); s.background = { color: C.white };
    s.addShape("rect", { x: 0, y: 0, w: 10, h: 2.0, fill: { color: C.navy } });
    s.addShape("rect", { x: 0, y: 2.0, w: 10, h: 0.06, fill: { color: C.accent } });
    s.addText("致  谢", { x: 0, y: 2.5, w: 10, h: 1.0, fontSize: 36, fontFace: FONT, color: C.navy, bold: true, align: "center" });
    s.addText([
      { text: `感谢指导教师${THESIS.advisor}在论文撰写过程中的悉心指导`, options: { breakLine: true, fontSize: 14, fontFace: FONT, color: C.text, align: "center" } },
      { text: "感谢课题组各位老师和同门的宝贵建议与支持", options: { breakLine: true, fontSize: 14, fontFace: FONT, color: C.text, align: "center" } },
      { text: "感谢所有关心和帮助过我的人", options: { fontSize: 14, fontFace: FONT, color: C.text, align: "center" } },
    ], { x: 1.5, y: 3.5, w: 7, h: 1.2 });
    s.addText("敬请各位老师批评指正", { x: 0, y: 4.9, w: 10, h: 0.4, fontSize: 14, fontFace: FONT, color: C.gray, align: "center", italic: true });
    addPg(s);
  }

  TOTAL = slideNum;
  const out = "答辩PPT_模板输出.pptx";
  await p.writeFile({ fileName: out });
  console.log(`Done! ${TOTAL} slides → ${out}`);
  console.log("修改 THESIS 和 SLIDES 变量后重新运行即可生成新PPT");
}

build().catch(e => { console.error(e); process.exit(1); });
