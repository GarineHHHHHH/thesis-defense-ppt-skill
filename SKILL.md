---
name: thesis-defense-ppt
description: 从毕业论文 docx 生成毕业答辩 PPT，自动提取关键内容、复制图片、按学术规范排版
---

# 毕业答辩 PPT 生成器

从毕业论文 docx 文件自动生成学术答辩 PPT。

## 触发条件

当用户说：答辩PPT / 毕业答辩 / 论文PPT / 毕业论文答辩 / defense presentation / 或提供 docx 论文要求做 PPT 时，加载此 skill。

## 输入

- 完整的毕业论文 docx 文件（正文部分）
- 用户可选：指定页数范围（默认 15-20 页）、配色偏好、学校模板

## 输出

- `.pptx` 文件，保存到用户桌面
- 自动转换缩略图供 QA 检查

---

## PPT 结构（5 部分）

### 1. 封面（1 页）
- 论文题目（36pt，加粗，藏蓝）
- 答辩人、导师、学院、日期（14pt）
- 学校 logo 如有则加入
- 背景：白色为主，藏蓝顶部装饰条

### 2. 研究背景与意义（2-4 页）
**对应论文：引言、文献研究现状**

- 第 1 页：研究背景（社会/技术/学术背景，2-3 段关键句）
- 第 2 页：国内外研究现状（罗列 3-5 个关键文献观点，每条 1-2 行）
- 第 3 页（可选）：现有研究不足 + 本文切入点
- 关键词加粗高亮

**排版**：
- 层级标题在左上角
- 内容要点用圆点符号罗列
- 每页 3-5 个要点，每要点 1-2 行

### 3. 研究方法 + 论文结构（2-3 页）
**对应论文：关键基础知识和理论、论文一级标题**

- 第 1 页：核心理论基础（提取论文中 2-3 个关键理论/方法，简要说明）
- 第 2 页：论文结构概览（只列一级标题，用流程图或编号竖排展示）

**排版**：
- 理论部分用卡片式排列（每卡片一个理论）
- 结构图：竖向编号 + 箭头连接各章节

### 4. 研究内容（8-12 页，核心部分）
**对应论文：第三章和第四章（或更多），按二/三级标题展开**

这是 PPT 的核心，需要按答辩汇报路线讲述"本文做了哪些工作"。

**提取规则**：
- 逐章处理：每章一个一级标题页（可选过渡页），然后按二级标题分页
- 每个二级/三级标题 → 1-2 页 PPT
- 提取该节的核心内容：问题描述 → 方法/方案 → 实验结果/验证（如有）
- 图片处理：docx 中该节的图片直接提取，配 1-2 句文字说明
- 文字过多时摘取关键句罗列（3-5 条）

**排版**：
- 左上角：一级标题（24pt）
- 左上角下方：二级标题（16pt）
- 正文：11pt，要点式罗列
- 关键词加粗
- 图片放右侧或下方，配说明文字
- 技术路线/框架图优先展示

**图文规则**：
- 如果 docx 中有图片，用 `python -m markitdown` 或直接解压 docx 提取
- 图片说明文字放在图下方，9pt 居中
- 图片保持原始比例缩放

### 5. 结论与致谢（2-3 页）

- 第 1 页：研究结论（3-5 条核心结论，每条 1-2 行）
- 第 2 页（可选）：创新点 / 不足与展望（各 2-3 条）
- 第 3 页：致谢（导师、同门、家人，简洁得体）

**排版**：
- 结论用数字编号
- 致谢页简洁居中

---

## 格式规范

### 配色
| 用途 | 色值 |
|------|------|
| 藏蓝主色 | `1B2A4A` |
| 深蓝辅助 | `2D4A7A` |
| 浅蓝背景 | `E8EDF5` |
| 白色 | `FFFFFF` |
| 正文深灰 | `333333` |
| 高亮/强调 | `C0392B` 暗红（仅关键词可用） |
| 浅灰 | `888888`（页码/注释） |

### 字体
| 元素 | 字体 | 字号 | 样式 |
|------|------|------|------|
| 封面标题 | 微软雅黑 | 36pt | 加粗 |
| 一级标题（左上） | 微软雅黑 | 24pt | 加粗 |
| 二级标题（左上） | 微软雅黑 | 16pt | 加粗 |
| 正文要点 | 微软雅黑 | 11pt | 常规，关键词加粗 |
| 图片说明 | 微软雅黑 | 9pt | 常规，居中 |
| 页码 | 微软雅黑 | 8pt | 常规 |

### 页面布局
- 16:9 比例
- 左上角起始坐标：标题 (0.6, 0.4)
- 正文区域：(0.6, 1.3) 到 (9.4, 5.0)
- 底部页码：(9.0, 5.2)，8pt，浅灰
- 页面上方藏蓝装饰线：从 (0, 0) 到 (10, 0.08)
- 每个要点之间间距 0.15-0.2 英寸
- 正文行距 1.3-1.5 倍

### 图片规范
- 从 docx 中提取的图片保持原始宽高比
- 单图最大宽度 4.5 英寸
- 图下方留 0.15 英寸给说明文字
- 图片不超出页面边界

---

## 制作流程

### Step 0: 判断文件格式（重要！）

```bash
file thesis.doc  # or thesis.docx
```

| 格式 | `file` 输出 | 处理方式 |
|------|-----------|---------|
| `.docx` | `Microsoft Word 2007+` | 正常流程，用 markitdown + zip 解压 |
| `.doc` | `Composite Document File V2` | **旧格式，需特殊处理（见下方）** |

### Step 1: 解析文档

#### 如果是 .docx（推荐）
```bash
# 提取文字内容
python -m markitdown thesis.docx > thesis_content.md

# 提取图片
python -c "import zipfile; zipfile.ZipFile('thesis.docx').extractall('thesis_images')"
# 图片在 thesis_images/word/media/
```

#### 如果是 .doc（旧格式）⚠️
```bash
# 安装 catdoc
sudo apt-get install -y catdoc

# 提取文字（UTF-8 编码处理中文）
catdoc -d utf-8 thesis.doc > thesis_text.txt

# 清理 Zotero 引用 JSON 块和乱码
python3 -c "
import re
with open('thesis_text.txt') as f:
    text = f.read()
text = re.sub(r'ADDIN ZOTERO_ITEM.*?\}\s*\}', '', text, flags=re.DOTALL)
text = text.replace('\f', '\n')
text = re.sub(r'\n{3,}', '\n\n', text)
with open('thesis_clean.txt', 'w') as f:
    f.write(text)
"
```

**`.doc` 格式的限制（必须告知用户）**：
- ⚠️ catdoc 无法提取图片，PPT 中不会有论文原图
- ⚠️ 约 20-30% 的中文内容可能出现乱码/缺失
- ⚠️ 复杂排版（表格、公式）会丢失
- ✅ 章节结构和关键论点通常可完整提取
- 💡 建议：让用户提供 `.docx` 版本以获得最佳效果

### Step 2: 分析内容结构
阅读 markitdown 输出，识别：
- 各章节边界和标题层级
- 每节的关键论点（3-5 个）
- 图片位置和对应的章节
- 一级标题列表（用于结构页）

### Step 3: 规划页面
生成页面计划表：

| 页码 | 部分 | 内容摘要 | 图片 |
|------|------|---------|------|
| 1 | 封面 | 题目/姓名/导师 | 无 |
| 2 | 背景 | 研究背景 | 无 |
| ... | ... | ... | ... |

控制总页数在 15-20 页（必要时扩展到 30 页）。

### Step 4: 编写 PptxGenJS 脚本
按照 [pptxgenjs.md](pptxgenjs.md) 的 API 规范编写生成脚本。

**依赖安装**（如尚未安装）：
```bash
cd ~ && npm init -y && npm install pptxgenjs react react-dom react-icons sharp
# 注意：不使用 npm install -g（权限问题），用本地安装
```

**关键规范**：
- hex 颜色不加 #
- 字体名用 "Microsoft YaHei"（系统中为 "微软雅黑"）
- 每张幻灯片独立创建，不复用选项对象
- 用 `breakLine: true` 分隔多行文本

### Step 5: 生成 + QA
```bash
node generate_thesis_ppt.js
python -m markitdown output.pptx  # 文本 QA
```

检查要点：
- 所有章节标题是否完整
- 图片是否正确放置
- 页码是否连续
- 字数是否适中（不拥挤不空荡）
- 关键词是否加粗

---

## 示例：研究内容页的代码模板

```javascript
// 研究内容页模板
function addResearchSlide(pres, chapterNum, chapterTitle, sectionTitle, points, imagePath) {
  const slide = pres.addSlide();
  slide.background = { color: "FFFFFF" };

  // 顶部藏蓝装饰线
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: 10, h: 0.06, fill: { color: "1B2A4A" }
  });

  // 一级标题
  slide.addText(`第${chapterNum}章 ${chapterTitle}`, {
    x: 0.6, y: 0.3, w: 8, h: 0.5,
    fontSize: 24, fontFace: "Microsoft YaHei", color: "1B2A4A", bold: true
  });

  // 二级标题
  slide.addText(sectionTitle, {
    x: 0.6, y: 0.85, w: 8, h: 0.35,
    fontSize: 16, fontFace: "Microsoft YaHei", color: "2D4A7A", bold: true
  });

  // 内容要点（1.5倍行距）
  const lineSpacing = points.length <= 6 ? 33 : 22; // 1.5x or 1x
  const bulletItems = points.map((p, i) => ({
    text: p,
    options: { bullet: true, breakLine: i < points.length - 1, fontSize: 11, fontFace: "Microsoft YaHei", color: "333333", lineSpacing: lineSpacing }
  }));
  slide.addText(bulletItems, { x: 0.6, y: 1.4, w: 5.5, h: 3.2 });

  // 图片（如有）
  if (imagePath) {
    slide.addImage({ path: imagePath, x: 6.5, y: 1.4, w: 2.8, h: 2.2 });
    slide.addText("图X-X 说明文字", {
      x: 6.5, y: 3.65, w: 2.8, h: 0.25,
      fontSize: 9, fontFace: "Microsoft YaHei", color: "888888", align: "center"
    });
  }

  // 页码
  slide.addText(`${slideNum}`, {
    x: 9.2, y: 5.2, w: 0.5, h: 0.25,
    fontSize: 8, fontFace: "Microsoft YaHei", color: "888888", align: "right"
  });
}
```

---

## 常见问题

### Zotero 引用块残留
中国高校论文普遍使用 Zotero，提取的文字中会夹杂 `ADDIN ZOTERO_ITEM CSL_CITATION {...}` JSON 块，需用正则清除：
```python
import re
text = re.sub(r'ADDIN ZOTERO_ITEM.*?\}\s*\}', '', text, flags=re.DOTALL)
```

### 图片提取失败
docx 中的图片可能嵌入在 XML 中。备选方案：
```bash
# 直接解压 docx（本质是 zip）
python -c "import zipfile; zipfile.ZipFile('thesis.docx').extractall('thesis_unpacked')"
# 图片在 thesis_unpacked/word/media/
```

### 页数控制
- 默认 15-20 页
- 如果论文章节多（5 章以上），每章只取最核心的 1-2 个要点
- 如果论文章节少（3 章），研究内容部分可适当展开二级标题
- 无论多少章，致谢必须单独一页
- 总页数 ≤ 30

### 行距规则
- **默认行距**：正文 1.5 倍行距（`lineSpacing: 33`，即 11pt × 1.5）
- **溢出切换**：当单页正文超过 6 个要点，或页面底部剩余空间不足 0.4 英寸时，自动切换为单倍行距（`lineSpacing: 22`）
- 调整逻辑：先生成 → 检测是否溢出 → 若溢出则改为单倍行距并重新生成
- 标题和图片说明始终使用 1.2 倍行距
- 如果标题太长（超过 30 字），一级标题可缩小到 20pt
- 如果正文要点过多（超过 6 条），可缩小到 10pt

### 术语高亮
- 首次出现的核心术语：加粗 + 藏蓝色
- 重要数据/结论：加粗
- 不要整段加粗，仅关键词
