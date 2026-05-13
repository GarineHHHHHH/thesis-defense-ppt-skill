# 毕业答辩 PPT Skill

从毕业论文 docx 自动生成学术答辩 PPT。

## 文件说明

| 文件 | 用途 |
|------|------|
| `SKILL.md` | Skill 定义文件（可直接导入 Hermes） |
| `scripts/generate_template.js` | PptxGenJS 生成脚本模板 |

## 快速使用

1. 安装依赖：
```bash
npm install pptxgenjs
```

2. 修改 `scripts/generate_template.js` 中的论文信息和幻灯片内容

3. 运行：
```bash
node scripts/generate_template.js
```

## 格式规范（Skill 内置规则）

- 配色：藏蓝 `#1B2A4A` + 白色，学术风格
- 字体：微软雅黑，一级标题24pt，二级16pt，正文11pt
- 行距：默认1.5倍，≥7条自动切单倍行距
- 页数：15-20页为主，不超过30页
- 标题统一在左上角，关键词加粗高亮
