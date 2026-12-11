---
name: institutional-research-deck
description: 机构级防幻觉投研全链路工作流，用于上市公司研究、行业深度研报、财报拆解、首次覆盖报告、投研PPT、交互式财务看板、竞品口径对比与防幻觉金融分析。支持港股、A股、美股、日股及任意赛道；自主抓取官方公告，输出带真实公式的Excel、瑞士风12页HTML/PPTX路演稿、零CDN交互看板，并完成四端一致性与视觉零Bug验收。触发词：上市公司研究、行业深度研报、财报拆解、首次覆盖报告、投研PPT、交互式财务看板、竞品口径对比、防幻觉金融分析、机构级路演。
author: "栗噔噔"
version: "1.0.0"
---

# Institutional Research Deck

## 核心使命

把“官方信源 → 可复算研究底座 → 机构级路演与看板 → 自动终检”封装为一条可复用的防幻觉投研流水线。默认执行全链路模式；用户只要求查证时切换为快速严谨查证模式。

## 不可违反的全局约束

- 只使用可追溯的官方公开披露；缺失数据必须明确写「官方未披露」，严禁猜测、推算后冒充官方原值。
- 所有计算值必须标注「基于官方原值计算」，并列明分子、分母、单位、期间与公式。
- 禁止目标价、买卖评级或任何投资建议；全套交付固定附带「内容仅供参考，不构成任何投资建议」。
- Phase 1 验收后，将研报与 Excel 视为只读底座；Phase 2–3 只生成演示与看板，不回写或悄悄改口径。
- 任一核心数字无法在官方来源、研报、Excel、HTML、看板之间勾稽时，停止交付并修复，不得以“约等于”掩盖错误。

## 模式 A｜快速严谨查证模式

适用于具体公司、单一指标或跨市场口径问题。

1. 明确公司、市场、指标、期间、币种、会计准则与比较对象。
2. 优先检索交易所或公司 IR 的官方公告 PDF；记录公告全称、发布日期、原始 URL、本地文件名与关键页码。
3. 逐项回答：官方原值、统计口径、是否可计算、计算式、来源页码。
4. 官方未披露时直接输出「官方未披露」，并说明公告中实际披露了哪些相邻指标。
5. 跨市场比较前先检查财年截止月、报告期间、合并范围、币种、会计准则、分部定义与内部交易影响。

## 模式 B｜全链路机构级交付模式（默认）

### Phase 0｜信源自主抓取

1. 创建 `./research/`，按“公司_公告类型_期间_发布日期.pdf”命名官方文件。
2. 优先来源顺序：港交所披露易 / 巨潮资讯 / SEC EDGAR / TDnet / 公司官网 IR / 其他法定披露平台。
3. 提取 PDF 文本并保留页码；对扫描件使用 OCR，但必须回查原页。
4. 生成 `research/source_manifest.md`，至少包含：公告全称、发布日期、原始 URL、本地文件名、关键数据页码、口径备注。
5. 建立“官方原值表”和“计算值表”，两者物理分离，避免推导值污染原始数据。

### Phase 1｜深度研报 + 真公式 Excel

#### 研报结构

撰写 `research.md`，默认包含五个模块：

1. 高时效动态与多源口径核验对照表。
2. 商业模式与三维结构拆解（产品/IP、区域、渠道或赛道对应维度）。
3. 产业链图谱与可比公司口径对齐横比。
4. 可验算的经营驱动三档情景测算。
5. 核心风险与反方证据。

每个原始数字标注“公告全称、发布日期、口径、页码”；每个推导数字标注公式与分子分母。

#### Excel 模型

生成 `model.xlsx`，默认四个 Sheet：

1. 核心财务与经营总览。
2. 收入或业务结构拆解。
3. 可比公司横向对比。
4. 经营情景与敏感性测算。

工程要求：

- 所有合计、占比、增速、均值、情景结果与敏感性结果使用真实 Excel 公式，禁止写死计算结果。
- 输入假设与公式使用不同字体颜色；设置千分位、百分比、列宽与冻结窗格。
- 使用 `openpyxl` 写入公式，使用真实公式求值引擎重算并回写缓存，确保打开即可显示正确结果。
- 验收标准：公式错误 0、缺失缓存 0、真实求值与缓存偏差 0。

### Phase 2｜瑞士风路演 PPT + 交互看板

严格只读已验收的研报与 Excel，生成：

- `pitch_deck.html`：12 页、16:9、单文件、零外部 CDN、纯内联 SVG、键盘翻页、ESC 总览、`B` 键静态模式。
- `pitch_deck.pptx`：与 HTML 同结构、可编辑、默认自动换行、真实 PowerPoint 打开验收。
- `dashboard.html`：单文件、零 CDN，包含 KPI 溯源弹窗、多维 Tab、实时情景滑块与公式展示。

视觉与工程规范读取 `references/swiss-design-system.md`。

### Phase 3｜四端一致性与视觉零 Bug 终检

1. 准备指标配置 JSON，定义核心指标的期望值、Excel 单元格、研报可见文本、HTML JSON 路径与可见文本。
2. 运行 `scripts/audit_deliverables.py`，验证公式真实求值、零外链、JS 语法、合规与四端指标一致性。
3. 在静态模式下逐页渲染 HTML；检查越界、裁切、重叠、空白图表、页脚折行与动画半成品。
4. 使用 PowerPoint 实际打开 PPTX 并导出 PDF 或逐页图片；检查文字换行、图表坐标、分栏间距与页脚单行。
5. 输出 `audit_report.json`，仅当全部 PASS 时交付。

## 审计脚本

依赖：Python 3.10+、`openpyxl`、`formulas`、Node.js。

```bash
python scripts/audit_deliverables.py \
  --research research.md \
  --model model.xlsx \
  --pitch pitch_deck.html \
  --dashboard dashboard.html \
  --metrics metrics.json \
  --output audit_report.json
```

指标配置示例：

```json
{
  "metrics": [
    {
      "key": "revenue_latest",
      "label": "最新期收入",
      "expected": 12345.678,
      "tolerance": 0.001,
      "excel": {"sheet": "核心财务与经营总览", "cell": "D6"},
      "report_token": "12,345.678",
      "pitch": {"path": "metrics.revenue_latest", "visible_token": "123.5 亿"},
      "dashboard": {"path": "metrics.revenue_latest", "visible_token": "12,345.678"}
    }
  ]
}
```

## 资源索引

- 信源、零幻觉、跨市场口径与合规：`references/data-discipline.md`
- 瑞士风设计、5 档字阶、12 页节奏与 PPTX 防坑：`references/swiss-design-system.md`
- 公式、四端一致性与渲染验收 Checklist：`references/quality-audit.md`
- 通用自动审计：`scripts/audit_deliverables.py`
