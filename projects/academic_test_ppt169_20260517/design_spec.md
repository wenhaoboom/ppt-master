# Design Specification & Content Outline

## I. Project Info

- **Project Name**: academic_test
- **Topic**: 汤浦水库微塑料污染特征与风险评价
- **Source**: 用户直接提供主题与结构（无外部文件）
- **Target Audience**: 本科毕业答辩评审老师、科研组会同行
- **Usage Occasion**: 本科毕业论文答辩 / 科研组会汇报
- **Core Message**: 揭示汤浦水库微塑料的时空分布特征，评估其生态风险

## II. Canvas

- **Format**: PPT 16:9
- **Dimensions**: 1280 × 720 px
- **viewBox**: 0 0 1280 720

## III. Visual Theme

- **Communication Mode**: A) General Versatile
- **Visual Style**: 学术答辩 · 简约干净 · 低饱和
- **Color Scheme**:
  - Primary: `#2B5B84` (学术蓝，稳重可信)
  - Accent: `#3A8FB7` (浅湖蓝，水环境关联)
  - Secondary Accent: `#6BA368` (自然绿，环境科学)
  - Background: `#FFFFFF` (纯白主背景)
  - Surface: `#F5F7FA` (浅灰面板)
  - Text Primary: `#1A1A1A` (近黑)
  - Text Secondary: `#5C5C5C` (中灰)
  - Border: `#E0E4E8` (浅灰边线)

## IV. Typography

### Font Plan

- **Title**: Cambria, SimSun, serif — 学术感衬线，庄重
- **Body**: "Microsoft YaHei", "PingFang SC", sans-serif — 清晰易读

### Per-role Font Stacks

| Role | Font Stack |
|------|-----------|
| Title | Cambria, SimSun, serif |
| Body | "Microsoft YaHei", "PingFang SC", sans-serif |
| Code | Consolas, "Courier New", monospace |

### Size Ramp (body baseline = 20px)

| Level | Size | Ratio |
|-------|------|-------|
| Cover title | 40px | 2.0x |
| Page title | 28px | 1.4x |
| Subtitle | 22px | 1.1x |
| Body | 20px | 1.0x |
| Annotation | 14px | 0.7x |
| Page number | 12px | 0.6x |

## V. Layout

- 无模板，自由设计
- 每页 1 个核心观点
- 使用卡片、细线、浅灰分隔
- 适量留白，避免拥挤

## VI. Icon

- **Library**: tabler-outline
- **Stroke Width**: 2
- **Inventory**:
  - droplet (水/微塑料)
  - microscope (研究方法)
  - flask (实验分析)
  - chart-bar (数据结果)
  - map-pin (采样点)
  - target (研究目标)
  - list-check (结论)
  - eye (展望)
  - alert-triangle (风险)
  - search (背景调研)

## VII. Visualization Reference List

本测试无复杂数据图表，内容页中仅以文字卡片和简单形状呈现。

## VIII. Image

本测试不使用图片（Option A: No images）。

## IX. Content Outline

### P01 — 封面
- 论文标题：汤浦水库微塑料污染特征与风险评价
- 答辩人 / 指导老师 / 学校院系 / 日期

### P02 — 研究背景
- 微塑料定义（< 5mm 塑料碎片）
- 微塑料在淡水环境中的污染现状
- 汤浦水库作为饮用水水源地的重要性
- 研究意义：水源地安全 → 公众健康

### P03 — 研究设计
- 研究区域：汤浦水库及主要入库支流
- 采样方案：表层水 + 沉积物，4 个季节
- 分析方法：显微镜鉴定 + μ-FTIR 光谱
- 风险评估模型：PLI + RQ 指数

### P04 — 主要结果
- 微塑料丰度：表层水 0.5–3.2 items/L
- 优势类型：纤维状 > 碎片状 > 薄膜状
- 主要成分：PE、PP、PET
- 时空差异：丰水期 > 枯水期；入库口 > 库心
- 风险等级：中等风险（PLI = 1.8）

### P05 — 小结与展望
- 核心结论：汤浦水库存在中等水平微塑料污染
- 主要贡献：首次系统揭示该水源地微塑料特征
- 不足：缺少纳米级塑料分析
- 展望：持续监测 + 源解析 + 管控策略

## X. Speaker Notes

每页 2–4 句自然语言旁白，详见 notes/total.md。

## XI. Tech Constraints

- 无需图片
- 无需 AI 生成资源
- 无需网络搜索
- 仅用 PPT 安全字体
- 输出格式：.pptx (native editable)
