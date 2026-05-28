---
name: yiyuan-ai-ppt
description: >
  Generate a professional product introduction PPTX for 易元AI (Yiyuan AI),
  an AI-driven video creation platform. Use this skill when the user asks for
  an introduction PPT or product presentation about 易元AI. Triggers include:
  "帮我做个易元AI的介绍PPT", "给客户准备一份易元AI的产品方案",
  "关于易元AI的介绍PPT", "做一个易元AI的ppt", "易元AI产品介绍".
  Outputs a ready-to-download .pptx file with blue-purple branding.
---

# 易元AI 产品介绍 PPT 生成器

## Overview

自动生成易元AI产品介绍演示文稿（.pptx）。蓝紫色商务风格，7页精选内容，
涵盖产品定位、行业痛点、解决方案、六大功能、亮点功能（爆款视频复刻）、
创作流程和总结。面向销售、产品经理等商务/市场人员。

## Quick start

直接说 "帮我做个易元AI的介绍PPT"，技能将自动生成并输出 `.pptx` 文件。

```bash
# 也可以直接运行脚本
python scripts/generate_ppt.py
# 输出文件: 易元AI产品介绍.pptx
```

如需自定义输出路径：
```bash
python scripts/generate_ppt.py --output /path/to/output.pptx
```

## Workflow

1. **加载产品信息** — 阅读 `references/product-info.md` 获取最新产品功能和卖点
2. **确认输出需求** — 默认生成 7 页标准演示稿；如需增减，先与用户确认
3. **运行生成脚本** — 执行 `scripts/generate_ppt.py` 或使用 python-pptx 直接生成
4. **交付文件** — 将生成的 `.pptx` 文件路径告知用户，用户可直接下载使用

## Slide structure (7 slides)

| 页码 | 内容 | 说明 |
|------|------|------|
| 1 | 封面 | 易元AI品牌标题 + 一句话定位 |
| 2 | 行业痛点 | 三大难题：素材产能 / 投放消耗 / 资产复用 |
| 3 | 解决方案 | 核心价值主张："把个人经验，变为团队资产" |
| 4 | 功能全景 | 六大核心功能介绍 |
| 5 | 亮点功能 | 爆款视频复刻详解（上传→AI处理→生成） |
| 6 | 创作流程 | 五步一站式流程：策划→脚本→剪辑→配音→发布 |
| 7 | 总结 | 为什么选择易元AI + CTA |

## Branding

- **主色**：深蓝紫 (#4B2E8C)
- **辅色**：中紫 (#7C5CBF) / 浅紫 (#A78BE0)
- **背景**：极浅紫 (#F5F0FF) 与白色搭配
- **字体**：微软雅黑
- **Logo**：`assets/logo.jpg`（自动嵌入每页）

## Reference files

- `references/product-info.md` — 完整产品信息、功能列表、价值主张、品牌规范
- `assets/logo.jpg` — 易元AI Logo
- `assets/screenshot-home.jpg` ⚠️ 待确认 — 官网首页截图（未在脚本中使用，可按需加入）
- `assets/screenshot-features.jpg` ⚠️ 待确认 — 功能页截图（未在脚本中使用，可按需加入）

## Dependencies

脚本依赖 `python-pptx` 库：
```bash
pip install python-pptx
```
