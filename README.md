# 🎯 Product Market Analysis Skill

> 深度产品市场分析报告生成器 — 专为产品立项评估设计

## ✨ 功能

自动从互联网收集信息，生成完整的市场分析报告，并输出 **Word + PDF + PPT** 三种格式。

**触发方式：** 说"帮我做市场分析"、"产品立项分析"、"竞品分析报告"等即可激活。

## 📁 目录结构

```
product-market-analysis/
├── SKILL.md                          ← 技能主文件
├── references/
│   ├── analysis-framework.md          ← 分析框架（SWOT、Porter五力、TAM/SAM/SOM）
│   └── report-template.md            ← 报告模板
└── scripts/
    └── generate_report.py            ← 自动生成 Word/PDF/PPT 的脚本
```

## 📊 报告包含

1. 执行摘要 — 核心结论 + 立项建议
2. 市场概况 — 规模、增长、TAM/SAM/SOM
3. 竞争分析 — 竞争格局、Porter五力、竞品对比
4. 用户分析 — 目标用户画像、需求痛点
5. SWOT分析 — 四象限战略矩阵
6. 商业模式 — 盈利路径、定价策略
7. 政策环境 — 监管、政策支持/风险
8. 市场趋势 — 短期/中期/长期
9. 立项建议 — 进入时机、差异化策略、风险提示
10. 附录 — 数据来源

## 🚀 安装

1. 把仓库克隆到本地：
   ```bash
   git clone https://github.com/momo0369/skill.git
   ```

2. 把 `product-market-analysis` 文件夹复制到你的 OpenClaw skills 目录：
   ```
   ~/.openclaw/skills/
   ```

3. 重启 QClaw，skill 自动加载

## 📝 使用示例

```
你：帮我做一下新能源汽车市场的分析报告

小龙虾：[自动联网搜索，收集数据]
       [按框架结构化分析]
       [生成 Word + PDF + PPT 三份报告]
       
🎉 报告已生成！
   📄 新能源汽车市场分析报告_2026.docx
   📋 新能源汽车市场分析报告_2026.pdf
   📊 新能源汽车市场分析报告_2026.pptx
```

## 🔧 依赖

- Python 3
- `python-docx` — 生成 Word
- `python-pptx` — 生成 PPT
- `reportlab` — 生成 PDF（可选）

## 📄 许可证

MIT License

---

_由小龙虾 🦞 和动动创建于 2026-03-30_