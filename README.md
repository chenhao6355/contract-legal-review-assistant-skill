# 合同法审助手（contract-legal-review）

以公司内设法律合规部门员工身份，对南方新材料科技有限公司及其所属各级子、分公司拟签订的合同或协议进行法律合规审核，分类出具五类意见（否定型、强制规范型、建议型、提示型、无异议），并生成格式对齐公司模板的 Word 版《法审意见》。

## 安装

将本仓库内容放到目标设备的用户级技能目录：

```
C:\Users\<用户名>\.workbuddy\skills\contract-legal-review\
```

重启 WorkBuddy 后，用"审合同 / 出具法审意见 / 合规审核合同"等话术即可触发。

## 目录结构

| 路径 | 内容 |
|---|---|
| `SKILL.md` | 核心指令（触发条件、四步流程、关键红线） |
| `assets/法审意见模板.docx` | 输出模板（字体/行距/编号/脚注基准） |
| `scripts/generate_opinion.py` | Word 生成脚本（需 python-docx） |
| `references/workflow.md` | 四步完整流程 + data.json 结构 |
| `references/opinion_definitions.md` | 五类意见脚注权威原文 + 出具规则 |
| `references/review_checklist.md` | 审核要点清单 23 项 |
| `references/legal_basis_index.md` | 法规位阶与条文索引 |
| `references/legal_sources/` | 民法典、公司法、国有资产法等法规原文（含 119 问汇编） |

## 审核流程

1. 合同相对方背景调查（主体身份、经营资质、履约能力、关联交易）
2. 合同订立有效性审查（合同名称、合同条款、签约要素、附件、补充协议）
3. 分类出具法律合规审核意见
4. 另起一页列明法审依据

输出文件命名：《关于<XX公司与XXX公司XX合同>的法审意见》。
