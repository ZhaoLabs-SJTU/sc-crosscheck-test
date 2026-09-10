# 🔬 单细胞多组学下游数据错配核查

[![Skill](https://img.shields.io/badge/SingleCell-CrossCheck-blue?style=for-the-badge)](https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test)
[![Python](https://img.shields.io/badge/Python-3.6+-green?style=for-the-badge&logo=python)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Linux-lightgrey?style=for-the-badge&logo=linux)](https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test)
[![Version](https://img.shields.io/badge/Version-v2.1-brightgreen?style=for-the-badge)](https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test)
[![CI](https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test/actions/workflows/ci.yml/badge.svg)](https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test/actions/workflows/ci.yml)

> 🎯 当两个分析人员对同一批单细胞数据独立运行下游分析后，快速核查两个路径下同名样本的 filter_matrix 三联文件是否对应一致，排除样本错配风险。

---

## 📖 文档导航

| 文档 | 适用人群 | 预计时间 |
|------|---------|:--:|
| **[🌟 新手完全指南](新手完全指南.md)** | 零基础小白（从理解原理到跑通核查） | 20 分钟阅读 + 30 分钟执行 |
| **[SKILL.md](SKILL.md)** | AI 助手 / 进阶用户（完整教程） | — |
| **[crosscheck_samples.py](crosscheck_samples.py)** | 核心比对脚本（v2.1 零依赖） | — |
| **[小白文档](小白文档/)** | Word/Excel/PPT 三件套 | — |

> ⚠️ **如果你不确定该看哪个** → 直接打开 **[新手完全指南](新手完全指南.md)**，从第一章开始！

## 📖 为什么需要这个工具？

```
同一批 FASTQ 原始数据
    │
    ├── A 分析人员 ──→ 路径 A / 下游 / filter_matrix
    │
    └── B 分析人员 ──→ 路径 B / 下游 / filter_matrix
```

两个分析人员可能使用**不同的参考基因组、不同的过滤参数、不同的软件版本**，导致：

- 基因数不同（注释版本差异）
- 细胞数不同（cell calling 阈值差异）
- ⚠️ **更危险的：样本标签贴错** — 文件名对但内容不是同一个样本

---

## 🔑 核心原理

| 检查维度 | 方法 | 可靠性 |
|:--------:|------|:------:|
| **🧬 基因重叠率（金标准）** | A 样本基因集在 B 各样本中的覆盖率 | ⭐⭐⭐⭐⭐ |
| **🏷️ Barcode 重叠率（辅助）** | A 样本 barcode 与 B 各样本的交叉匹配率 | ⭐⭐ |

> ⚠️ **华大 C4 平台**使用组合条形码策略，同一批次所有样本共享 barcode 池，barcode 重叠率**不可靠**。基因重叠率才是唯一金标准。

### 🐛 v2.0 → v2.1 关键修复

```
v2.0: barcode 最高 ≠ 自身 → 误报 "WARNING: Sample mismatch suspected!"（3/12 误报）
v2.1: 基因重叠率 ≥ 99.5% → ✅ MATCH（barcode 仅供参考，不参与判决）
```

---

## 🚀 快速开始

### Step 1：准备环境

```bash
python3 --version
# 期望: Python 3.6 或更高（只需标准库，零依赖！）
```

> 💡 v2.1 只用 Python 标准库（`gzip`, `os`, `sys`, `collections`），**无需 `pip install` 任何东西**。

### Step 2：下载脚本

```bash
git clone https://github.com/ZhaoLabs-SJTU/sc-crosscheck-test.git
cd sc-crosscheck-test
```

### Step 3：修改路径

编辑 `crosscheck_samples.py` 中的配置变量：

```python
PATH_A = "/path/to/analyst_A/results"    # A 分析人员路径
PATH_B = "/path/to/analyst_B/results"    # B 分析人员路径
A_FILTER = "filter_matrix"               # A 路径下 filter_matrix 的相对位置
B_FILTER = "output/filter_matrix"        # B 路径下 filter_matrix 的相对位置
```

### Step 4：运行

```bash
python3 crosscheck_samples.py
```

---

## 📊 输出解读（6个步骤）

| 步骤 | 内容 | 关键指标 |
|:----:|------|:--------:|
| **步骤1** | 基因重叠率全交叉矩阵 ⭐ | **对角线 ≥ 99.5% = OK** |
| **步骤2** | 基因交叉验证 Top 3 | 第1名应=自身，🚩=需排查 |
| **步骤3** | Barcode 重叠率矩阵 ⚠️ | 仅供参考，对角线不一定最高 |
| **步骤4** | Barcode 最佳匹配 Top 3 | ✅不在第1位也正常（C4） |
| **步骤5** | 逐样本综合总结 | 细胞数+基因数+基因重叠率+判定 |
| **🏁** | 最终结论 | 仅基于基因重叠率 |

---

## 📐 判定标准

| 基因重叠率 | 自身最高？ | 判定 | 操作 |
|:--------:|:--------:|:----:|------|
| **≥ 99.5%** | ✅ | ✅ MATCH | 放心使用 |
| **≥ 99.5%** | ❌（差<1%） | ✅ MATCH | 参考基因组差异，正常 |
| **≥ 99.5%** | ❌（非自身也≥99.5%） | 🚩 需排查 | 可能错配 |
| **95-99.5%** | 任意 | ⚠️ AMBIGUOUS | 人工复核 |
| **< 95%** | 任意 | ❌ MISMATCH | 立即排查 |

### 判定口诀

```
基因重叠率看对角线，
99.5% 以上就安全。
Barcode 不靠不可怕，
华大 C4 共享是常态。
```

---

## 🧪 实战案例

**食蟹猴咬肌 12 例单细胞核 C4 数据**（2026-07）

| 维度 | 结果 |
|------|:--:|
| 基因验证 | 12/12 对角线 100% |
| Barcode 验证 | 3/12 非自身最高（C4 共享 barcode，正常） |
| **最终判定** | ✅ **零错配** |

| Barcode 误报样本 | BC 自身排名 | BC 最高匹配 | 基因验证 |
|:---|:--:|:---|:--:|
| KY064011 | 第3 (13.0%) | KY064004 (19.2%) | ✅ 100% |
| KY064012 | 第4 (14.4%) | KY064010 (21.8%) | ✅ 100% |
| KY064013 | 第5 (16.9%) | KY064006 (24.4%) | ✅ 100% |

---

## 📁 仓库结构

```
sc-crosscheck-test/
├── crosscheck_samples.py   # 核心比对脚本（v2.1，纯基因判定，零依赖）
├── SKILL.md                # 技能定义文件（23KB，完整教程）
├── gen_docs.py             # 小白文档生成脚本
├── README.md               # 本文件
└── 小白文档/
    ├── 单细胞错配核查_小白操作手册.docx
    ├── 单细胞错配核查_操作表格.xlsx
    └── 单细胞错配核查_演示文稿.pptx
```

---

## 🔧 故障排查

| 症状 | 原因 | 解决方案 |
|------|------|----------|
| 基因重叠率 < 95% | 样本标签贴错 | 检查原始 FASTQ 文件名是否与目录名一致 |
| Barcode 自身非最高 | C4 共享 barcode 池 | ✅ 正常现象，以基因为准，不要修改 |
| 某个样本缺失 | 目录结构不同 | 修改 `A_FILTER` / `B_FILTER` 变量 |
| 样本目录名不一致 | 命名规范不同 | 脚本只比共同目录名，先统一命名 |
| 基因为空 | 文件路径错误 | `ls -lh <path>/<sample>/<filter_dir>/` 检查 |

---

> 📝 Made by [ZhaoLabs-SJTU](https://github.com/ZhaoLabs-SJTU) · ⭐ Star if useful!
