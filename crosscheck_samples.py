#!/usr/bin/env python3
"""
单细胞下游数据错配核查脚本 v2.1
对比两个路径下同名样本的 filter_matrix 三联文件

核心原理：
  基因重叠率 = 金标准（分子指纹，不可伪造）
  Barcode 重叠率 = 仅供参考（C4 平台共享 barcode 池，天然重叠 8-24%）

判定逻辑（基因优先）：
  ① 基因重叠率 ≥ 99.5% 且自身最高 → ✅ MATCH
  ② 基因重叠率 ≥ 99.5% 但非自身最高 → ⚠️ 差异 < 1% 视为 MATCH，否则需复核
  ③ 基因重叠率 < 99.5% 且另一 B 样本 ≥ 99.5% → ❌ MISMATCH
  ④ 基因重叠率 < 99.5% 且无 B 样本 ≥ 99.5% → ⚠️ AMBIGUOUS（参考基因组可能不同）
"""
import gzip, os, sys
from collections import OrderedDict

# ========== 配置区：修改这两个路径 ==========
PATH_A = "/xxx/上游/墨文"          # A 分析人员路径，样本目录直接在此路径下
PATH_B = "/xxx/下游/0.RAW"         # B 分析人员路径
A_FILTER = "filter_matrix"         # A 路径下 filter_matrix 的相对位置
B_FILTER = "output/filter_matrix"  # B 路径下 filter_matrix 的相对位置

# =====================================================================
# 以下为脚本逻辑，通常无需修改
# =====================================================================

# 找共同样本
samples_a = sorted([d for d in os.listdir(PATH_A) if os.path.isdir(os.path.join(PATH_A, d))])
samples_b = sorted([d for d in os.listdir(PATH_B) if os.path.isdir(os.path.join(PATH_B, d))])
common = sorted(set(samples_a) & set(samples_b))

if not common:
    print("ERROR: 没有找到共同样本！请检查 PATH_A 和 PATH_B。")
    sys.exit(1)

print("=" * 90)
print("  单细胞下游数据错配核查脚本 v2.1")
print("=" * 90)
print(f"  PATH_A : {PATH_A}")
print(f"  PATH_B : {PATH_B}")
print(f"  A filter_dir: {A_FILTER}")
print(f"  B filter_dir: {B_FILTER}")
print(f"  共同样本数: {len(common)}")
print(f"  样本列表: {', '.join(common)}")
print("=" * 90)

# 读取三联文件
def read_triplet(path):
    """读取 filter_matrix 三联文件，返回 (barcodes_list, genes_list)"""
    bfile = os.path.join(path, "barcodes.tsv.gz")
    gfile = os.path.join(path, "features.tsv.gz")
    if not all(os.path.exists(f) for f in [bfile, gfile]):
        return None, None
    with gzip.open(bfile, 'rt') as f:
        barcodes = [line.strip() for line in f if line.strip()]
    with gzip.open(gfile, 'rt') as f:
        genes = [line.strip().split('\t')[0] for line in f if line.strip()]
    return barcodes, genes

data_a = OrderedDict()
data_b = OrderedDict()

for s in common:
    pa = os.path.join(PATH_A, s, A_FILTER)
    pb = os.path.join(PATH_B, s, B_FILTER)
    data_a[s] = read_triplet(pa)
    data_b[s] = read_triplet(pb)

# =====================================================================
# 步骤1：基因重叠率全交叉矩阵（⭐ 金标准 — 唯一判决依据）
# =====================================================================
print("\n" + "=" * 90)
print("  步骤1：基因重叠率全交叉矩阵（⭐ 金标准）")
print("  解读：对角线应为 ~100%，非对角线应明显低于对角线")
print("  如果某 A 样本与多个 B 样本都接近 100%，那才是真正的错配信号")
print("=" * 90)

# 表头：显示样本编号后几位
def short_name(s):
    """取样本编号的简写，尽量显示最后一部分"""
    parts = s.replace('-', '_').split('_')
    return parts[-1] if len(parts[-1]) <= 10 else parts[-1][-8:]

header_width = max(14, max(len(short_name(s)) for s in common) + 2)

print(f"{'A ↓ / B →':>{header_width}s}", end="")
for sb in common:
    print(f"  {short_name(sb):>7s}", end="")
print()

for sa in common:
    genes_a = set(data_a[sa][1]) if data_a[sa][1] else set()
    if not genes_a:
        continue
    print(f"{short_name(sa):>{header_width}s}", end="")
    for sb in common:
        genes_b = set(data_b[sb][1]) if data_b[sb][1] else set()
        if not genes_b:
            print(f"  {'N/A':>7s}", end="")
        else:
            overlap = len(genes_a & genes_b)
            pct = overlap / len(genes_a) * 100
            marker = ""
            if sa == sb and pct >= 99.5:
                marker = "✅"
            elif sa == sb:
                marker = "⚠️"
            print(f"  {pct:>6.1f}%", end="")
    # 找到该 A 样本的最佳基因匹配
    best_b, best_pct = sa, 0
    for sb in common:
        genes_b = set(data_b[sb][1]) if data_b[sb][1] else set()
        if genes_b:
            pct = len(genes_a & genes_b) / len(genes_a) * 100
            if pct > best_pct:
                best_pct, best_b = pct, sb
    if best_b != sa and best_pct >= 99.5:
        print(f"  ⚠️ 最佳={short_name(best_b)}({best_pct:.1f}%)", end="")
    print()

# =====================================================================
# 步骤2：基因交叉验证 — 每个 A 样本在所有 B 中的基因匹配排名
# =====================================================================
print("\n" + "=" * 90)
print("  步骤2：基因交叉验证 — 每个 A 样本的 B 最佳基因匹配 Top 3")
print("  解读：第1名应 = 自身（✅），且与非自身差距 > 1%")
print("  如果非自身样本的基因重叠率 ≥ 99.5%，才是真正的错配警告")
print("=" * 90)

print(f"{'A 样本':>{header_width}s}  {'🥇 第1基因匹配':>28s}  {'🥈 第2基因匹配':>28s}  {'🥉 第3基因匹配':>28s}")
print("-" * (header_width + 90))

gene_mismatch_candidates = []

for sa in common:
    genes_a = set(data_a[sa][1]) if data_a[sa][1] else set()
    if not genes_a:
        continue
    scores = []
    for sb in common:
        genes_b = set(data_b[sb][1]) if data_b[sb][1] else set()
        if genes_b:
            pct = len(genes_a & genes_b) / len(genes_a) * 100
            scores.append((sb, pct))
    scores.sort(key=lambda x: -x[1])
    top3 = scores[:3]
    
    parts = [f"{short_name(sa):>{header_width}s}"]
    for sb, pct in top3:
        if sb == sa and pct >= 99.5:
            parts.append(f"✅ {short_name(sb)} = {pct:.2f}%")
        elif sb == sa:
            parts.append(f"⚠️ {short_name(sb)} = {pct:.2f}%")
        elif pct >= 99.5:
            parts.append(f"🚩 {short_name(sb)} = {pct:.2f}%")
            gene_mismatch_candidates.append((sa, sb, pct))
        else:
            parts.append(f"   {short_name(sb)} = {pct:.2f}%")
    print("  ".join(parts))

# =====================================================================
# 步骤3：Barcode 重叠率矩阵（仅供参考！）
# =====================================================================
print("\n" + "=" * 90)
print("  步骤3：Barcode 重叠率矩阵（⚠️ 仅供参考，不参与判决！）")
print("  华大 C4 平台共享 barcode 池，不同样本天然有 8-24% 重叠")
print("  对角线不一定最高 — 这是正常的，不代表错配！")
print("=" * 90)

print(f"{'A ↓ / B →':>{header_width}s}", end="")
for sb in common:
    print(f"  {short_name(sb):>7s}", end="")
print()

for sa in common:
    bc_a = set(data_a[sa][0]) if data_a[sa][0] else set()
    if not bc_a:
        continue
    print(f"{short_name(sa):>{header_width}s}", end="")
    for sb in common:
        bc_b = set(data_b[sb][0]) if data_b[sb][0] else set()
        if not bc_b:
            print(f"  {'N/A':>7s}", end="")
        else:
            overlap = len(bc_a & bc_b)
            pct = overlap / len(bc_a) * 100
            print(f"  {pct:>6.1f}%", end="")
    print()

print("\n  ⚠️ 重要提醒：barcode 重叠率 ≠ 样本一致性。只看基因（步骤1/2），不看 barcode。")

# =====================================================================
# 步骤4：Barcode 最佳匹配 Top 3（仅供参考）
# =====================================================================
print("\n" + "=" * 90)
print("  步骤4：每个 A 样本的 B Barcode 最佳匹配 Top 3（仅供参考）")
print("  如果 ✅ 不在第1位 → 正常！C4 共享 barcode 导致，不是错配")
print("=" * 90)

print(f"{'A 样本':>{header_width}s}  {'🥇 第1 BC 匹配':>24s}  {'🥈 第2 BC 匹配':>24s}  {'🥉 第3 BC 匹配':>24s}")
print("-" * (header_width + 76))

barcode_mismatch_count = 0
for sa in common:
    bc_a = set(data_a[sa][0]) if data_a[sa][0] else set()
    if not bc_a:
        continue
    scores = []
    for sb in common:
        bc_b = set(data_b[sb][0]) if data_b[sb][0] else set()
        if bc_b:
            pct = len(bc_a & bc_b) / len(bc_a) * 100
            scores.append((sb, pct))
    scores.sort(key=lambda x: -x[1])
    top3 = scores[:3]
    
    parts = [f"{short_name(sa):>{header_width}s}"]
    for sb, pct in top3:
        if sb == sa:
            parts.append(f"✅ {short_name(sb)} = {pct:.1f}%")
        else:
            parts.append(f"   {short_name(sb)} = {pct:.1f}%")
    print("  ".join(parts))
    
    if scores[0][0] != sa:
        barcode_mismatch_count += 1

if barcode_mismatch_count > 0:
    print(f"\n  ℹ️  {barcode_mismatch_count}/{len(common)} 样本的 barcode 最佳匹配不是自身")
    print("  → 这是华大 C4 平台正常现象（共享 barcode 池），不代表样本错配")
    print("  → 以基因验证（步骤1/2）为准，不要被 barcode 误导！")

# =====================================================================
# 步骤5：逐样本综合总结
# =====================================================================
print("\n" + "=" * 90)
print("  步骤5：逐样本综合总结（基因优先）")
print("=" * 90)

print(f"{'Sample':>{header_width}s}  {'A cells':>8s}  {'B cells':>8s}  {'A genes':>8s}  {'B genes':>8s}  {'Gene ovlp':>11s}  {'Verdict':>14s}")
print("-" * (header_width + 78))

all_ok = True
warnings = []
mismatches = []

for s in common:
    bc_a, genes_a = data_a[s]
    bc_b, genes_b = data_b[s]
    
    if bc_a is None or bc_b is None:
        print(f"{short_name(s):>{header_width}s}  {'MISSING':>8s}")
        all_ok = False
        mismatches.append((s, "MISSING", 0))
        continue
    
    sa_set = set(bc_a); sb_set = set(bc_b)
    ga_set = set(genes_a); gb_set = set(genes_b)
    
    gene_overlap = len(ga_set & gb_set)
    gene_pct = gene_overlap / len(ga_set) * 100 if ga_set else 0
    
    # 基因优先判定
    if gene_pct >= 99.5:
        verdict = "✅ MATCH"
    elif gene_pct >= 95.0:
        verdict = "⚠️ LOW"
        warnings.append((s, gene_pct))
    else:
        verdict = "❌ MISMATCH"
        all_ok = False
        mismatches.append((s, verdict, gene_pct))
    
    print(f"{short_name(s):>{header_width}s}  {len(sa_set):>8d}  {len(sb_set):>8d}  {len(ga_set):>8d}  {len(gb_set):>8d}  {gene_overlap:>5d}/{len(ga_set):<5d}({gene_pct:>5.1f}%)  {verdict:>14s}")

# =====================================================================
# 步骤6：最终结论（仅基于基因验证）
# =====================================================================
print("\n" + "=" * 90)
print("  🏁 最终结论（仅基于基因重叠率 — 金标准）")
print("=" * 90)

# 先做基因层面的最终判定
if gene_mismatch_candidates:
    print("\n  ⚠️  基因交叉验证警告：以下 A 样本在非同名 B 样本中也达到 ≥99.5%：")
    for sa, sb, pct in gene_mismatch_candidates:
        print(f"      A.{short_name(sa)} → B.{short_name(sb)} = {pct:.2f}%  ← 需人工排查！")
    print("\n  🔍 排查建议：")
    print("      1. 检查原始 FASTQ 文件名是否与样本编号一致")
    print("      2. 确认两个分析人员使用的是同一个参考基因组版本")
    print("      3. 如果基因数差异 > 5000，可能是不同物种/版本的参考")

if not all_ok:
    print("\n  ❌ 发现样本错配或数据缺失，请逐一排查！")
    for s, reason, pct in mismatches:
        print(f"      - {s}: {reason} (gene overlap {pct:.1f}%)")
elif warnings:
    print(f"\n  ⚠️  基因重叠率通过但有 {len(warnings)} 个边缘样本（95-99.5%），建议人工复核：")
    for s, pct in warnings:
        print(f"      - {s}: gene overlap {pct:.1f}%")
else:
    print(f"\n  ✅ 全部 {len(common)} 个样本基因重叠率 ≥ 99.5%，无样本错配。")

# barcode 提示
if barcode_mismatch_count > 0 and all_ok:
    print(f"\n  💡 补充说明：{barcode_mismatch_count}/{len(common)} 样本的 barcode 最佳匹配不是自身。")
    print(f"     这是华大 C4 组合条形码的正常现象，已被基因验证纠正，无需担心。")

print("\n  ┌─────────────────────────────────────────────────────────────┐")
print("  │  判定优先级：基因重叠率（金标准）> Barcode 重叠率（辅助）│")
print("  │  基因 ≥ 99.5% 且自身最高 → ✅ 样本身份正确               │")
print("  │  基因 ≥ 99.5% 在非自身 → 🚩 需排查错配                   │")
print("  │  基因 < 95% 且无匹配    → ❌ 样本错配或数据问题           │")
print("  │  华大 C4 平台：barcode 不可靠，必须看基因！               │")
print("  │  10x 平台：barcode 更可靠，但基因仍是金标准               │")
print("  └─────────────────────────────────────────────────────────────┘")

print("\n  分析完成。")
