# -*- coding: utf-8 -*-
"""
码头重型行车钢柱 — 吊车荷载自动计算
======================================
基于影响线法，扫描 2/3/4 轮布置取包络。
严格遵循 8 轮修正后的最终算法。

用法: python crane_load_calc.py
输出: 竖向活载 Dmax/Mmax, 横向水平力, 恒载, 荷载组合
"""

import json
import sys

# ═══════════════════════════════════════════════════════════
#  设计参数 (来自 CLAUDE.md)
# ═══════════════════════════════════════════════════════════

PMAX    = 400       # kN/轮
WS      = 2.8       # 轮距 (m)
CAR_LEN = 6.5       # 车总长 (m)
OVERHANG = 1.85     # 悬挑长度 (m)
WHEELS_PER_SIDE = 2 # 单侧轮数/台
γG      = 1.3       # 恒载分项系数
γQ      = 1.5       # 活载分项系数
φdyn    = 1.10      # 动力系数 (A6)
ψ4      = 0.85      # 4台折减 (中列柱)
ψ2      = 0.95      # 2台折减 (端列柱)
αsk     = 0.10      # 卡轨力系数
H_BRAKE = 12        # 小车刹车力 kN/轮 (等分桥架两端)
H_SKEW  = αsk * PMAX  # 卡轨力 kN/轮 = 40

# 轨道梁自重 (kN/m)
G_RAIL_BEAM_10M = 1.18  # QU120 钢轨
G_RAIL_BEAM_15M = 1.18

# 截面估算自重 (含缀条, kN/m)
G_COL_SELF = 2.8   # 格构柱自重 (含缀条约6.5kN分摊)

# ═══════════════════════════════════════════════════════════
#  影响线计算
# ═══════════════════════════════════════════════════════════

def IL(x, L):
    """简支梁支座反力影响线: y = (L-x)/L"""
    if x < 0 or x > L:
        return 0.0
    return (L - x) / L


def scan_wheels(L, num_wheels, gap_between_cars=0.0):
    """
    扫描 N 轮布置，找到最大 IL_sum 和最优位置。

    参数:
        L: 跨度 (m)
        num_wheels: 轮数 (2, 3, 或 4)
        gap_between_cars: 两台吊车之间的最小间距 (m)，0=相切

    返回:
        dict: {IL_sum, x1, positions, details}
    """
    if num_wheels == 2:
        # 1台吊车, 轮距 WS
        wheel_offsets = [0, WS]
        # 理论上还应考虑另一台吊车的轮子
        # 2台吊车紧贴: 轮1@0, 轮2@WS, 轮3@CAR_LEN, 轮4@CAR_LEN+WS
        # 但端列柱只算1跨2台, 这里2轮指单台或端柱简化
        total_len = WS

    elif num_wheels == 3:
        # 1台完整 + 邻台第1轮
        # 轮1@0, 轮2@WS, 轮3@CAR_LEN
        wheel_offsets = [0, WS, CAR_LEN]
        total_len = CAR_LEN

    elif num_wheels == 4:
        # 2台吊车紧贴
        # 轮1@0, 轮2@WS, 轮3@CAR_LEN, 轮4@CAR_LEN+WS
        wheel_offsets = [0, WS, CAR_LEN, CAR_LEN + WS]
        total_len = CAR_LEN + WS

    else:
        raise ValueError(f"不支持的轮数: {num_wheels}")

    # 扫描范围: 第一个轮从 0 到 L-total_len
    # 确保所有轮都在梁上
    x_max = L - total_len
    if x_max < 0:
        x_max = 0  # 梁太短, 只能部分轮子上梁

    best = {"IL_sum": 0, "x1": 0, "positions": [], "IL_values": []}

    # 精细扫描, 步长 0.01m
    step = 0.01
    x = 0.0
    while x <= x_max + 0.001:
        positions = [x + offset for offset in wheel_offsets]
        IL_values = [IL(pos, L) for pos in positions]
        IL_sum = sum(IL_values)

        if IL_sum > best["IL_sum"]:
            best = {
                "IL_sum": round(IL_sum, 6),
                "x1": round(x, 2),
                "positions": [round(p, 2) for p in positions],
                "IL_values": [round(v, 4) for v in IL_values],
            }
        x += step

    return best


# ═══════════════════════════════════════════════════════════
#  荷载计算
# ═══════════════════════════════════════════════════════════

def calc_vertical_load(L, column_type="middle"):
    """
    竖向活载计算

    参数:
        L: 跨度 (m)
        column_type: "middle"(中列柱) | "end"(端列柱)

    返回:
        dict: Dmax, Mmax, 各轮数最优布置
    """
    results = {}

    # 扫描 2/3/4 轮
    # 4轮总展开 = CAR_LEN + WS = 6.5 + 2.8 = 9.3m, L≥9.3m 时4轮可全上
    WHEEL4_SPREAD = CAR_LEN + WS  # 9.3m
    for n in [2, 3, 4]:
        if n == 4 and L < WHEEL4_SPREAD:
            continue  # 梁太短, 4轮不能全上
        result = scan_wheels(L, n)
        results[n] = result

    # 取包络
    all_IL_sums = [(n, r["IL_sum"]) for n, r in results.items()]
    best_n, best_IL = max(all_IL_sums, key=lambda x: x[1])

    # 中间柱承受两横向跨 (共4台吊车)
    # 每跨IL_sum × 400kN, 两跨合计 × ψ4
    if column_type == "middle":
        ψ = ψ4
        Dmax = 2 * best_IL * PMAX * ψ4  # 两侧对称
    else:
        ψ = ψ2
        Dmax = best_IL * PMAX * ψ2

    # 弯矩 (牛腿偏心距 e 按实际取, 暂估 0.5m)
    e = 0.5  # m
    Mmax = Dmax * e

    return {
        "best_wheels": best_n,
        "best_IL_sum": best_IL,
        "Dmax": round(Dmax, 1),
        "Mmax": round(Mmax, 1),
        "eccentricity": e,
        "column_type": column_type,
        "psi": ψ,
        "wheel_results": results,
    }


def calc_horizontal_force(L, column_type="middle"):
    """
    横向水平力计算 (每轮 × IL法)

    返回:
        dict: H_brake, H_skew, H_max (包络)
    """
    # 复用竖向活载的最优轮位
    # 取包络轮数
    results = {}
    WHEEL4_SPREAD = CAR_LEN + WS
    for n in [2, 3, 4]:
        if n == 4 and L < WHEEL4_SPREAD:
            continue
        result = scan_wheels(L, n)
        results[n] = result

    all_IL_sums = [(n, r) for n, r in results.items()]
    _, best_result = max(all_IL_sums, key=lambda x: x[1]["IL_sum"])

    IL_values = best_result["IL_values"]

    # 小车刹车力: 每轮 × IL
    H_brake = sum(IL_i * H_BRAKE for IL_i in IL_values)

    # 卡轨力: 每轮 × IL
    H_skew = sum(IL_i * H_SKEW for IL_i in IL_values)

    H_max = max(H_brake, H_skew)

    return {
        "H_brake": round(H_brake, 1),
        "H_skew": round(H_skew, 1),
        "H_max": round(H_max, 1),
        "method": "每轮 × IL 法",
        "warning": "旧法 α×ΣP 会严重高估 (816→310)",
        "best_wheels": best_result["x1"],
    }


def calc_dead_load(L_left, L_right=0):
    """
    恒载估算

    参数:
        L_left: 左侧梁跨 (m)
        L_right: 右侧梁跨 (m), 端柱为 0

    返回:
        dict: N_g, 各分量
    """
    # 柱自重 (含缀条)
    H_col = 10.4  # m
    G_col = G_COL_SELF * H_col  # kN

    # 轨道梁反力
    if L_right > 0:
        # 中列柱: 两侧各一条轨道梁
        G_beam = G_RAIL_BEAM_10M * (L_left + L_right)
    else:
        G_beam = G_RAIL_BEAM_10M * L_left

    N_g = G_col + G_beam

    return {
        "G_col": round(G_col, 1),
        "G_beam": round(G_beam, 1),
        "N_g": round(N_g, 1),
        "note": "含缀条横L80x6+斜L110x8, ≈6.5kN"
    }


def calc_load_combinations(Dmax, Mmax, H_max, N_g, column_type="middle"):
    """荷载组合 (GB50009 基本组合)"""

    combos = []

    # 组合1: 恒载控制
    N1 = γG * N_g + γQ * Dmax * φdyn
    M1 = γQ * Mmax * φdyn
    combos.append({"name": "1.3恒+1.5活×1.10", "N": round(N1, 1), "M": round(M1, 1), "V": 0})

    # 组合2: 恒+活+横向水平
    N2 = γG * N_g + γQ * Dmax * φdyn + γQ * 0.7 * 0  # 横向水平不产生轴力
    M2 = γQ * Mmax * φdyn
    V2 = γQ * H_max * φdyn
    combos.append({"name": "1.3恒+1.5活×1.10+1.5×0.7×H", "N": round(N2, 1), "M": round(M2, 1), "V": round(V2, 1)})

    # 组合3: 恒+横向水平主导
    N3 = γG * N_g + γQ * 0.7 * Dmax * φdyn
    M3 = γQ * 0.7 * Mmax * φdyn
    V3 = γQ * H_max * φdyn
    combos.append({"name": "1.3恒+1.5H×1.10+1.5×0.7×活", "N": round(N3, 1), "M": round(M3, 1), "V": round(V3, 1)})

    return combos


# ═══════════════════════════════════════════════════════════
#  主程序
# ═══════════════════════════════════════════════════════════

def print_separator(title=""):
    print()
    print("=" * 60)
    if title:
        print(f"  {title}")
        print("=" * 60)


def main():
    # 修复 Windows 控制台编码
    import io
    if sys.stdout.encoding != 'utf-8':
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

    print_separator("码头重型行车钢柱 — 吊车荷载计算")
    print("算法: 影响线法 | 每轮 × IL | 2/3/4轮扫描取包络")
    print("规范: GB50009-2012 | A6重级 | Q355B")

    # ── 10m 跨 ──
    print_separator("10m 标准跨")

    for n in [2, 3, 4]:
        r = scan_wheels(10, n)
        print(f"  {n}轮: IL_sum={r['IL_sum']:.4f}, x1={r['x1']}m, "
              f"轮位={r['positions']}, IL={r['IL_values']}")

    # 中列柱 (10+10)
    print("\n  【中列柱 B/C轴 (10+10) — 4台吊车, ψ4=0.85】")
    vl = calc_vertical_load(10, "middle")
    hz = calc_horizontal_force(10, "middle")
    dl = calc_dead_load(10, 10)
    print(f"  最优轮数: {vl['best_wheels']}轮")
    print(f"  IL_sum = {vl['best_IL_sum']:.4f}")
    print(f"  Dmax = {vl['Dmax']} kN")
    print(f"  Mmax = {vl['Mmax']} kN·m (e={vl['eccentricity']}m)")
    print(f"  H_brake = {hz['H_brake']} kN")
    print(f"  H_skew  = {hz['H_skew']} kN")
    print(f"  H_max   = {hz['H_max']} kN  ← 控制值")
    print(f"  N_g = {dl['N_g']} kN (柱{dl['G_col']} + 梁{dl['G_beam']})")

    combos = calc_load_combinations(vl['Dmax'], vl['Mmax'], hz['H_max'], dl['N_g'], "middle")
    print("\n  荷载组合:")
    for c in combos:
        print(f"  {c['name']}: N={c['N']} kN, M={c['M']} kN·m, V={c.get('V', 0)} kN")

    # 端列柱 (15m单侧 — C3)
    print("\n  【端列柱 D轴 (15m单侧) — 2台吊车, ψ2=0.95】")
    vl_end = calc_vertical_load(15, "end")
    hz_end = calc_horizontal_force(15, "end")
    dl_end = calc_dead_load(15, 0)
    print(f"  最优轮数: {vl_end['best_wheels']}轮")
    print(f"  IL_sum = {vl_end['best_IL_sum']:.4f}")
    print(f"  Dmax = {vl_end['Dmax']} kN")
    print(f"  H_max = {hz_end['H_max']} kN")
    print(f"  N_g = {dl_end['N_g']} kN")

    combos_end = calc_load_combinations(vl_end['Dmax'], vl_end['Mmax'], hz_end['H_max'], dl_end['N_g'], "end")
    print("  荷载组合:")
    for c in combos_end:
        print(f"  {c['name']}: N={c['N']} kN, M={c['M']} kN·m, V={c.get('V', 0)} kN")

    # ── 15m 跨 ──
    print_separator("15m 特殊跨")

    for n in [2, 3, 4]:
        r = scan_wheels(15, n)
        print(f"  {n}轮: IL_sum={r['IL_sum']:.4f}, x1={r['x1']}m, "
              f"轮位={r['positions']}, IL={r['IL_values']}")

    # 中列柱 (10+15)
    print("\n  【中列柱 B/C轴 (10+15) — 4台吊车, ψ4=0.85, 取15m侧控制】")
    vl15 = calc_vertical_load(15, "middle")
    hz15 = calc_horizontal_force(15, "middle")
    dl15 = calc_dead_load(10, 15)
    print(f"  最优轮数: {vl15['best_wheels']}轮")
    print(f"  IL_sum = {vl15['best_IL_sum']:.4f}")
    print(f"  Dmax = {vl15['Dmax']} kN")
    print(f"  Mmax = {vl15['Mmax']} kN·m")
    print(f"  H_max = {hz15['H_max']} kN")
    print(f"  N_g = {dl15['N_g']} kN")

    combos15 = calc_load_combinations(vl15['Dmax'], vl15['Mmax'], hz15['H_max'], dl15['N_g'], "middle")
    print("  荷载组合:")
    for c in combos15:
        print(f"  {c['name']}: N={c['N']} kN, M={c['M']} kN·m, V={c.get('V', 0)} kN")

    # ── 汇总 ──
    print_separator("荷载汇总 (PKPM 输入值)")
    print(f"  {'工况':<25} {'Dmax(kN)':>10} {'Mmax(kN·m)':>12} {'Hmax(kN)':>10} {'N_g(kN)':>10}")
    print(f"  {'-'*65}")
    print(f"  {'C1 中列标准跨 (10+10)':<25} {vl['Dmax']:>10} {vl['Mmax']:>12} {hz['H_max']:>10} {dl['N_g']:>10}")
    print(f"  {'C2 中列特殊跨 (10+15)':<25} {vl15['Dmax']:>10} {vl15['Mmax']:>12} {hz15['H_max']:>10} {dl15['N_g']:>10}")
    print(f"  {'C3 端列柱 (15m单侧)':<25} {vl_end['Dmax']:>10} {vl_end['Mmax']:>12} {hz_end['H_max']:>10} {dl_end['N_g']:>10}")

    print_separator("下一步")
    print("  1. 将上述荷载值录入 PKPM 模型")
    print("  2. 运行 SATWE 计算")
    print("  3. 对比 AI 计算 vs PKPM 结果")
    print("  4. 如偏差 >10%, 分析原因调整")
    print()

    return 0


if __name__ == "__main__":
    sys.exit(main())
