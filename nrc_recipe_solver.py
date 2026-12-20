"""
NRC 2006（下限=RA，上限=SUL）鲜粮配方求解器与独立审计器 (OR-Tools MILP)

直接读取:
  - 原料库_求解器专用锁定版.xlsx (生鲜营养数据库_锁定版 + 角色互斥规则)
  - AAFCO_NRC_犬营养标准_per1000kcal.xlsx (NRC2006_per1000kcal)

依赖:
  pip install ortools openpyxl pandas
"""

from pathlib import Path
import math
from typing import Dict, List, Optional, Tuple
import pandas as pd
from ortools.linear_solver import pywraplp

NUTRIENT_COL_MAP = {
    "protein_g": "蛋白质（g/100克）",
    "fat_g": "总脂肪（粗脂肪）（g/100克）",
    "moisture_g": "水分（g/100克）",
    "fiber_g": "总膳食纤维（g/100克）",
    "carb_g": "碳水化合物（g/100克）",
    "ash_g": "灰分（g/100克）",
    "linoleic_18_2_g": "多不饱和脂肪酸 18:2（g/100克）",
    "arachidonic_20_4_g": "多不饱和脂肪酸 20:4（g/100克）",
    "epa_g": "多不饱和脂肪酸 20:5 n-3 (EPA)（g/100克）",
    "dha_g": "多不饱和脂肪酸 22:6 n-3 (DHA)（g/100克）",
    "calcium_mg": "钙（mg/100克）",
    "phosphorus_mg": "磷（mg/100克）",
    "magnesium_mg": "镁（mg/100克）",
    "sodium_mg": "钠（mg/100克）",
    "iron_mg": "铁（mg/100克）",
    "copper_mg": "铜（mg/100克）",
    "zinc_mg": "锌（mg/100克）",
    "manganese_mg": "锰（mg/100克）",
    "selenium_ug": "硒（µg/100克）",
    "iodine_ug": "碘（µg/100克）",
    "vit_a_re_ug": "视黄醇（µg/100克）",
    "vit_d_ug": "维生素D（D2+D3）（µg/100克）",
    "vit_e_mg": "维生素E（α-生育酚）（mg/100克）",
    "vit_b1_mg": "维生素B1（硫胺素）（mg/100克）",
    "vit_b2_mg": "维生素B2（核黄素）（mg/100克）",
    "vit_b3_mg": "维生素B3（烟酸）（mg/100克）",
    "vit_b5_mg": "维生素B5（泛酸）（mg/100克）",
    "vit_b6_mg": "维生素B6（mg/100克）",
    "folate_ug": "总叶酸（µg/100克）",
    "vit_b12_ug": "维生素B12（µg/100克）",
    "choline_mg": "总胆碱（mg/100克）",
    "arginine_g": "精氨酸（g/100克）",
    "histidine_g": "组氨酸（g/100克）",
    "isoleucine_g": "异亮氨酸（g/100克）",
    "leucine_g": "亮氨酸（g/100克）",
    "lysine_g": "赖氨酸（g/100克）",
    "methionine_g": "蛋氨酸（g/100克）",
    "cystine_g": "胱氨酸（g/100克）",
    "phenylalanine_g": "苯丙氨酸（g/100克）",
    "tyrosine_g": "酪氨酸（g/100克）",
    "threonine_g": "苏氨酸（g/100克）",
    "tryptophan_g": "色氨酸（g/100克）",
    "valine_g": "缬氨酸（g/100克）",
    "potassium_mg": "钾（mg/100克）",
    "vit_k1_ug": "维生素K1（叶绿醌）（µg/100克）",
    "vit_k2_ug": "维生素K2（MK-4）（µg/100克）",
    "fatty_18_3_g": "多不饱和脂肪酸 18:3（g/100克）",
}
COMBINED_NUTRIENTS = {
    "methionine_cystine_g": ("methionine_g", "cystine_g"),
    "phenylalanine_tyrosine_g": ("phenylalanine_g", "tyrosine_g"),
    "epa_dha_g": ("epa_g", "dha_g"),
    "vit_k_ug": ("vit_k1_ug", "vit_k2_ug"),
}


def load_nrc_standards(std_xlsx: str, life_stage: str) -> Dict[str, dict]:
    """从 Excel 读取 NRC 2006 标准：下限 = RA，上限 = SUL"""
    df = pd.read_excel(std_xlsx, sheet_name="NRC2006_per1000kcal")
    stage = life_stage.upper()
    if stage.startswith("PUPPY"):
        ra_col, sul_col = "幼犬_RA推荐值", "幼犬_SUL安全上限"
    elif stage == "ADULT":
        ra_col, sul_col = "成犬_RA推荐值", "成犬_SUL安全上限"
    else:
        raise ValueError(f"不支持的生命阶段: {life_stage}")

    standards = {}
    for _, r in df.iterrows():
        key = str(r["nutrient_key"]).strip()
        ra = None if pd.isna(r[ra_col]) else float(r[ra_col])
        sul = None if pd.isna(r[sul_col]) else float(r[sul_col])
        if ra is not None or sul is not None:
            if key == "chloride_mg":
                continue
            if key not in NUTRIENT_COL_MAP and key not in COMBINED_NUTRIENTS:
                raise ValueError(f"未映射的适用NRC标准: {key}")
            if key in standards:
                raise ValueError(f"重复NRC标准: {key}")
            standards[key] = {"ra_min": ra, "sul_max": sul, "name": r["中文名称"], "unit": r["单位"]}

    # 安全兜底：NRC 2006 未单列碘 SUL，工程上强制限制碘不超过 3 * RA (660 µg/1000kcal)，防海带粉过量
    if "iodine_ug" in standards and standards["iodine_ug"]["sul_max"] is None:
        standards["iodine_ug"]["sul_max"] = standards["iodine_ug"]["ra_min"] * 3.0

    return standards


def load_locked_pool(
    ing_xlsx: str,
    life_stage: str,
    allergies: Optional[List[str]] = None,
) -> Tuple[List[dict], Dict[str, Tuple[int, int]]]:
    """一次性全量读取锁定原料库（SSOT），禁止分页漏扫"""
    df = pd.read_excel(ing_xlsx, sheet_name="生鲜营养数据库_锁定版")
    rules_df = pd.read_excel(ing_xlsx, sheet_name="角色互斥规则")

    allergy_set = set(allergies or [])
    seen_ids = set()
    pool = []
    stage = life_stage.upper()

    for _, r in df.iterrows():
        iid = str(r["id"]).strip()
        if iid in seen_ids:
            raise ValueError(f"检测到重复食材 ID: {iid}")
        seen_ids.add(iid)

        if int(r["is_enabled"]) != 1 or int(r["is_locked"]) != 1:
            continue
        if iid in allergy_set:
            continue
        if stage.startswith("PUPPY") and int(r["suitable_puppy"]) != 1:
            continue
        if stage == "ADULT" and int(r["suitable_adult"]) != 1:
            continue

        nuts = {}
        for k, col in NUTRIENT_COL_MAP.items():
            if pd.isna(r[col]):
                raise ValueError(f"食材 {iid} 营养数据未知: {col}")
            val = float(r[col])
            if not math.isfinite(val) or val < 0:
                raise ValueError(f"食材 {iid} 营养数据无效: {col}")
            if k == "vit_d_ug" and val == 0.0:
                iu_col = "维生素D（D2+D3，国际单位）（IU/100克）"
                iu_val = float(r[iu_col]) if pd.notna(r[iu_col]) else 0.0
                if iu_val > 0:
                    val = iu_val / 40.0
            nuts[k] = val
        for key, parts in COMBINED_NUTRIENTS.items():
            nuts[key] = sum(nuts[part] for part in parts)

        pool.append({
            "id": iid,
            "name": str(r["中文食材名"]).strip(),
            "role_group": str(r["role_group"]).strip(),
            "state": str(r["state"]).strip(),
            "kcal": float(r["热量（kcal/100克）"]),
            "min_g": float(r["min_g"]),
            "max_g": float(r["max_g"]),
            "precision": float(r["precision"]),
            "nutrients": nuts,
        })

    group_limits = {
        str(r["role_group"]).strip(): (int(r["min_count"]), int(r["max_count"]))
        for _, r in rules_df.iterrows()
    }
    return pool, group_limits


def round_to_step(val: float, step: float) -> float:
    if step <= 0:
        return round(val, 2)
    return round(round(val / step) * step, 4)


def solve_nrc_recipe(
    pool: List[dict],
    target_kcal: float,
    standards: Dict[str, dict],
    group_limits: Dict[str, Tuple[int, int]],
    ca_p_range: Tuple[float, float] = (1.1, 1.5),
    o6_epadha_range: Tuple[float, float] = (3.0, 5.0),
    kcal_tolerance: float = 0.03,
    rounding_margin: float = 0.015,
) -> dict:
    """
    OR-Tools CBC 确定性 MILP 求解（下限=RA, 上限=SUL）
    加入 rounding_margin（默认 1.5% 安全缓冲）和轻量用量惩罚，
    确保四舍五入后依然通过独立审计，且不会把海带粉/蔬菜拉满到上限。
    """
    solver = pywraplp.Solver.CreateSolver("CBC")
    if not solver:
        raise RuntimeError("CBC 求解器初始化失败")

    scale = target_kcal / 1000.0
    w = {ing["id"]: solver.NumVar(0.0, ing["max_g"], f"w_{ing['id']}") for ing in pool}
    y = {ing["id"]: solver.IntVar(0, 1, f"y_{ing['id']}") for ing in pool}

    deficit_ratio = {
        k: solver.NumVar(0.0, solver.infinity(), f"def_{k}")
        for k, rule in standards.items()
        if rule["ra_min"] is not None and rule["ra_min"] > 0
    }

    # 目标函数：1. 压零相对缺口  2. 控制食材种类  3. 轻量抑制多余用量（尤其补剂/海带粉）
    obj = solver.Objective()
    for var in deficit_ratio.values():
        obj.SetCoefficient(var, 10000.0)
    for ing in pool:
        iid = ing["id"]
        obj.SetCoefficient(y[iid], 10.0)
        # 对高浓缩补剂给略高的克数惩罚，避免“够用还拉满到max_g”
        weight_penalty = 2.0 if ing["role_group"] in ("iodine_source", "calcium_source", "omega3_oil") else 0.03
        obj.SetCoefficient(w[iid], weight_penalty)
    obj.SetMinimization()

    # 1. 热量约束（内部收紧 0.5%，防四舍五入越界）
    inner_tol = max(0.005, kcal_tolerance - 0.008)
    kcal_ct_lo = solver.Constraint(target_kcal * (1 - inner_tol), solver.infinity())
    kcal_ct_hi = solver.Constraint(-solver.infinity(), target_kcal * (1 + inner_tol))
    for ing in pool:
        c = ing["kcal"] / 100.0
        kcal_ct_lo.SetCoefficient(w[ing["id"]], c)
        kcal_ct_hi.SetCoefficient(w[ing["id"]], c)

    # 2. 最小有效克数 & 最大安全克数（对非主肉/非补剂，按 target_kcal 动态温和收紧上限）
    for ing in pool:
        iid = ing["id"]
        min_g = ing["min_g"]
        max_g = ing["max_g"]
        if ing["role_group"] in ("veg_other", "veg_leafy", "gourd", "tuber"):
            max_g = min(max_g, max(min_g, target_kcal * 0.15))  # 例：400kcal 时单种蔬菜最多 60g
        elif ing["role_group"] == "mushroom":
            max_g = min(max_g, max(min_g, target_kcal * 0.08))  # 例：400kcal 时单种菌菇最多 32g
        ct_min = solver.Constraint(0.0, solver.infinity())
        ct_min.SetCoefficient(w[iid], 1.0)
        ct_min.SetCoefficient(y[iid], -min_g)

        ct_max = solver.Constraint(-solver.infinity(), 0.0)
        ct_max.SetCoefficient(w[iid], 1.0)
        ct_max.SetCoefficient(y[iid], -max_g)

    # 3. 同类角色互斥数量限制
    for group, (g_min, g_max) in group_limits.items():
        g_ids = [ing["id"] for ing in pool if ing["role_group"] == group]
        if not g_ids:
            continue
        ct = solver.Constraint(g_min, g_max)
        for iid in g_ids:
            ct.SetCoefficient(y[iid], 1.0)

    # 4. NRC 2006 约束：下限 = RA*(1+缓冲)，上限 = SUL*(1-缓冲)
    for nut, rule in standards.items():
        if rule["ra_min"] is not None and rule["ra_min"] > 0:
            min_target = rule["ra_min"] * scale * (1.0 + rounding_margin)
            ct = solver.Constraint(0.0, solver.infinity())
            for ing in pool:
                ct.SetCoefficient(w[ing["id"]], (ing["nutrients"][nut] - rule["ra_min"] * (1.0 + rounding_margin) * ing["kcal"] / 1000.0) / 100.0)
            ct.SetCoefficient(deficit_ratio[nut], min_target)
        if rule["sul_max"] is not None:
            max_target = rule["sul_max"] * scale * (1.0 - rounding_margin)
            ct = solver.Constraint(-solver.infinity(), 0.0)
            for ing in pool:
                ct.SetCoefficient(w[ing["id"]], (ing["nutrients"][nut] - rule["sul_max"] * (1.0 - rounding_margin) * ing["kcal"] / 1000.0) / 100.0)

    # 6. 内脏供能占比固定 3%（按每 1000 kcal 30 kcal，organ_liver + organ_other 合计）
    organ_ids = [ing for ing in pool if ing["role_group"] in ("organ_liver", "organ_other")]
    if organ_ids:
        org_target_kcal = target_kcal * 0.03
        org_lo = solver.Constraint(org_target_kcal * 0.90, solver.infinity())
        org_hi = solver.Constraint(-solver.infinity(), org_target_kcal * 1.10)
        for ing in organ_ids:
            c = ing["kcal"] / 100.0
            org_lo.SetCoefficient(w[ing["id"]], c)
            org_hi.SetCoefficient(w[ing["id"]], c)

    # 7. 干物质 (DM%) 宏量营养线性约束：蛋白 35%~45%, 脂肪 14%~16%, 粗纤维 <= 5%, 其余给碳水(NFE)
    # 线性化: Total_X / Total_DM >= r  <=>  Total_X - r * Total_DM >= 0
    # 内部收紧 dm_buf=0.003 (0.3%) 防四舍五入卡边越界
    dm_buf = 0.003
    dm_rules = [
        ("protein_g", 0.35 + dm_buf, 0.45 - dm_buf),
        ("fat_g",     0.14 + dm_buf, 0.16 - dm_buf),
        ("fiber_g",   None,          0.05 - dm_buf),
    ]
    for nut, r_min, r_max in dm_rules:
        if r_min is not None:
            ct_lo = solver.Constraint(0.0, solver.infinity())
            for ing in pool:
                x = ing["nutrients"][nut] / 100.0
                dm = max(0.0, 100.0 - ing["nutrients"]["moisture_g"]) / 100.0
                ct_lo.SetCoefficient(w[ing["id"]], x - r_min * dm)
        if r_max is not None:
            ct_hi = solver.Constraint(-solver.infinity(), 0.0)
            for ing in pool:
                x = ing["nutrients"][nut] / 100.0
                dm = max(0.0, 100.0 - ing["nutrients"]["moisture_g"]) / 100.0
                ct_hi.SetCoefficient(w[ing["id"]], x - r_max * dm)

    # 5. 钙磷比线性约束（内部各收紧 0.02 防舍入越界）
    if "calcium_mg" in standards and "phosphorus_mg" in standards:
        r_min, r_max = ca_p_range[0] + 0.02, ca_p_range[1] - 0.02
        ct_lo = solver.Constraint(0.0, solver.infinity())
        ct_hi = solver.Constraint(-solver.infinity(), 0.0)
        for ing in pool:
            ca = ing["nutrients"]["calcium_mg"] / 100.0
            p = ing["nutrients"]["phosphorus_mg"] / 100.0
            ct_lo.SetCoefficient(w[ing["id"]], ca - r_min * p)
            ct_hi.SetCoefficient(w[ing["id"]], ca - r_max * p)

    # 8. O6 (18:2 + 20:4) : (EPA + DHA) = 3:1 ~ 5:1 线性约束（内部收紧 0.10 防舍入越界）
    if o6_epadha_range is not None:
        o_min, o_max = o6_epadha_range[0] + 0.10, o6_epadha_range[1] - 0.10
        o6_lo = solver.Constraint(0.0, solver.infinity())
        o6_hi = solver.Constraint(-solver.infinity(), 0.0)
        for ing in pool:
            n = ing["nutrients"]
            o6 = (n["linoleic_18_2_g"] + n["arachidonic_20_4_g"]) / 100.0
            ed = (n["epa_g"] + n["dha_g"]) / 100.0
            o6_lo.SetCoefficient(w[ing["id"]], o6 - o_min * ed)
            o6_hi.SetCoefficient(w[ing["id"]], o6 - o_max * ed)

    status = solver.Solve()
    status_map = {
        pywraplp.Solver.OPTIMAL: "OPTIMAL",
        pywraplp.Solver.FEASIBLE: "FEASIBLE",
        pywraplp.Solver.INFEASIBLE: "INFEASIBLE",
    }
    status_name = status_map.get(status, str(status))
    if status not in (pywraplp.Solver.OPTIMAL, pywraplp.Solver.FEASIBLE):
        return {"status": status_name, "is_compliant": False, "items": [], "gaps": {}}

    valid_ids = {ing["id"] for ing in pool}
    items = []
    for ing in pool:
        iid = ing["id"]
        if y[iid].solution_value() > 0.5 and w[iid].solution_value() > 0:
            if iid not in valid_ids:
                raise RuntimeError(f"非法库外 ID: {iid}")
            grams = round_to_step(w[iid].solution_value(), ing["precision"])
            if grams > 0:
                items.append({
                    "id": iid,
                    "name": ing["name"],
                    "role_group": ing["role_group"],
                    "state": ing["state"],
                    "grams": grams,
                })

    actual_energy = sum(it["grams"] * next(ing["kcal"] for ing in pool if ing["id"] == it["id"]) / 100.0 for it in items)
    gaps = {}
    for nut, var in deficit_ratio.items():
        min_target = standards[nut]["ra_min"] * actual_energy / 1000.0
        actual = sum(it["grams"] * next(ing["nutrients"][nut] for ing in pool if ing["id"] == it["id"]) / 100.0 for it in items)
        ratio = max(0.0, min_target - actual) / min_target if min_target > 0 else 0.0
        if ratio > 1e-9:
            gaps[nut] = {
                "name": standards[nut]["name"],
                "missing": round(ratio * min_target, 3),
                "missing_pct": round(ratio * 100, 1),
            }

    audit = audit_nrc_recipe(items, pool, target_kcal, standards, ca_p_range=ca_p_range, kcal_tolerance=kcal_tolerance, o6_epadha_range=o6_epadha_range)
    return {
        "status": status_name,
        "is_compliant": len(gaps) == 0 and audit["is_fully_compliant"],
        "items": items,
        "gaps": gaps,
    }


def audit_nrc_recipe(
    items: List[dict],
    pool: List[dict],
    target_kcal: float,
    standards: Dict[str, dict],
    ca_p_range: Tuple[float, float] = (1.1, 1.5),
    kcal_tolerance: float = 0.03,
    o6_epadha_range: Tuple[float, float] = (3.0, 5.0),
) -> dict:
    """独立审计：用最终四舍五入后的克数重新从锁定快照累加校验"""
    pool_map = {ing["id"]: ing for ing in pool}
    total_kcal = 0.0
    totals = {k: 0.0 for k in standards}

    for it in items:
        ing = pool_map[it["id"]]
        g = it["grams"]
        total_kcal += g * ing["kcal"] / 100.0
        for k in standards:
            totals[k] += g * ing["nutrients"][k] / 100.0

    scale = total_kcal / 1000.0
    failed = []
    if not math.isfinite(total_kcal) or total_kcal <= 0:
        failed.append("invalid_actual_kcal")
    if not standards:
        failed.append("empty_standards")
    if not (target_kcal * (1 - kcal_tolerance) <= total_kcal <= target_kcal * (1 + kcal_tolerance)):
        failed.append("kcal")

    for k, rule in standards.items():
        actual = totals[k]
        if not math.isfinite(actual):
            failed.append(f"{k}(invalid_total)")
            continue
        if rule["ra_min"] is not None and actual + 1e-9 < rule["ra_min"] * scale:
            failed.append(f"{k}(低于RA)")
        if rule["sul_max"] is not None and actual - 1e-9 > rule["sul_max"] * scale:
            failed.append(f"{k}(超过SUL)")

    ca = totals.get("calcium_mg", 0.0)
    p = totals.get("phosphorus_mg", 0.0)
    ca_p = (ca / p) if p > 0 else 0.0
    if not (ca_p_range[0] <= ca_p <= ca_p_range[1]):
        failed.append(f"ca_p_ratio({ca_p:.2f})")

    total_dm = sum(
        it["grams"] * max(0.0, 100.0 - pool_map[it["id"]]["nutrients"]["moisture_g"]) / 100.0
        for it in items
    )
    protein_g = sum(it["grams"] * pool_map[it["id"]]["nutrients"]["protein_g"] / 100.0 for it in items)
    fat_g = sum(it["grams"] * pool_map[it["id"]]["nutrients"]["fat_g"] / 100.0 for it in items)
    fiber_g = sum(it["grams"] * pool_map[it["id"]]["nutrients"]["fiber_g"] / 100.0 for it in items)
    ash_g = sum(it["grams"] * pool_map[it["id"]]["nutrients"]["ash_g"] / 100.0 for it in items)
    carb_total_g = sum(it["grams"] * pool_map[it["id"]]["nutrients"]["carb_g"] / 100.0 for it in items)
    p_dm = (protein_g / total_dm * 100.0) if total_dm > 0 else 0.0
    f_dm = (fat_g / total_dm * 100.0) if total_dm > 0 else 0.0
    fib_dm = (fiber_g / total_dm * 100.0) if total_dm > 0 else 0.0
    ash_dm = (ash_g / total_dm * 100.0) if total_dm > 0 else 0.0
    nfe_carb_dm = max(0.0, 100.0 - p_dm - f_dm - fib_dm - ash_dm)
    carb_total_dm = (carb_total_g / total_dm * 100.0) if total_dm > 0 else 0.0

    if not (35.0 <= p_dm <= 45.0):
        failed.append(f"protein_dm({p_dm:.1f}%)")
    if not (14.0 <= f_dm <= 16.0):
        failed.append(f"fat_dm({f_dm:.1f}%)")
    if fib_dm > 5.0:
        failed.append(f"fiber_dm({fib_dm:.1f}%)")

    o6_g = sum(
        it["grams"] * (pool_map[it["id"]]["nutrients"]["linoleic_18_2_g"] + pool_map[it["id"]]["nutrients"]["arachidonic_20_4_g"]) / 100.0
        for it in items
    )
    epa_dha_g = sum(
        it["grams"] * (pool_map[it["id"]]["nutrients"]["epa_g"] + pool_map[it["id"]]["nutrients"]["dha_g"]) / 100.0
        for it in items
    )
    o6_ed_ratio = (o6_g / epa_dha_g) if epa_dha_g > 0 else 0.0
    if o6_epadha_range is not None and not (o6_epadha_range[0] <= o6_ed_ratio <= o6_epadha_range[1]):
        failed.append(f"o6_epadha_ratio({o6_ed_ratio:.2f})")

    return {
        "total_kcal": round(total_kcal, 1),
        "actual_kcal_unrounded": total_kcal,
        "nutrient_density_per_1000kcal": {k: v / scale for k, v in totals.items()} if scale > 0 and math.isfinite(scale) else {},
        "ca_p_ratio": round(ca_p, 2),
        "o6_g": round(o6_g, 2),
        "epa_dha_g": round(epa_dha_g, 2),
        "o6_epadha_ratio": round(o6_ed_ratio, 2),
        "protein_dm_pct": round(p_dm, 1),
        "fat_dm_pct": round(f_dm, 1),
        "fiber_dm_pct": round(fib_dm, 1),
        "ash_dm_pct": round(ash_dm, 1),
        "nfe_carb_dm_pct": round(nfe_carb_dm, 1),
        "carb_total_dm_pct": round(carb_total_dm, 1),
        "failed": failed,
        "is_fully_compliant": len(failed) == 0,
    }



def solve_master_1000kcal(
    pool: List[dict],
    standards: Dict[str, dict],
    group_limits: Dict[str, Tuple[int, int]],
    ca_p_range: Tuple[float, float] = (1.1, 1.5),
    kcal_tolerance: float = 0.03,
    rounding_margin: float = 0.015,
    o6_epadha_range: Tuple[float, float] = (3.0, 5.0),
) -> dict:
    """固定按 1,000 kcal NRC 2006 标准求解母配方（所有比例与营养上下限均以 1,000 kcal 为基准）"""
    res = solve_nrc_recipe(
        pool=pool,
        target_kcal=1000.0,
        standards=standards,
        group_limits=group_limits,
        ca_p_range=ca_p_range,
        kcal_tolerance=kcal_tolerance,
        rounding_margin=rounding_margin,
        o6_epadha_range=o6_epadha_range,
    )
    res["base_kcal"] = 1000.0
    res["audit_1000kcal"] = audit_nrc_recipe(
        res["items"], pool, 1000.0, standards, ca_p_range=ca_p_range, kcal_tolerance=kcal_tolerance, o6_epadha_range=o6_epadha_range
    )
    res["is_compliant"] = res["is_compliant"] and res["audit_1000kcal"]["is_fully_compliant"]
    return res


def scale_recipe(
    master_result: dict,
    dog_der_kcal: float,
    pool: List[dict],
) -> dict:
    """按犬只每日热量需求（DER / 母配方实际热量）将 1,000 kcal 母配方等比缩放"""
    if dog_der_kcal <= 0:
        raise ValueError("dog_der_kcal 必须大于 0")
    pool_map = {ing["id"]: ing for ing in pool}
    master_kcal = sum(it["grams"] * pool_map[it["id"]]["kcal"] / 100.0 for it in master_result["items"])
    if not math.isfinite(master_kcal) or master_kcal <= 0:
        raise ValueError("母配方实际热量无效")
    factor = dog_der_kcal / master_kcal
    scaled_items = []
    actual_kcal = 0.0
    for it in master_result["items"]:
        ing = pool_map[it["id"]]
        grams = round_to_step(it["grams"] * factor, ing["precision"])
        actual_kcal += grams * ing["kcal"] / 100.0
        scaled_items.append({
            **it,
            "grams": grams,
        })
    return {
        "target_kcal": round(dog_der_kcal, 1),
        "actual_kcal": round(actual_kcal, 1),
        "scale_factor": round(factor, 4),
        "items": scaled_items,
    }



def plan_audited_batch(master_result, dog_der_kcal, pool, standards,
                       ca_p_range=(1.1, 1.5), max_days=7, kcal_tolerance=0.03):
    """Return only independently audited rounded batches; otherwise block."""
    if not math.isfinite(dog_der_kcal) or dog_der_kcal <= 0:
        raise ValueError("DER invalid")
    if not master_result.get("is_compliant") or not standards:
        raise ValueError("Master or standards invalid")
    attempts = []
    for days in range(1, max_days + 1):
        target = dog_der_kcal * days
        batch = scale_recipe(master_result, target, pool)
        audit = audit_nrc_recipe(batch["items"], pool, target, standards,
                                 ca_p_range=ca_p_range, kcal_tolerance=kcal_tolerance)
        if audit["actual_kcal_unrounded"] < dog_der_kcal:
            audit["failed"].append("batch_less_than_daily_der")
            audit["is_fully_compliant"] = False
        attempts.append({"days": days, "failed": audit["failed"]})
        if audit["is_fully_compliant"]:
            actual = audit["actual_kcal_unrounded"]
            return {"is_compliant": True, "batch": batch, "audit": audit,
                    "planned_days": days, "days_per_batch": actual / dog_der_kcal,
                    "daily_fraction": dog_der_kcal / actual, "attempts": attempts}
    return {"is_compliant": False, "batch": None, "attempts": attempts}


if __name__ == "__main__":
    base = Path("/working_dir/c_08dc0560c57ac321/artifacts/file_generation/ttl=63d/output")
    ing_file = str(base / "原料库_求解器专用锁定版.xlsx")
    std_file = str(base / "AAFCO_NRC_犬营养标准_per1000kcal.xlsx")

    for stage, ca_p, sample_der in [("ADULT", (1.1, 1.5), 600), ("PUPPY", (1.1, 1.4), 400)]:
        print(f"\n==================== {stage} 1000kcal 标准母配方 (Ca:P={ca_p}) ====================")
        stds = load_nrc_standards(std_file, stage)
        pool, rules = load_locked_pool(ing_file, stage)
        master = solve_master_1000kcal(pool, stds, rules, ca_p_range=ca_p)
        print("求解状态:", master["status"], "| 是否零缺口:", master["is_compliant"])
        for it in master["items"]:
            print(f"  - [{it['role_group']}] {it['name']} ({it['state']}): {it['grams']} g")
        if master["gaps"]:
            print("缺口清单:")
            for k, g in master["gaps"].items():
                print(f"  ! {g['name']}: 缺 {g['missing']} ({g['missing_pct']}%)")
        print("1000kcal 独立审计:", master["audit_1000kcal"])

        scaled = scale_recipe(master, sample_der, pool)
        print(f"--- 等比缩放示例 -> {sample_der} kcal (系数 {scaled['scale_factor']}, 实得 {scaled['actual_kcal']} kcal) ---")
        for it in scaled["items"]:
            print(f"  - {it['name']}: {it['grams']} g")