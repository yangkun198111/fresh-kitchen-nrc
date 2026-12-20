"""
犬鲜粮配方 FastAPI 后端接口（基于 1,000 kcal NRC 2006 母配方求解器）

推荐部署目录结构：
  project/
  ├── app.py
  ├── nrc_recipe_solver.py
  └── data/
      ├── ingredients/
      │   └── ingredients.xlsx     # 更新原料库时仅替换此文件
      └── standards/
          └── nrc_2006.xlsx        # 锁定 NRC 2006 标准

启动命令:
  pip install fastapi uvicorn ortools openpyxl pandas pydantic
  uvicorn app:app --host 0.0.0.0 --port 8000 --reload
"""

from datetime import datetime, timezone
import hashlib
from pathlib import Path
from typing import List, Optional, Tuple

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

from nrc_recipe_solver import (
    load_locked_pool,
    load_nrc_standards,
    scale_recipe,
    plan_audited_batch,
    solve_master_1000kcal,
)

BASE_DIR = Path(__file__).resolve().parent


def resolve_data_paths() -> Tuple[Path, Path]:
    """按优先级自动解析原料库与 NRC 2006 标准文件路径（兼容 GitHub 根目录与 data/ 目录）"""
    ing_candidates = [
        BASE_DIR / "data" / "ingredients" / "ingredients.xlsx",
        BASE_DIR / "ingredients.xlsx",
        BASE_DIR / "原料库_求解器专用锁定版.xlsx",
    ]
    std_candidates = [
        BASE_DIR / "data" / "standards" / "nrc_2006.xlsx",
        BASE_DIR / "NRC-2006-review-1.xlsx",
        BASE_DIR / "AAFCO_NRC_犬营养标准_per1000kcal.xlsx",
    ]

    ing_path = next((c for c in ing_candidates if c.exists()), ing_candidates[1])
    std_path = next((c for c in std_candidates if c.exists()), std_candidates[1])
    return ing_path, std_path


def file_sha256_short(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:12]


DEFAULT_DER_FACTORS = {
    "ADULT_NEUTERED": 1.6,
    "ADULT_INTACT": 1.8,
    "ADULT_ACTIVE": 2.0,
    "ADULT_SENIOR": 1.4,
    "ADULT_WEIGHT_LOSS": 1.0,
    "PUPPY_UNDER_4M": 3.0,
    "PUPPY_4_TO_12M": 2.0,
}


def calc_der(
    weight_kg: float,
    life_stage: str,
    activity_key: Optional[str] = None,
    custom_factor: Optional[float] = None,
    custom_der_kcal: Optional[float] = None,
) -> dict:
    """计算静息能量需求 RER 与每日能量需求 DER (kcal/天)"""
    if weight_kg <= 0:
        raise ValueError("weight_kg 必须大于 0")
    rer = 70.0 * (weight_kg ** 0.75)

    if custom_der_kcal is not None:
        if custom_der_kcal <= 0:
            raise ValueError("custom_der_kcal 必须大于 0")
        return {
            "rer_kcal": round(rer, 1),
            "der_factor": round(custom_der_kcal / rer, 2),
            "der_kcal": round(custom_der_kcal, 1),
            "source": "custom_der_kcal",
        }

    if custom_factor is not None:
        factor = custom_factor
        source = "custom_factor"
    else:
        default_key = "PUPPY_4_TO_12M" if life_stage.upper().startswith("PUPPY") else "ADULT_NEUTERED"
        key = (activity_key or default_key).upper()
        factor = DEFAULT_DER_FACTORS.get(key, DEFAULT_DER_FACTORS[default_key])
        source = key

    return {
        "rer_kcal": round(rer, 1),
        "der_factor": factor,
        "der_kcal": round(rer * factor, 1),
        "source": source,
    }


class RecipeRequest(BaseModel):
    weight_kg: float = Field(..., gt=0, description="犬只体重 (kg)")
    life_stage: str = Field("ADULT", description="ADULT 或 PUPPY")
    activity_key: Optional[str] = Field(
        None,
        description="可选：ADULT_NEUTERED / ADULT_INTACT / ADULT_ACTIVE / ADULT_SENIOR / ADULT_WEIGHT_LOSS / PUPPY_UNDER_4M / PUPPY_4_TO_12M",
    )
    custom_factor: Optional[float] = Field(None, gt=0, description="可选：自定义 DER 系数")
    custom_der_kcal: Optional[float] = Field(None, gt=0, description="可选：直接指定每日目标热量 (kcal)")
    allergies: List[str] = Field(default_factory=list, description="过敏/排除食材 ID 列表（如 ['ING_004_FDC174046']）")
    kcal_tolerance: float = Field(0.03, gt=0, le=0.1, description="热量容差（默认 3%）")


app = FastAPI(
    title="犬鲜粮 NRC 2006 配方求解 API",
    version="1.0.0",
    description="基于 1,000 kcal NRC 2006 标准母配方（下限=RA，上限=SUL）求解并按 DER 等比缩放。",
)


@app.get("/health")
def health():
    ing_path, std_path = resolve_data_paths()
    return {
        "status": "ok",
        "ingredients_file": str(ing_path.name),
        "ingredients_exists": ing_path.exists(),
        "ingredients_sha256": file_sha256_short(ing_path) if ing_path.exists() else None,
        "standards_file": str(std_path.name),
        "standards_exists": std_path.exists(),
        "standards_sha256": file_sha256_short(std_path) if std_path.exists() else None,
    }


@app.post("/api/recipe/generate")
def generate_recipe(req: RecipeRequest):
    ing_path, std_path = resolve_data_paths()
    if not ing_path.exists():
        raise HTTPException(status_code=500, detail=f"未找到原料库文件: {ing_path}")
    if not std_path.exists():
        raise HTTPException(status_code=500, detail=f"未找到营养标准文件: {std_path}")

    stage = req.life_stage.upper()
    if not (stage == "ADULT" or stage.startswith("PUPPY")):
        raise HTTPException(status_code=400, detail="life_stage 仅支持 ADULT 或 PUPPY")

    ca_p_range = (1.1, 1.4) if stage.startswith("PUPPY") else (1.1, 1.5)
    energy = calc_der(
        weight_kg=req.weight_kg,
        life_stage=stage,
        activity_key=req.activity_key,
        custom_factor=req.custom_factor,
        custom_der_kcal=req.custom_der_kcal,
    )

    try:
        standards = load_nrc_standards(str(std_path), stage)
        pool, group_limits = load_locked_pool(str(ing_path), stage, allergies=req.allergies)
        master = solve_master_1000kcal(
            pool=pool,
            standards=standards,
            group_limits=group_limits,
            ca_p_range=ca_p_range,
            kcal_tolerance=req.kcal_tolerance,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"求解失败: {exc}")

    if master["status"] not in ("OPTIMAL", "FEASIBLE") or not master["items"]:
        raise HTTPException(status_code=422, detail="当前过敏/约束条件下无可行配方，请检查排除食材列表。")

    audit = master["audit_1000kcal"]
    if (not master["is_compliant"]) or (not audit["is_fully_compliant"]):
        raise HTTPException(
            status_code=503,
            detail={
                "error": "AUDIT_FAILED_BLOCKED",
                "message": "配方未通过 NRC 2006 独立营养审计，已触发 503 安全拦截，禁止直接对外返回。",
                "failed_checks": audit["failed"],
                "gaps": master["gaps"],
                "audit_summary": audit,
            },
        )

    batch_plan = plan_audited_batch(master, energy["der_kcal"], pool, standards,
                                    ca_p_range=ca_p_range, kcal_tolerance=req.kcal_tolerance)
    if not batch_plan["is_compliant"]:
        raise HTTPException(status_code=503, detail={
            "error": "BATCH_AUDIT_FAILED_BLOCKED",
            "attempts": batch_plan["attempts"],
        })
    actual_master_kcal = master["audit_1000kcal"]["actual_kcal_unrounded"]
    portions_per_day = energy["der_kcal"] / actual_master_kcal if actual_master_kcal > 0 else 0.0
    days_per_batch = (actual_master_kcal / energy["der_kcal"]) if energy["der_kcal"] > 0 else 0.0

    # 返回 1,000 kcal 完整母配方 + 每日喂食提示（避免单日小体重取整误差）
    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "standard": "NRC_2006_PER_1000KCAL",
        "life_stage": stage,
        "ca_p_target": list(ca_p_range),
        "data_snapshot": {
            "ingredients_file": ing_path.name,
            "ingredients_sha256": file_sha256_short(ing_path),
            "standards_file": std_path.name,
            "standards_sha256": file_sha256_short(std_path),
            "allergies_excluded": req.allergies,
        },
        "energy": energy,
        "standards_count": len(standards),
        "audited_batch_plan": batch_plan,
        "daily_feeding_tip": {
            "daily_der_kcal": energy["der_kcal"],
            "master_batch_kcal": actual_master_kcal,
            "portions_per_day": round(portions_per_day, 2),
            "days_per_batch": round(days_per_batch, 2),
            "tip": (
                f"本配方按每 1,000 kcal 标准设计（实得 {actual_master_kcal} kcal）。"
                f"您的狗狗每日需求约 {energy['der_kcal']} kcal，"
                f"建议整锅制作后分装，每日喂食约 {portions_per_day:.2f} 份（一锅约可吃 {days_per_batch:.1f} 天）。"
            ),
        },
        "master_1000kcal": {
            "status": master["status"],
            "is_compliant": master["is_compliant"],
            "items": master["items"],
            "gaps": master["gaps"],
            "audit": master["audit_1000kcal"],
        },
    }