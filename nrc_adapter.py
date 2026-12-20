import json
from pathlib import Path
import pandas as pd

SHEETS = {"ADULT":"成年维持与老年参考", "PUPPY_4_14W":"幼犬4至14周", "PUPPY_OVER_14W":"幼犬超过14周"}

def number(v):
    if pd.isna(v) or str(v).strip() in ("—", "", "-"):
        return None
    try:
        return float(v)
    except ValueError:
        return str(v).strip()

def read_nrc_rows(path, stage):
    if stage not in SHEETS:
        raise ValueError("必须明确生命阶段: " + ", ".join(SHEETS))
    mapping = {(r["stage"],r["name"]):r for r in json.loads(Path(__file__).with_name("nrc_mapping.json").read_text(encoding="utf-8"))}
    df = pd.read_excel(path, sheet_name=SHEETS[stage])
    result = []
    for _, row in df.iterrows():
        name = str(row["每 1000 kcal ME"]).strip()
        m = mapping[(stage,name)].copy()
        for field,col in [("mr","最低 MR"),("ai","适宜 AI"),("ra_min","推荐 RA"),("sul_max","上限 SUL")]:
            raw = number(row[col])
            # Verify the original source against the reviewed mapping snapshot; never silently change units.
            original = number(m["raw"][["mr","ai","ra_min","sul_max"].index(field)])
            if raw != original:
                raise ValueError("NRC原值变动，需重新审核: " + name)
        if str(row["单位"]).strip() != m["source_unit"]:
            raise ValueError("NRC单位变动: " + name)
        result.append(m)
    if len(result) != (42 if stage == "ADULT" else 43) or len({r["name"] for r in result}) != len(result):
        raise ValueError("NRC行数或重复字段异常")
    return result

def load_nrc_standards(path, stage, supported_keys):
    rows = read_nrc_rows(path, stage)
    active = [r for r in rows if any(r[k] is not None for k in ("ra_min","sul_max","ai"))]
    blockers = [r["name"] for r in active if r["mapping_status"] != "mapped" or r["special_review"] or r["nutrient_key"] not in supported_keys or (r["ai"] is not None and r["ra_min"] is None)]
    if blockers:
        raise ValueError("NRC字段/专项规则待核验: " + "、".join(blockers))
    return {r["nutrient_key"]:r for r in active}
