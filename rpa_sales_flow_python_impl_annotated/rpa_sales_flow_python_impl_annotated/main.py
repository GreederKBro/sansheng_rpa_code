# -*- coding: utf-8 -*-
"""
RPA销售流向追溯与政策匹配 Python实现

本脚本对应两个业务需求：
1. 婧雯需求：从【流向表】中识别需要计算补差的“计算起点”，向上游逐层追溯销售链路，
   最终匹配特殊商业/特殊医院政策，输出【补差价计算底表】。
2. 春智需求：从【SFE学接表】中读取医院/客户的学术接受度指数，匹配真实终端流向；
   如当月流向不足，则向前月份追溯补足，再向上游追溯到业务公司和一级商业，
   最终匹配【商业销售政策】，输出【数据底表】。

整体设计原则：
- RPA只负责系统登录、下载Excel、上传结果、发送通知等“操作层”工作。
- Python负责Excel读取、字段清洗、客户/产品/批号匹配、FIFO数量拆分、销售链路抻直、政策价格匹配等“计算层”工作。
- config.json负责维护字段名、业务公司名单、政策表字段映射和部分业务规则，尽量避免把客户现场字段写死在代码里。

业务关键词说明：
- 流向：一条“经销商 -> 客户”的销售记录。
- 抻直：把多段流向关系整理成“业务公司 -> 一级商业 -> 二级商业 -> 三级商业 -> 终端”的完整链路。
- FIFO：先进先出。当一笔终端数量需要由多笔上游数量共同覆盖时，优先占用销售日期更早的上游流向。
- 政策匹配：在抻直后的链路基础上，根据商业层级、终端、产品和销售日期匹配政策价格。
"""

from __future__ import annotations

import argparse
import json
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd


# =========================
# 1. 通用工具函数
# =========================

def load_config(config_path: str | Path = "config.json") -> Dict[str, Any]:
    """
    读取配置文件。

    业务作用：
    - 不同客户导出的Excel表头可能不完全一致，例如“经销商名称”也可能叫“客户名称/上游商业”。
    - 通过config.json维护字段映射，后续字段名变化时优先改配置，不直接改主逻辑代码。
    - 配置中还维护三生体系业务公司名单、终端类型关键词、FIFO追溯规则等。
    """
    path = Path(config_path)
    if not path.exists():
        # 允许从脚本同目录读取
        path = Path(__file__).resolve().parent / "config.json"
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def read_excel_auto(path: str | Path, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """
    读取Excel文件。

    业务作用：
    - RPA从系统下载的流向表、学接表、政策表最终都会落成本地Excel。
    - 这里统一封装读取逻辑，默认读取第一个Sheet；如后续系统导出的Sheet名称固定，也可以传入sheet_name。
    """
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"文件不存在：{path}")
    if sheet_name:
        return pd.read_excel(path, sheet_name=sheet_name)
    return pd.read_excel(path, sheet_name=0)


def normalize_text(value: Any) -> str:
    """
    标准化客户、产品、规格、批号等文本字段。

    业务作用：
    - Excel中经常存在前后空格、全角空格、换行符等问题。
    - 销售链路追溯高度依赖名称匹配：标准客户名称 == 上一级经销商名称。
    - 如果不先清洗，明明同一个客户也可能因为空格差异匹配失败。
    """
    if pd.isna(value):
        return ""
    s = str(value)
    s = s.replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    return s.strip()


def to_number(value: Any) -> float:
    """
    将数量、价格、金额等字段转为数字。

    业务作用：
    - 流向数量、学术接受度指数、补差单价、考核价等字段都要参与计算。
    - 系统导出的Excel可能包含逗号、单位文本，如“1,000”“30支”。
    - 这里会提取可识别的数字，无法识别时返回0，后续作为异常或空值处理。
    """
    if pd.isna(value) or value == "":
        return 0.0
    if isinstance(value, (int, float, np.number)):
        return float(value)
    s = str(value).replace(",", "").strip()
    # 处理类似 "30支"
    m = re.search(r"-?\d+(\.\d+)?", s)
    return float(m.group(0)) if m else 0.0


def to_date(value: Any) -> pd.Timestamp | pd.NaT:
    """
    将销售日期、政策执行日期、补差开始/结束日期转为pandas日期。

    业务作用：
    - 上游流向日期必须早于或等于下游流向日期。
    - 政策价格匹配也依赖“销售日期是否落在政策有效期间内”。
    - 日期无法识别时返回NaT，后续进入数据异常表。
    """
    if pd.isna(value) or value == "":
        return pd.NaT
    return pd.to_datetime(value, errors="coerce")


def month_to_int(value: Any, year_value: Any = None) -> Optional[int]:
    """
    将销售年月或“年度+月份”统一为yyyymm整数。

    业务作用：
    - 春智需求需要判断学接表的“月份”和流向表的“销售年月”是否一致。
    - 当学接当月数量不足时，还需要向前月份追溯，如202603 -> 202602 -> 202601。
    - 统一为整数后，跨月匹配和排序更稳定。
    """
    if pd.isna(value) or value == "":
        return None
    s = str(value).strip()
    nums = re.findall(r"\d+", s)
    if len(nums) >= 2:
        y = int(nums[0])
        m = int(nums[1])
        if y < 100:
            y += 2000
        return y * 100 + m
    if len(nums) == 1:
        n = nums[0]
        if len(n) >= 6:
            return int(n[:6])
        # 只有月份时，需要年度字段
        if year_value is not None and not pd.isna(year_value):
            y_nums = re.findall(r"\d+", str(year_value))
            if y_nums:
                y = int(y_nums[0])
                if y < 100:
                    y += 2000
                return y * 100 + int(n)
    return None


def previous_months(yyyymm: int, count: int) -> List[int]:
    """
    生成“当前月 + 向前追溯月份”列表。

    业务作用：
    - 春智需求中，如果3月学接数量为30，但3月流向只有20，则需要向2月、1月继续找剩余10支。
    - 返回顺序是当前月在前，随后逐月向前，便于实现“先当月、再前月”的匹配规则。
    """
    y, m = divmod(yyyymm, 100)
    result = []
    for _ in range(count + 1):
        result.append(y * 100 + m)
        m -= 1
        if m == 0:
            y -= 1
            m = 12
    return result


def first_existing_column(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    """
    从候选字段名中找出Excel实际存在的列。

    业务作用：
    - 预留给后续兼容不同系统导出字段名使用。
    - 当前主逻辑主要通过config.json做字段映射。
    """
    for c in candidates:
        if c in df.columns:
            return c
    return None


def write_excel(path: str | Path, sheets: Dict[str, pd.DataFrame]) -> None:
    """
    将多个结果表输出到一个Excel文件。

    业务作用：
    - 主结果表给业务使用。
    - 过程表/FIFO拆分表/异常表/运行日志给业务复核和IT排查。
    - 自动调整列宽、冻结首行，方便打开后直接查看。
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = sheet_name[:31]
            df.to_excel(writer, index=False, sheet_name=safe_name)
            ws = writer.book[safe_name]
            for col_cells in ws.columns:
                max_len = 10
                col_letter = col_cells[0].column_letter
                for cell in col_cells[:200]:
                    try:
                        max_len = max(max_len, len(str(cell.value or "")))
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max_len + 2, 36)
            ws.freeze_panes = "A2"


# =========================
# 2. 标准化处理
# =========================

def clean_flow(flow: pd.DataFrame, cfg: Dict[str, Any]) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    清洗流向表。

    输入：
    - flow：系统导出的原始流向表。
    - cfg["flow_columns"]：流向表字段映射，例如销售日期、经销商名称、标准客户名称、产品、规格、批号、数量。

    输出：
    - valid：可参与后续追溯和政策匹配的有效流向。
    - err：基础字段异常或负数流向，输出到“数据异常表”。

    业务处理逻辑：
    1. 给每条流向生成_flow_row_id，后续所有过程表都用它回溯原始行。
    2. 标准化卖方、买方、产品、规格、批号、销售日期、数量。
    3. 负数数量通常代表退货/冲减/红冲，本版本默认不进入正向FIFO数量池，而是单独输出异常/复核。
    4. 日期、客户、产品、规格、数量等关键字段缺失时，不参与自动计算。
    """
    c = cfg["flow_columns"]
    df = flow.copy()
    df["_flow_row_id"] = np.arange(1, len(df) + 1)

    # 流向表参与链路追溯的最小必备字段：
    # 销售日期用于判断上下游时间先后；卖方/买方用于追溯关系；产品/规格/批号/数量用于确认同一批货和数量覆盖。
    required = [
        c["sale_date"], c["seller_name"], c["buyer_name"],
        c["product_name"], c["spec_name"], c["batch_no"], c["qty"]
    ]
    missing = [x for x in required if x not in df.columns]
    if missing:
        raise ValueError(f"流向表缺少必要字段：{missing}，请修改config.json中的flow_columns")

    # 生成内部标准化字段，后续所有匹配都使用这些下划线字段，避免原始Excel中的空格/格式问题影响匹配。
    df["_seller_norm"] = df[c["seller_name"]].map(normalize_text)
    df["_buyer_norm"] = df[c["buyer_name"]].map(normalize_text)
    df["_product_norm"] = df[c["product_name"]].map(normalize_text)
    df["_spec_norm"] = df[c["spec_name"]].map(normalize_text)
    df["_batch_norm"] = df[c["batch_no"]].map(normalize_text)
    df["_sale_date"] = df[c["sale_date"]].map(to_date)
    df["_qty"] = df[c["qty"]].map(to_number)

    if c.get("sale_month") in df.columns:
        df["_sale_month"] = df[c["sale_month"]].map(month_to_int)
    else:
        df["_sale_month"] = df["_sale_date"].dt.year * 100 + df["_sale_date"].dt.month

    df["_negative_flag"] = df["_qty"] < 0
    df["_valid_flag"] = True
    df["_error_reason"] = ""

    # 基础质量校验：这些字段缺失会导致链路追溯或政策匹配失真，因此进入异常表，不进入主计算。
    rules = [
        (df["_sale_date"].isna(), "销售日期为空或格式错误"),
        (df["_seller_norm"].eq(""), "经销商名称为空"),
        (df["_buyer_norm"].eq(""), "标准客户名称为空"),
        (df["_product_norm"].eq(""), "产品为空"),
        (df["_spec_norm"].eq(""), "规格为空"),
        (df["_qty"].eq(0), "数量为0或无法识别"),
    ]
    for mask, reason in rules:
        df.loc[mask, "_valid_flag"] = False
        df.loc[mask, "_error_reason"] = df.loc[mask, "_error_reason"].astype(str) + reason + ";"

    err = df[~df["_valid_flag"] | df["_negative_flag"]].copy()
    valid = df[df["_valid_flag"] & ~df["_negative_flag"]].copy()
    return valid, err


def clean_sfe(sfe: pd.DataFrame, cfg: Dict[str, Any]) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    清洗SFE学接表。

    输入：
    - sfe：SFE系统导出的学术接受度明细。
    - cfg["sfe_columns"]：学接表字段映射，例如客户名称、年度、月份、产品、规格、学术接受度指数。

    输出：
    - valid：可参与“学接 -> 终端流向”匹配的数据。
    - err：客户、产品、规格、月份、数量等字段异常的数据。

    业务处理逻辑：
    1. 学接表是春智需求的起点。
    2. 一行学接代表某客户、某产品规格、某月份的申报数量。
    3. 后续会用“客户 + 产品 + 规格 + 月份”去流向表匹配真实销售。
    """
    c = cfg["sfe_columns"]
    df = sfe.copy()
    df["_sfe_row_id"] = np.arange(1, len(df) + 1)

    # 学接表参与匹配的最小必备字段：客户、产品、规格、数量、月份。
    required = [c["customer_name"], c["product_name"], c["spec_name"], c["qty"], c["month"]]
    missing = [x for x in required if x not in df.columns]
    if missing:
        raise ValueError(f"学接表缺少必要字段：{missing}，请修改config.json中的sfe_columns")

    df["_customer_norm"] = df[c["customer_name"]].map(normalize_text)
    df["_product_norm"] = df[c["product_name"]].map(normalize_text)
    df["_spec_norm"] = df[c["spec_name"]].map(normalize_text)
    df["_qty"] = df[c["qty"]].map(to_number)
    year_col = c.get("year") if c.get("year") in df.columns else None
    df["_month"] = [month_to_int(row[c["month"]], row[year_col] if year_col else None) for _, row in df.iterrows()]

    df["_valid_flag"] = True
    df["_error_reason"] = ""
    rules = [
        (df["_customer_norm"].eq(""), "客户名称为空"),
        (df["_product_norm"].eq(""), "产品为空"),
        (df["_spec_norm"].eq(""), "规格为空"),
        (df["_qty"].le(0), "学术接受度指数为空或小于等于0"),
        (df["_month"].isna(), "月份为空或无法识别"),
    ]
    for mask, reason in rules:
        df.loc[mask, "_valid_flag"] = False
        df.loc[mask, "_error_reason"] = df.loc[mask, "_error_reason"].astype(str) + reason + ";"

    return df[df["_valid_flag"]].copy(), df[~df["_valid_flag"]].copy()


def identify_terminal_type(name: str, cfg: Dict[str, Any]) -> str:
    """
    根据终端名称关键词判断终端类型。

    业务作用：
    - 婧雯需求中，终端是医院时需要匹配特殊医院政策。
    - 终端不是医院时，通常匹配特殊商业/特殊药房政策。
    - 当前按关键词粗分，正式上线时建议结合系统中的机构类型字段或客户主数据。
    """
    n = normalize_text(name)
    kw = cfg.get("terminal_type_keywords", {})
    for word in kw.get("hospital", []):
        if word in n:
            return "医院"
    for word in kw.get("pharmacy", []):
        if word in n:
            return "药房"
    for word in kw.get("commercial", []):
        if word in n:
            return "商业"
    return "其他终端"


# =========================
# 3. FIFO数量池与流向追溯
# =========================

@dataclass
class FlowInventory:
    """
    流向数量池。

    业务作用：
    - 一笔上游流向数量不能被无限重复使用。
    - 当下游多笔销售都追溯到同一笔上游流向时，需要记录这笔上游还剩多少可用数量。
    - FIFO拆分时，每占用一次上游数量，就从available_qty中扣减。
    """
    flow_df: pd.DataFrame
    available_qty: Dict[int, float] = field(default_factory=dict)

    def __post_init__(self):
        # 初始化每笔流向的可用数量。只有正向销量进入数量池，负数流向已在clean_flow中进入异常/复核表。
        self.available_qty = {
            int(row["_flow_row_id"]): float(row["_qty"])
            for _, row in self.flow_df.iterrows()
            if float(row["_qty"]) > 0
        }

    def get_available(self, flow_row_id: int) -> float:
        return self.available_qty.get(int(flow_row_id), 0.0)

    def use(self, flow_row_id: int, qty: float) -> float:
        # 占用指定流向的可用数量，实际占用量不能超过剩余可用数量。
        rid = int(flow_row_id)
        available = self.get_available(rid)
        used = min(available, qty)
        self.available_qty[rid] = available - used
        return used


@dataclass
class TraceResult:
    """
    单笔流向追溯结果。

    chain_rows：完整链路过程，例如终端流向、上一级商业流向、再上一级商业流向。
    fifo_rows：数量拆分过程，记录每一层占用了哪几笔上游数量。
    status：完整/不完整。
    reason：链路不完整或数量不足时的原因。
    """
    chain_rows: List[Dict[str, Any]]
    fifo_rows: List[Dict[str, Any]]
    status: str
    reason: str = ""


def is_business_company(name: str, cfg: Dict[str, Any]) -> bool:
    """
    判断当前卖方是否已经是三生体系业务公司。

    业务作用：
    - 流向追溯的终止条件。
    - 当追溯到沈阳三生、辽宁三生、赛保尔、天台山、三生国健等业务公司时，认为链路已经追到源头。
    """
    n = normalize_text(name)
    return any(normalize_text(x) in n or n in normalize_text(x) for x in cfg.get("business_companies", []))


def find_upstream_candidates(
    flow_df: pd.DataFrame,
    current_seller_norm: str,
    product_norm: str,
    spec_norm: str,
    batch_norm: str,
    current_sale_date: pd.Timestamp,
    cfg: Dict[str, Any],
) -> Tuple[pd.DataFrame, str]:
    """
    查找当前经销商的上游供货记录。

    输入业务含义：
    - current_seller_norm：当前层级的卖方，也就是下一步要向上追溯的“买方”。
      例如当前流向是 A商业 -> 医院，则下一步要找“谁卖给了A商业”。
    - product_norm/spec_norm/batch_norm：确保追溯的是同一个产品、同一个规格、同一个批号。
    - current_sale_date：上游销售日期不能晚于当前层级销售日期。

    处理规则：
    1. 先按“标准客户名称 = 当前经销商名称”找上游。
    2. 同时要求产品、规格一致，销售日期早于或等于当前销售日期。
    3. 批号一致优先；如果批号不一致，默认只作为人工复核候选，不建议自动认定为正式匹配。
    """
    base = flow_df[
        (flow_df["_buyer_norm"] == current_seller_norm) &
        (flow_df["_product_norm"] == product_norm) &
        (flow_df["_spec_norm"] == spec_norm) &
        (flow_df["_sale_date"] <= current_sale_date)
    ].copy()

    if base.empty:
        return base, "未找到同产品规格且时间早于当前层级的上游流向"

    exact = base[base["_batch_norm"] == batch_norm].copy()
    if not exact.empty:
        return exact.sort_values(["_sale_date", "_flow_row_id"]), "批号一致"

    if cfg.get("matching_rules", {}).get("allow_cross_batch_as_review_only", True):
        base["_review_only"] = True
        return base.sort_values(["_sale_date", "_flow_row_id"]), "批号不一致，仅供人工复核"

    return pd.DataFrame(), "未找到同批号上游流向"


def fifo_allocate(
    candidates: pd.DataFrame,
    required_qty: float,
    inventory: FlowInventory,
    source_key: str,
    level: int,
    match_note: str,
) -> Tuple[List[Dict[str, Any]], float]:
    """
    FIFO数量拆分：按销售日期从早到晚占用候选上游数量。

    输入：
    - candidates：可用于覆盖当前需求数量的上游流向候选记录。
    - required_qty：当前下游需要向上游追溯的数量。
    - inventory：全局数量池，用于控制每笔上游流向不能被重复超量占用。
    - source_key：来源标识，用于把过程表和主表关联起来。
    - level：当前追溯层级。
    - match_note：批号一致/批号不一致复核等匹配说明。

    输出：
    - result：每一笔上游流向的占用明细。
    - remaining：所有候选占用后仍未被覆盖的剩余数量。

    业务示例：
    - 下游销售100支，上游候选为40支、30支、50支。
    - FIFO后输出三条占用：40、30、30，最后一笔上游还剩20支。 
    """
    result = []
    remaining = float(required_qty)

    for _, row in candidates.iterrows():
        if remaining <= 0:
            break
        rid = int(row["_flow_row_id"])
        available = inventory.get_available(rid)
        if available <= 0:
            continue
        used = inventory.use(rid, remaining)
        if used <= 0:
            continue
        remaining -= used
        result.append({
            "来源标识": source_key,
            "追溯层级": level,
            "上游流向行号": rid,
            "上游销售日期": row["_sale_date"],
            "上游经销商": row.get("经销商名称", ""),
            "上游客户": row.get("标准客户名称", ""),
            "上游批号": row.get("标准批号", ""),
            "上游原始数量": row["_qty"],
            "本次占用数量": used,
            "占用后剩余需求": max(remaining, 0),
            "上游剩余可用数量": inventory.get_available(rid),
            "是否FIFO拆分": "是" if len(candidates) > 1 or used < row["_qty"] else "否",
            "匹配说明": match_note,
        })

    return result, remaining


def trace_upstream_chain(
    start_row: pd.Series,
    required_qty: float,
    flow_df: pd.DataFrame,
    inventory: FlowInventory,
    cfg: Dict[str, Any],
    source_key: str,
) -> TraceResult:
    """
    从一条终端/起点流向开始，逐层向上游追溯到业务公司。

    输入：
    - start_row：当前要追溯的流向。婧雯需求中是“计算起点流向”；春智需求中是“匹配到的终端流向”。
    - required_qty：本次需要追溯的数量，可能是原始流向数量，也可能是学接匹配后拆分出来的部分数量。
    - flow_df：完整流向表，用于逐层查找上游。
    - inventory：数量池，保证上游数量按FIFO扣减。

    处理过程：
    1. 先把起点流向放入chain_rows，作为链路第0层。
    2. 判断当前卖方是否是业务公司；如果是，说明已经追到源头。
    3. 如果不是业务公司，则查找“谁卖给了当前卖方”。
    4. 找到候选上游后，使用FIFO扣减数量。
    5. 将上游流向加入链路，并继续向上追溯。
    6. 如果找不到上游、数量不足、超过最大层级，则标记为链路不完整。
    """
    fc = cfg["flow_columns"]
    max_depth = int(cfg.get("matching_rules", {}).get("max_trace_depth", 8))

    chain = []
    fifo_all = []
    current_row = start_row
    current_required_qty = float(required_qty)

    # 起点行本身先入链路
    chain.append({
        "来源标识": source_key,
        "追溯层级": 0,
        "流向行号": int(current_row["_flow_row_id"]),
        "卖方/经销商": current_row[fc["seller_name"]],
        "买方/客户": current_row[fc["buyer_name"]],
        "销售日期": current_row["_sale_date"],
        "产品": current_row[fc["product_name"]],
        "规格": current_row[fc["spec_name"]],
        "批号": current_row[fc["batch_no"]],
        "数量": current_required_qty,
        "层级说明": "起点流向/终端流向",
    })

    for level in range(1, max_depth + 1):
        seller_name = current_row[fc["seller_name"]]
        seller_norm = current_row["_seller_norm"]
        if is_business_company(seller_name, cfg):
            return TraceResult(chain, fifo_all, "完整", "已追溯到业务公司")

        candidates, note = find_upstream_candidates(
            flow_df=flow_df,
            current_seller_norm=seller_norm,
            product_norm=current_row["_product_norm"],
            spec_norm=current_row["_spec_norm"],
            batch_norm=current_row["_batch_norm"],
            current_sale_date=current_row["_sale_date"],
            cfg=cfg,
        )

        if candidates.empty:
            return TraceResult(chain, fifo_all, "不完整", note)

        fifo_rows, remaining = fifo_allocate(candidates, current_required_qty, inventory, source_key, level, note)
        fifo_all.extend(fifo_rows)

        if not fifo_rows:
            return TraceResult(chain, fifo_all, "不完整", "候选上游流向存在，但可用数量不足或已被占用")

            # 追溯主链路取FIFO第一笔作为主链路展示；
        # 如果当前层级由多笔上游共同覆盖，所有拆分关系都会完整保留在FIFO拆分明细表中。
        first_rid = fifo_rows[0]["上游流向行号"]
        upstream_row = flow_df[flow_df["_flow_row_id"] == first_rid].iloc[0]
        chain.append({
            "来源标识": source_key,
            "追溯层级": level,
            "流向行号": int(upstream_row["_flow_row_id"]),
            "卖方/经销商": upstream_row[fc["seller_name"]],
            "买方/客户": upstream_row[fc["buyer_name"]],
            "销售日期": upstream_row["_sale_date"],
            "产品": upstream_row[fc["product_name"]],
            "规格": upstream_row[fc["spec_name"]],
            "批号": upstream_row[fc["batch_no"]],
            "数量": sum(x["本次占用数量"] for x in fifo_rows),
            "层级说明": note,
        })

        if remaining > 0:
            return TraceResult(chain, fifo_all, "不完整", f"上游累计数量不足，剩余{remaining}")

        current_row = upstream_row
        current_required_qty = sum(x["本次占用数量"] for x in fifo_rows)

    return TraceResult(chain, fifo_all, "不完整", f"超过最大追溯层级{max_depth}")


def flatten_chain(chain_rows: List[Dict[str, Any]], terminal_name: str, qty: float, cfg: Dict[str, Any]) -> Dict[str, Any]:
    """
    将多层销售链路压平成主结果表需要的字段。

    输入：
    - chain_rows：trace_upstream_chain输出的多层流向过程。
    - terminal_name：终端客户名称。
    - qty：本次计算数量。

    输出：
    - 一行结构化结果：业务公司、一级商业、二级商业、三级商业、四级商业、终端、产品、规格、批号、数量、销售日期。

    业务说明：
    - 原始流向表是“一段一段”的关系，例如A->B、B->C、C->医院。
    - 业务需要的是“一行完整链路”，即业务公司->一级商业->二级商业->三级商业->终端。
    - 这个函数负责把过程链路整理成便于政策匹配和业务查看的扁平结构。
    """
    # chain_rows中level=0是终端/计算起点销售；level越大越靠上游，最后一层卖方通常为业务公司。
    ordered = sorted(chain_rows, key=lambda x: x["追溯层级"], reverse=True)
    sellers = [r["卖方/经销商"] for r in ordered]
    buyers = [r["买方/客户"] for r in ordered]

    business_company = sellers[0] if sellers else ""
    commercial_chain = []
    # 从业务公司卖出的买方开始算一级商业；后续买方依次作为二级、三级、四级商业。
    if buyers:
        commercial_chain = buyers[:-1]  # 最后通常是终端，可不纳入商业层级

    first = commercial_chain[0] if len(commercial_chain) > 0 else ""
    second = commercial_chain[1] if len(commercial_chain) > 1 else ""
    third = commercial_chain[2] if len(commercial_chain) > 2 else ""
    fourth = commercial_chain[3] if len(commercial_chain) > 3 else ""
    first_row = chain_rows[0] if chain_rows else {}

    return {
        "来源标识": first_row.get("来源标识", ""),
        "业务公司": business_company,
        "一级商业": first,
        "二级商业": second,
        "三级商业": third,
        "四级商业": fourth,
        "终端客户": terminal_name,
        "终端类型": identify_terminal_type(terminal_name, cfg),
        "产品": first_row.get("产品", ""),
        "规格": first_row.get("规格", ""),
        "批号": first_row.get("批号", ""),
        "数量": qty,
        "销售日期": first_row.get("销售日期", pd.NaT),
    }


# =========================
# 4. 婧雯：特殊政策匹配
# =========================

def identify_jingwen_start_rows(flow_df: pd.DataFrame, start_df: pd.DataFrame, cfg: Dict[str, Any]) -> pd.DataFrame:
    """
    识别婧雯需求中的“计算起点流向”。

    输入：
    - flow_df：清洗后的流向表。
    - start_df：线下维护的计算起点表，通常包含“客户”和“是否起点”。

    处理逻辑：
    - 用流向表的“标准客户名称”匹配计算起点表的“客户”。
    - 只有计算起点表中标记为Y/是/1/TRUE的客户，才作为补差计算起点。

    输出：
    - 需要进入“向上游追溯 + 特殊政策匹配”的流向明细。
    """
    sc = cfg["start_columns"]
    if sc["customer_name"] not in start_df.columns or sc["is_start"] not in start_df.columns:
        raise ValueError(f"计算起点表缺少字段：{sc}")

    s = start_df.copy()
    s["_customer_norm"] = s[sc["customer_name"]].map(normalize_text)
    s["_is_start_norm"] = s[sc["is_start"]].astype(str).str.upper().str.strip()
    start_set = set(s.loc[s["_is_start_norm"].isin(["Y", "YES", "是", "1", "TRUE"]), "_customer_norm"])

    result = flow_df[flow_df["_buyer_norm"].isin(start_set)].copy()
    result["是否计算起点"] = "Y"
    return result


def prepare_special_policy(policy_df: pd.DataFrame, cfg: Dict[str, Any]) -> pd.DataFrame:
    """
    标准化特殊政策表。

    业务作用：
    - 婧雯需求会根据抻直后的销售链路匹配特殊商业/特殊医院/特殊药房政策。
    - 这里把政策中的业务公司、一级/二级/三级商业、终端、产品、开始/结束日期、补差单价统一清洗。
    - 如果政策表缺少某些字段，先补空列，避免程序中断；但最终会在政策未匹配表中体现失败原因。
    """
    pc = cfg["special_policy_columns"]
    df = policy_df.copy()
    for key, col in pc.items():
        if col not in df.columns:
            df[col] = ""

    for key in ["business_company", "first_dealer", "second_dealer", "third_dealer", "terminal_name", "product_id", "product_name"]:
        df[f"_{key}_norm"] = df[pc[key]].map(normalize_text)
    df["_start_date"] = df[pc["start_date"]].map(to_date)
    df["_end_date"] = df[pc["end_date"]].map(to_date)
    df["_price"] = df[pc["price"]].map(to_number)
    return df


def match_special_policy(row: Dict[str, Any], policy_df: pd.DataFrame, cfg: Dict[str, Any]) -> Tuple[Dict[str, Any], str]:
    """
    婧雯需求：根据抻直后的链路匹配特殊政策并计算补差金额。

    输入：
    - row：一条已经抻直的销售链路，包含一级商业、二级商业、三级商业、终端、产品、销售日期、数量。
    - policy_df：清洗后的特殊政策表。

    匹配规则：
    1. 一级商业、二级商业、三级商业必须严格一致。
    2. 产品必须一致。
    3. 销售日期必须落在补差开始日期和补差结束日期之间。
    4. 如果终端类型是医院，则额外要求医院/终端名称一致。
    5. 多条政策同时满足时，默认取补差开始日期最新的一条。

    输出：
    - 匹配成功：返回政策流程单号、政策类型、补差单价、补差数量、补差金额等。
    - 匹配失败：返回空字典和失败原因，最终写入“政策未匹配明细表”。
    """
    pc = cfg["special_policy_columns"]
    sale_date = row.get("销售日期")
    product_norm = normalize_text(row.get("产品"))

    candidates = policy_df[
        (policy_df["_first_dealer_norm"] == normalize_text(row.get("一级商业"))) &
        (policy_df["_second_dealer_norm"] == normalize_text(row.get("二级商业"))) &
        (policy_df["_third_dealer_norm"] == normalize_text(row.get("三级商业"))) &
        (policy_df["_product_name_norm"] == product_norm) &
        (policy_df["_start_date"] <= sale_date) &
        (policy_df["_end_date"] >= sale_date)
    ].copy()

    # 医院政策需要精确到医院；商业/药房政策通常按商业链路+产品+期间匹配，不强制终端名称。
    if row.get("终端类型") == "医院":
        candidates = candidates[candidates["_terminal_name_norm"] == normalize_text(row.get("终端客户"))]

    if candidates.empty:
        return {}, "未匹配到特殊政策：一级/二级/三级/终端/产品/期间不满足"

    # 多条政策都命中时，取补差开始日期最新的一条，避免旧政策覆盖新政策。
    candidates = candidates.sort_values(["_start_date", "_end_date"], ascending=[False, False])
    p = candidates.iloc[0]
    price = float(p["_price"])
    qty = float(row.get("数量", 0))
    return {
        "政策流程单号": p.get(pc["policy_no"], ""),
        "政策类型": p.get(pc["policy_type"], row.get("终端类型", "")),
        "补差开始日期": p.get(pc["start_date"], ""),
        "补差结束日期": p.get(pc["end_date"], ""),
        "补差单价": price,
        "补差数量": qty,
        "补差金额": price * qty,
        "政策匹配状态": "成功",
        "政策匹配说明": "匹配成功",
    }, "匹配成功"


def run_jingwen(flow_path: str, start_path: str, policy_path: str, output_path: str, cfg: Dict[str, Any]) -> None:
    """
    婧雯需求主流程：生成补差价计算底表。

    输入文件：
    - flow_path：流向表。
    - start_path：计算起点表。
    - policy_path：特殊商业/特殊医院/特殊药房政策备案表。

    输出文件：
    - output_path：包含补差价计算底表、流向抻直过程表、FIFO拆分明细表、异常表和运行日志的Excel。

    业务处理步骤：
    1. 读取三类输入表。
    2. 清洗流向表，剔除基础字段异常和负数流向。
    3. 根据计算起点表识别需要计算补差的终端流向。
    4. 从每条计算起点流向向上游追溯，形成完整销售链路。
    5. 对一对多或数量不足场景执行FIFO拆分并保留过程。
    6. 根据抻直后的一级/二级/三级/终端/产品/日期匹配特殊政策。
    7. 计算补差金额并输出结果Excel。
    """
    flow_raw = read_excel_auto(flow_path)
    start_raw = read_excel_auto(start_path)
    policy_raw = read_excel_auto(policy_path)

    flow_df, flow_errors = clean_flow(flow_raw, cfg)
    start_rows = identify_jingwen_start_rows(flow_df, start_raw, cfg)
    policy_df = prepare_special_policy(policy_raw, cfg)
    inventory = FlowInventory(flow_df)

    flat_rows, chain_rows, fifo_rows, chain_errors, policy_miss = [], [], [], [], []

    fc = cfg["flow_columns"]
    for _, start_row in start_rows.sort_values(["_sale_date", "_flow_row_id"]).iterrows():
        source_key = f"JW-{int(start_row['_flow_row_id'])}"
        qty = float(start_row["_qty"])
        trace = trace_upstream_chain(start_row, qty, flow_df, inventory, cfg, source_key)
        chain_rows.extend(trace.chain_rows)
        fifo_rows.extend(trace.fifo_rows)

        flat = flatten_chain(trace.chain_rows, start_row[fc["buyer_name"]], qty, cfg)
        flat["原始流向行号"] = int(start_row["_flow_row_id"])
        flat["链路状态"] = trace.status
        flat["链路异常原因"] = trace.reason
        flat["是否FIFO拆分"] = "是" if len(trace.fifo_rows) > 1 else "否"

        if trace.status != "完整":
            chain_errors.append(flat.copy())

        policy_info, msg = match_special_policy(flat, policy_df, cfg)
        if policy_info:
            flat.update(policy_info)
        else:
            flat.update({
                "政策流程单号": "",
                "政策类型": "",
                "补差开始日期": "",
                "补差结束日期": "",
                "补差单价": np.nan,
                "补差数量": qty,
                "补差金额": np.nan,
                "政策匹配状态": "失败",
                "政策匹配说明": msg,
            })
            policy_miss.append(flat.copy())

        flat_rows.append(flat)

    log = pd.DataFrame([
        {"指标": "原始流向行数", "值": len(flow_raw)},
        {"指标": "有效流向行数", "值": len(flow_df)},
        {"指标": "计算起点行数", "值": len(start_rows)},
        {"指标": "输出主表行数", "值": len(flat_rows)},
        {"指标": "链路异常行数", "值": len(chain_errors)},
        {"指标": "政策未匹配行数", "值": len(policy_miss)},
    ])

    write_excel(output_path, {
        "补差价计算底表": pd.DataFrame(flat_rows),
        "流向抻直过程表": pd.DataFrame(chain_rows),
        "FIFO拆分明细表": pd.DataFrame(fifo_rows),
        "政策未匹配明细表": pd.DataFrame(policy_miss),
        "链路异常表": pd.DataFrame(chain_errors),
        "数据异常表": flow_errors,
        "运行日志": log,
    })


# =========================
# 5. 春智：学接匹配与商业政策
# =========================

def match_sfe_to_terminal_flow(
    sfe_row: pd.Series,
    flow_df: pd.DataFrame,
    inventory: FlowInventory,
    cfg: Dict[str, Any],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], float]:
    """
    春智需求：一行学接数据匹配真实终端流向。

    输入：
    - sfe_row：一条学接申报记录，包含客户、产品、规格、月份、学术接受度指数。
    - flow_df：清洗后的流向表。
    - inventory：终端流向数量池，控制同一笔终端流向不能被多条学接记录重复占用。

    处理规则：
    1. 用“客户名称 + 产品 + 规格 + 月份”优先匹配当月流向。
    2. 如果当月流向数量不足，则向前月份追溯补足。
    3. 候选流向排序：离学接月份最近优先；同月内按销售日期从早到晚。
    4. 使用FIFO扣减数量，输出每一笔流向实际被占用的数量。

    输出：
    - flow_match_rows：学接与终端流向的匹配明细。
    - cross_month_rows：跨月匹配明细。
    - remaining：追溯后仍未被真实流向覆盖的剩余数量。
    """
    lookback = int(cfg.get("matching_rules", {}).get("chunzhi_lookback_months", 12))
    months = previous_months(int(sfe_row["_month"]), lookback)
    target_qty = float(sfe_row["_qty"])
    source_key = f"CZ-{int(sfe_row['_sfe_row_id'])}"

    candidates = flow_df[
        (flow_df["_buyer_norm"] == sfe_row["_customer_norm"]) &
        (flow_df["_product_norm"] == sfe_row["_product_norm"]) &
        (flow_df["_spec_norm"] == sfe_row["_spec_norm"]) &
        (flow_df["_sale_month"].isin(months))
    ].copy()

    if candidates.empty:
        return [], [], target_qty

    # 春智需求的跨月规则：先用学接当月流向，不足再向前月追溯；同月内按销售日期从早到晚FIFO占用。
    month_rank = {m: i for i, m in enumerate(months)}
    candidates["_month_rank"] = candidates["_sale_month"].map(month_rank)
    candidates = candidates.sort_values(["_month_rank", "_sale_date", "_flow_row_id"])

    match_rows, remaining = fifo_allocate(candidates, target_qty, inventory, source_key, 0, "学接匹配终端流向")
    flow_match_rows = []
    cross_month_rows = []

    for r in match_rows:
        flow_rid = r["上游流向行号"]
        flow_row = flow_df[flow_df["_flow_row_id"] == flow_rid].iloc[0]
        is_cross = int(flow_row["_sale_month"]) != int(sfe_row["_month"])
        item = {
            "来源标识": source_key,
            "学接行号": int(sfe_row["_sfe_row_id"]),
            "流向行号": flow_rid,
            "学接月份": int(sfe_row["_month"]),
            "实际流向月份": int(flow_row["_sale_month"]),
            "实际销售日期": flow_row["_sale_date"],
            "客户名称": sfe_row.get(cfg["sfe_columns"]["customer_name"], ""),
            "产品": sfe_row.get(cfg["sfe_columns"]["product_name"], ""),
            "规格": sfe_row.get(cfg["sfe_columns"]["spec_name"], ""),
            "学接数量": target_qty,
            "本次匹配数量": r["本次占用数量"],
            "批号": flow_row.get(cfg["flow_columns"]["batch_no"], ""),
            "是否跨月": "是" if is_cross else "否",
            "匹配说明": "当月匹配" if not is_cross else "当月不足，向前月份追溯补足",
        }
        flow_match_rows.append(item)
        if is_cross:
            cross_month_rows.append(item.copy())

    return flow_match_rows, cross_month_rows, remaining


def prepare_commercial_policy(policy_df: pd.DataFrame, cfg: Dict[str, Any]) -> pd.DataFrame:
    """
    标准化商业销售政策表。

    业务作用：
    - 春智需求最终需要确定一级商业考核价。

    - 商业销售政策通常按“业务公司 + 一级商业 + 产品 + 执行日期”维护价格。

    - 这里先把一级商业、产品、业务公司、执行日期、考核价等字段清洗成可匹配格式。

    """
    pc = cfg["commercial_policy_columns"]
    df = policy_df.copy()
    for key, col in pc.items():
        if col not in df.columns:
            df[col] = ""
    for key in ["business_company", "dealer_name", "product_id", "product_name"]:
        df[f"_{key}_norm"] = df[pc[key]].map(normalize_text)
    df["_effective_date"] = df[pc["effective_date"]].map(to_date)
    df["_assessment_price"] = df[pc["assessment_price"]].map(to_number)
    return df


def match_commercial_policy(row: Dict[str, Any], policy_df: pd.DataFrame, cfg: Dict[str, Any]) -> Tuple[Dict[str, Any], str]:
    """
    春智需求：匹配商业销售政策，确定一级商业考核价。

    输入：
    - row：一条学接-流向-商业链路结果，包含业务公司、一级商业、产品、实际销售日期。
    - policy_df：清洗后的商业销售政策表。

    匹配规则：
    1. 一级商业一致。
    2. 产品一致。
    3. 政策执行日期 <= 实际销售日期。
    4. 如果业务公司字段可用，则优先按业务公司进一步精确匹配。
    5. 多条政策满足时，取销售日前最新执行日期对应的政策。

    业务示例：
    - 销售日期为2026-02-18，政策有2026-01-01和2026-03-01两版，则取2026-01-01版本。
    - 销售日期为2026-03-15，则取2026-03-01版本。
    """
    pc = cfg["commercial_policy_columns"]
    sale_date = row.get("实际销售日期") or row.get("销售日期")
    if pd.isna(sale_date):
        return {}, "销售日期为空，无法匹配商业政策"

    candidates = policy_df[
        (policy_df["_dealer_name_norm"] == normalize_text(row.get("一级商业"))) &
        (policy_df["_product_name_norm"] == normalize_text(row.get("产品"))) &
        (policy_df["_effective_date"] <= sale_date)
    ].copy()

    # 如果商业政策中维护了业务公司，则优先用业务公司缩小范围；如果政策未维护业务公司，则只按一级商业+产品+日期匹配。
    if "_business_company_norm" in candidates.columns:
        bc = normalize_text(row.get("业务公司"))
        if bc:
            precise = candidates[candidates["_business_company_norm"] == bc]
            if not precise.empty:
                candidates = precise

    if candidates.empty:
        return {}, "未匹配到商业政策：一级商业/产品/执行日期不满足"

    candidates = candidates.sort_values("_effective_date", ascending=False)
    p = candidates.iloc[0]
    return {
        "商业销售政策流程单号": p.get(pc["policy_no"], ""),
        "一级商业考核价": p.get(pc["assessment_price"], ""),
        "中标价": p.get(pc["bid_price"], ""),
        "供货单价": p.get(pc["supply_price"], ""),
        "政策执行日期": p.get(pc["effective_date"], ""),
        "审批状态": p.get(pc["approval_status"], ""),
        "执行状态": p.get(pc["execution_status"], ""),
        "政策匹配状态": "成功",
        "政策匹配说明": "取销售日前最新有效政策",
    }, "匹配成功"


def run_chunzhi(sfe_path: str, flow_path: str, commercial_policy_path: str, output_path: str, cfg: Dict[str, Any]) -> None:
    """
    春智需求主流程：生成数据底表/一级商业考核价匹配结果。

    输入文件：
    - sfe_path：SFE学接表。
    - flow_path：累计YTD流向表。
    - commercial_policy_path：商业销售政策表。

    输出文件：
    - output_path：包含春智数据底表、学接流向匹配明细、跨月匹配明细、流向抻直过程、政策未匹配表等Sheet的Excel。

    业务处理步骤：
    1. 读取学接表、流向表、商业销售政策表。
    2. 清洗学接表和流向表。
    3. 对每条学接记录，按客户/产品/规格/月份匹配终端流向。
    4. 当月流向不足时向前月份追溯补足，并保留跨月匹配明细。
    5. 对匹配到的每条终端流向，根据批号和销售日期向上游追溯到业务公司。
    6. 整理成业务公司、一级商业、二级商业、三级商业、终端的完整链路。
    7. 根据一级商业、产品和实际销售日期匹配商业销售政策，取得考核价。
    8. 输出主表、过程表、异常表和运行日志。
    """
    sfe_raw = read_excel_auto(sfe_path)
    flow_raw = read_excel_auto(flow_path)
    policy_raw = read_excel_auto(commercial_policy_path)

    sfe_df, sfe_errors = clean_sfe(sfe_raw, cfg)
    flow_df, flow_errors = clean_flow(flow_raw, cfg)
    policy_df = prepare_commercial_policy(policy_raw, cfg)

    # 春智使用两个数量池：
    # 1. terminal_inventory：控制学接记录占用终端流向，避免多个学接重复使用同一笔终端销售。
    # 2. upstream_inventory：控制向上游追溯时占用商业间流向，避免同一笔上游流向被重复超量使用。
    # 两个环节业务含义不同，因此分开维护。
    terminal_inventory = FlowInventory(flow_df)
    upstream_inventory = FlowInventory(flow_df)

    all_match_rows, all_cross_rows, flat_rows, chain_rows, fifo_rows, chain_errors, policy_miss = [], [], [], [], [], [], []

    fc = cfg["flow_columns"]
    sc = cfg["sfe_columns"]

    for _, sfe_row in sfe_df.sort_values(["_month", "_sfe_row_id"]).iterrows():
        match_rows, cross_rows, remaining = match_sfe_to_terminal_flow(sfe_row, flow_df, terminal_inventory, cfg)
        all_match_rows.extend(match_rows)
        all_cross_rows.extend(cross_rows)

        if not match_rows:
            flat_rows.append({
                "来源标识": f"CZ-{int(sfe_row['_sfe_row_id'])}",
                "学接行号": int(sfe_row["_sfe_row_id"]),
                "客户名称": sfe_row.get(sc["customer_name"], ""),
                "产品": sfe_row.get(sc["product_name"], ""),
                "规格": sfe_row.get(sc["spec_name"], ""),
                "学接月份": sfe_row["_month"],
                "学接数量": sfe_row["_qty"],
                "匹配状态": "失败",
                "异常原因": "未找到对应终端流向",
            })
            continue

        for m in match_rows:
            source_key = m["来源标识"] + f"-FLOW-{m['流向行号']}"
            terminal_flow = flow_df[flow_df["_flow_row_id"] == m["流向行号"]].iloc[0]
            qty = float(m["本次匹配数量"])
            trace = trace_upstream_chain(terminal_flow, qty, flow_df, upstream_inventory, cfg, source_key)
            chain_rows.extend(trace.chain_rows)
            fifo_rows.extend(trace.fifo_rows)

            flat = flatten_chain(trace.chain_rows, terminal_flow[fc["buyer_name"]], qty, cfg)
            flat.update({
                "来源标识": source_key,
                "学接行号": m["学接行号"],
                "流向行号": m["流向行号"],
                "年度": sfe_row.get(sc.get("year", ""), ""),
                "月份": sfe_row.get(sc["month"], ""),
                "大区": sfe_row.get(sc.get("region", ""), ""),
                "标准省份": sfe_row.get(sc.get("province", ""), ""),
                "客户名称": sfe_row.get(sc["customer_name"], ""),
                "存货/产品名称": sfe_row.get(sc["product_name"], ""),
                "规格型号": sfe_row.get(sc["spec_name"], ""),
                "学术接受度指数": sfe_row["_qty"],
                "实际匹配数量": qty,
                "学接月份": m["学接月份"],
                "实际流向月份": m["实际流向月份"],
                "实际销售日期": m["实际销售日期"],
                "是否跨月": m["是否跨月"],
                "是否FIFO拆分": "是" if len(trace.fifo_rows) > 1 else "否",
                "链路状态": trace.status,
                "链路异常原因": trace.reason,
                "含税单价": sfe_row.get(sc.get("tax_price", ""), ""),
                "价税合计": sfe_row.get(sc.get("tax_amount", ""), ""),
            })
            if trace.status != "完整":
                chain_errors.append(flat.copy())

            policy_info, msg = match_commercial_policy(flat, policy_df, cfg)
            if policy_info:
                flat.update(policy_info)
                flat["匹配状态"] = "成功" if trace.status == "完整" else "部分成功"
                flat["异常原因"] = "" if trace.status == "完整" else trace.reason
            else:
                flat.update({
                    "商业销售政策流程单号": "",
                    "一级商业考核价": np.nan,
                    "中标价": "",
                    "供货单价": "",
                    "政策执行日期": "",
                    "审批状态": "",
                    "执行状态": "",
                    "政策匹配状态": "失败",
                    "政策匹配说明": msg,
                    "匹配状态": "失败",
                    "异常原因": msg,
                })
                policy_miss.append(flat.copy())

            flat_rows.append(flat)

        if remaining > 0:
            flat_rows.append({
                "来源标识": f"CZ-{int(sfe_row['_sfe_row_id'])}",
                "学接行号": int(sfe_row["_sfe_row_id"]),
                "客户名称": sfe_row.get(sc["customer_name"], ""),
                "产品": sfe_row.get(sc["product_name"], ""),
                "规格": sfe_row.get(sc["spec_name"], ""),
                "学接月份": sfe_row["_month"],
                "学接数量": sfe_row["_qty"],
                "已匹配数量": sfe_row["_qty"] - remaining,
                "剩余未匹配数量": remaining,
                "匹配状态": "部分匹配",
                "异常原因": "YTD向前追溯后流向数量仍不足",
            })

    data_errors = pd.concat([sfe_errors.assign(异常来源="学接表"), flow_errors.assign(异常来源="流向表")], ignore_index=True, sort=False)
    log = pd.DataFrame([
        {"指标": "原始学接行数", "值": len(sfe_raw)},
        {"指标": "有效学接行数", "值": len(sfe_df)},
        {"指标": "原始流向行数", "值": len(flow_raw)},
        {"指标": "有效流向行数", "值": len(flow_df)},
        {"指标": "学接-流向匹配明细行数", "值": len(all_match_rows)},
        {"指标": "跨月匹配行数", "值": len(all_cross_rows)},
        {"指标": "输出主表行数", "值": len(flat_rows)},
        {"指标": "链路异常行数", "值": len(chain_errors)},
        {"指标": "政策未匹配行数", "值": len(policy_miss)},
    ])

    write_excel(output_path, {
        "春智_数据底表": pd.DataFrame(flat_rows),
        "学接流向匹配明细": pd.DataFrame(all_match_rows),
        "跨月匹配明细表": pd.DataFrame(all_cross_rows),
        "流向抻直过程表": pd.DataFrame(chain_rows),
        "FIFO拆分明细表": pd.DataFrame(fifo_rows),
        "政策未匹配明细表": pd.DataFrame(policy_miss),
        "链路异常表": pd.DataFrame(chain_errors),
        "数据异常表": data_errors,
        "运行日志": log,
    })


# =========================
# 6. 命令行入口
# =========================

def build_parser() -> argparse.ArgumentParser:
    """
    构建命令行参数。

    业务作用：
    - 方便RPA在完成文件下载后，通过命令行调用本脚本。
    - mode=jingwen时执行补差价计算；mode=chunzhi时执行学接数据底表计算。
    """
    p = argparse.ArgumentParser(description="RPA销售流向追溯与政策匹配Python实现")
    p.add_argument("mode", choices=["jingwen", "chunzhi"], help="需求类型：jingwen=婧雯补差，chunzhi=春智考核价")
    p.add_argument("--config", default="config.json", help="配置文件路径")
    p.add_argument("--flow", help="流向表路径")
    p.add_argument("--start", help="计算起点表路径，婧雯需求必填")
    p.add_argument("--policy", help="政策备案表路径，婧雯需求必填")
    p.add_argument("--sfe", help="学接表路径，春智需求必填")
    p.add_argument("--commercial-policy", help="商业销售政策表路径，春智需求必填")
    p.add_argument("--output", required=True, help="输出Excel路径")
    return p


def main() -> None:
    """
    程序入口。

    RPA调用示例：
    - 婧雯：python main.py jingwen --flow 流向表.xlsx --start 计算起点表.xlsx --policy 政策备案.xlsx --output 结果.xlsx
    - 春智：python main.py chunzhi --sfe 学接表.xlsx --flow 流向表.xlsx --commercial-policy 商业销售政策.xlsx --output 结果.xlsx
    """
    parser = build_parser()
    args = parser.parse_args()
    cfg = load_config(args.config)

    if args.mode == "jingwen":
        missing = [name for name, value in {
            "--flow": args.flow,
            "--start": args.start,
            "--policy": args.policy,
        }.items() if not value]
        if missing:
            raise ValueError(f"婧雯需求缺少参数：{missing}")
        run_jingwen(args.flow, args.start, args.policy, args.output, cfg)
        print(f"婧雯需求处理完成：{args.output}")

    if args.mode == "chunzhi":
        missing = [name for name, value in {
            "--sfe": args.sfe,
            "--flow": args.flow,
            "--commercial-policy": args.commercial_policy,
        }.items() if not value]
        if missing:
            raise ValueError(f"春智需求缺少参数：{missing}")
        run_chunzhi(args.sfe, args.flow, args.commercial_policy, args.output, cfg)
        print(f"春智需求处理完成：{args.output}")


if __name__ == "__main__":
    main()
