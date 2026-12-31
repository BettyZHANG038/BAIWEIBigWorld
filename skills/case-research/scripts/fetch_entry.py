#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""skill4 · 案例研判：从伙伴云只读检索当事人词条信息，整理为本机素材快照。

用法（在 skills/case-research/ 下执行，或用绝对路径）：
    python scripts/fetch_entry.py --name 刘茵 --case-dir cases/2026-12-31-刘女士
    python scripts/fetch_entry.py --case-no LSAJ018173 --case-dir ...
    python scripts/fetch_entry.py --item-id 2300021752504679 --case-dir ...

只读：仅调用 hac table +read，不写伙伴云。命中多条同名记录时列出候选并停止，
须用 --item-id / --case-no 明确指定后才能拉取，避免把 A 的记录写进 B 的研判。
产物只写 --case-dir（本机 gitignored 目录）：entry.json + 词条信息.md。
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
CASE_TABLE_ID = "2100000061940112"  # 伙伴云「律所案件」表
CASE_TABLE_NAME = "律所案件"

# 详情接口返回的字段名会带 "(客户ID)"、"(合同流水号)" 等关联附加后缀，取值时按前缀匹配。
GROUPS: dict[str, list[str]] = {
    "身份与关系": [
        "案件流水号【自动】", "当事人姓名K", "当事人准确姓名K", "当事人性别K", "当事人年龄K",
        "当事人学历K", "当事人职业K", "对方性别K", "对方年龄K", "对方学历K", "对方职业K",
        "婚龄K", "子女情况K",
    ],
    "案情与诉求": [
        "案情K（仅可查看历史）", "婚姻历程K", "共同财产明细K", "共同财产总估值K", "客户需求K",
    ],
    "合同与承办": [
        "合同流水号【自动】", "合同号K", "合同签约时间ZK", "成交服务K", "合同金额ZK",
        "分案日期BB", "主办律师BB", "办案部长BAZJ", "归属律所BAZJ", "特殊约定内容K",
    ],
    "办案过程": [
        "办案进度 ZB", "办案日志 ZB", "办案小结 ZB", "办案关键日期提醒 ZB", "关键日期提醒事项 ZB",
        "客户搁置原因 ZB", "案件交接备注BB",
    ],
    "结案与成果": [
        "结案类型 ZB", "涉诉-最终结案方式 ZB", "未涉诉-结案方式 ZB", "未涉诉-文书类型 ZB",
        "未涉诉-其他文书类型 ZB", "未涉诉-文书文件 ZB", "案由 ZB", "我方代理身份 ZB",
        "对方律所 ZB", "对方律师 ZB", "申请结案日期 ZB", "归档日期KF", "结案周期",
        "好评截图 ZB", "结案证明截图 ZB", "锦旗照片 ZB", "客户结案评价KF", "回访日志KF",
        "办案小结 ZB", "是否异议/投诉KF", "报结审批状态【自动】",
    ],
    "结构化标签词条": [
        "案件研判 ZB", "离婚情形 ZB", "婚内财产协议 ZB", "特殊主体离婚 ZB", "特别程序 ZB",
        "房产分割 ZB", "其他财产性权益分割 ZB", "我方分割到比例 ZB", "分割倾斜原因 ZB",
        "支持家务补偿 ZB", "支持精神损害赔偿 ZB", "子女抚养权 ZB", "抚养费金额 ZB",
        "抚养费变更 ZB", "彩礼返还情形 ZB", "结婚年限/共同生活时长 ZB", "有无子女 ZB",
        "彩礼金额 ZB", "涉及财物 ZB", "赠与合同无效 ZB", "适用法律",
    ],
}

CANDIDATE_COLUMNS = [
    "item_id", "案件流水号【自动】", "当事人姓名K", "当事人准确姓名K", "合同号K",
    "分案日期BB", "案由 ZB", "结案类型 ZB", "未涉诉-结案方式 ZB", "办案进度 ZB",
]

TAG_RE = re.compile(r"<[^>]+>")
SPACE_RE = re.compile(r"[\s\xa0]+")


def clean(value) -> str:
    """把富文本字段清洗成可阅读的纯文本，不改变事实内容。"""
    if value is None:
        return ""
    if isinstance(value, (list, dict)):
        return clean(json.dumps(value, ensure_ascii=False))
    text = html.unescape(TAG_RE.sub(" ", str(value)))
    return SPACE_RE.sub(" ", text).strip()


def hac(*args: str) -> dict:
    """调用 hac CLI（只读命令）。本机代理变量会让 CLI 的 undici ProxyAgent 报 fetch failed。"""
    env = os.environ.copy()
    for key in ("HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"):
        env.pop(key, None)
    # Windows 上 hac 是 .cmd 包装脚本，CreateProcess 不能直接执行，需经 cmd /c；
    # 可用 HAC_CMD 覆盖（例如 "node /path/to/hac"）。
    override = os.environ.get("HAC_CMD")
    if override:
        import shlex
        base = shlex.split(override)
    elif os.name == "nt":
        base = ["cmd", "/c", "hac"]
    else:
        base = ["hac"]
    proc = subprocess.run([*base, *args], capture_output=True, text=True, encoding="utf-8", env=env)
    if proc.returncode != 0:
        raise RuntimeError(f"hac 调用失败（exit {proc.returncode}）：{proc.stderr.strip()[:500]}")
    try:
        out = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"hac 输出不是合法 JSON：{exc}；原始输出：{proc.stdout[:500]}") from exc
    if not out.get("ok"):
        raise RuntimeError(f"hac 返回错误：{out.get('error')}")
    return out


def find_candidates(*, name: str | None, case_no: str | None) -> list[dict]:
    if name:
        query = {"field": "当事人姓名K", "query": {"eq": name}}
    else:
        query = {"field": "案件流水号【自动】", "query": {"eq": case_no}}
    out = hac(
        "table", "+read", "--table", CASE_TABLE_ID,
        "--filter-input", json.dumps(query, ensure_ascii=False),
        "--limit", "20",
        "--columns", json.dumps(CANDIDATE_COLUMNS, ensure_ascii=False),
    )
    data = out.get("data", {})
    cols = data.get("columns", [])
    return [dict(zip(cols, row)) for row in data.get("rows", [])]


def pick(cands: list[dict], *, item_id: str | None, case_no: str | None) -> dict | None:
    if item_id:
        return next((c for c in cands if str(c.get("item_id")) == item_id), None)
    if case_no:
        return next((c for c in cands if case_no in str(c.get("案件流水号【自动】", "")) or
                     case_no in str(c.get("案件流水号【自动】", ""))), None)
    if len(cands) == 1:
        return cands[0]
    return None


def fetch_detail(item_id: str) -> dict:
    return hac("table", "+read", "--table", CASE_TABLE_ID, "--item-id", item_id).get("data", {})


def extract(detail: dict) -> dict[str, dict[str, str]]:
    keys = list(detail.keys())
    sections: dict[str, dict[str, str]] = {}
    for group, fields in GROUPS.items():
        picked: dict[str, str] = {}
        for field in fields:
            match = next((k for k in keys if k == field or k.startswith(field + "(")), None)
            if match is None:
                continue
            value = clean(detail[match])
            if value and value not in ("无", "null", "None", "[]"):
                picked[field] = value
        if picked:
            sections[group] = picked
    return sections


def render_md(meta: dict, sections: dict[str, dict[str, str]]) -> str:
    lines = [
        "# 伙伴云词条信息（本机素材快照）",
        "",
        f"- 来源：{CASE_TABLE_NAME}（table_id {CASE_TABLE_ID}）",
        f"- 记录：item_id {meta['item_id']} / {meta['案件流水号']}",
        f"- 检索关键词：{meta['检索关键词']}；检索时间：{meta['检索时间']}",
        "- 用途：仅用于撰写案例研判；不得写入公开仓库文件。",
        "",
    ]
    for group, fields in sections.items():
        lines.append(f"## {group}")
        lines.append("")
        for field, value in fields.items():
            lines.append(f"- **{field}**：{value}")
        lines.append("")
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="从伙伴云只读检索当事人词条信息")
    ap.add_argument("--name", help="当事人姓名")
    ap.add_argument("--case-no", help="案件流水号，如 LSAJ018173")
    ap.add_argument("--item-id", help="已确认的记录 item_id（用于同名多条时指定）")
    ap.add_argument("--case-dir", required=True, help="本机案件目录，如 cases/2026-12-31-刘女士")
    args = ap.parse_args()

    if not (args.name or args.case_no):
        ap.error("须提供 --name 或 --case-no")

    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        case_dir = SKILL_DIR / case_dir
    case_dir.mkdir(parents=True, exist_ok=True)
    (case_dir / "output").mkdir(exist_ok=True)

    cands = find_candidates(name=args.name, case_no=args.case_no)
    if not cands:
        print("伙伴云未检索到记录；请补充姓名 + 区分项（电话后四位 / 案号 / 合同号 / 承办律师）。", file=sys.stderr)
        return 2

    chosen = pick(cands, item_id=args.item_id, case_no=args.case_no)
    if chosen is None:
        if args.item_id:
            print("指定的 --item-id 不在检索结果中，请核对。", file=sys.stderr)
            return 4
        print("命中多条记录，请确认是哪一条（不得混用）：")
        for c in cands:
            print("  " + json.dumps(c, ensure_ascii=False))
        print("确认后用 --item-id <item_id> 或 --case-no <案件流水号> 重新运行。")
        return 3

    detail = fetch_detail(str(chosen["item_id"]))
    sections = extract(detail)
    meta = {
        "表": CASE_TABLE_NAME,
        "table_id": CASE_TABLE_ID,
        "item_id": chosen["item_id"],
        "案件流水号": chosen.get("案件流水号【自动】", ""),
        "检索关键词": args.name or args.case_no,
        "检索时间": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "检索方式": "hac table +read（只读）",
        "候选记录数": len(cands),
        "候选": cands,
    }
    entry = {"_来源": meta, "_说明": "伙伴云词条字段快照，仅本机保存；字段值为原文清洗后的文本，不含账号/凭据。", "词条信息": sections}
    (case_dir / "entry.json").write_text(json.dumps(entry, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (case_dir / "词条信息.md").write_text(render_md(meta, sections), encoding="utf-8")

    # case.json 骨架：首次创建；已存在时只更新来源信息，保留已写好的六段正文（幂等）。
    case_file = case_dir / "case.json"
    if case_file.is_file():
        case_data = json.loads(case_file.read_text(encoding="utf-8"))
    else:
        case_data = json.loads((SKILL_DIR / "templates" / "case.template.json").read_text(encoding="utf-8"))
        case_data["_客户代号"] = case_dir.name
    case_data["案件流水号"] = meta["案件流水号"]
    case_data["词条来源"] = {
        "表": CASE_TABLE_NAME, "table_id": CASE_TABLE_ID,
        "item_id": meta["item_id"], "检索时间": meta["检索时间"],
    }
    case_file.write_text(json.dumps(case_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print(f"已写入 {case_dir / 'entry.json'}、{case_dir / '词条信息.md'} 与 {case_file.name}")
    print(f"记录：{meta['案件流水号']}（item_id {meta['item_id']}），分组 {list(sections)}")
    for group, fields in sections.items():
        print(f"  {group}：{len(fields)} 个非空字段")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
