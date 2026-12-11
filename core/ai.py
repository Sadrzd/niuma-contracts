# -*- coding: utf-8 -*-
"""可选的 AI 核对接口（OpenAI 兼容）。不配置就不联网，不影响基本功能。"""
import json
import urllib.request

DEFAULT_BASE = "https://api.deepseek.com/v1"
DEFAULT_MODEL = "deepseek-chat"

# 每个步骤核对哪些字段：(key, 显示名, 字段列表)
GROUPS = [
    ("items", "① 我的清单", "items"),
    ("price", "③ 工程施工费用核算表",
     ["parent_name", "project_name", "content", "audit_amount", "tax_rate"]),
    ("bid", "④ 招标任务书",
     ["project_type", "price_category", "audit_amount", "tax_rate", "duration", "payment"]),
    ("award", "⑤ 中标结果",
     ["contractor", "amount", "tax_rate", "duration"]),
    ("contract", "⑥ 合同",
     ["sign_date", "start_date", "end_date", "warranty", "payment", "pm_name", "pm_id"]),
]

LABELS = {
    "parent_name": "工程名称（大项目）", "project_name": "施工项目全称",
    "content": "工程内容", "audit_amount": "核算金额", "tax_rate": "税率",
    "project_type": "项目类型", "price_category": "报价类别", "duration": "工期",
    "payment": "付款方式", "contractor": "中标单位", "amount": "中标价",
    "sign_date": "签订日期", "start_date": "开工日期", "end_date": "竣工日期",
    "warranty": "质保期", "pm_name": "项目经理", "pm_id": "项目经理身份证",
}


def config_of(settings):
    return {
        "base": (settings.get("ai_base") or DEFAULT_BASE).rstrip("/"),
        "key": settings.get("ai_key") or "",
        "model": settings.get("ai_model") or DEFAULT_MODEL,
    }


def available(settings):
    return bool(config_of(settings)["key"])


def _call(cfg, messages, timeout=90):
    body = json.dumps({
        "model": cfg["model"], "messages": messages, "temperature": 0.2,
    }).encode("utf-8")
    req = urllib.request.Request(
        cfg["base"] + "/chat/completions", data=body,
        headers={"Content-Type": "application/json",
                 "Authorization": "Bearer " + cfg["key"]})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        data = json.loads(r.read().decode("utf-8", "replace"))
    return (data.get("choices") or [{}])[0].get("message", {}).get("content", "")


PROMPT = """你是工程合同资料校对员。下面是「{scope}」这一步的数据。
请检查：错别字、标点、名称前后不一致、金额/日期明显不合理、表述不通顺、数量单价明显填错。
只输出 JSON，不要任何解释：
{{"issues":[{{"field":"字段中文名","problem":"问题","suggestion":"改成什么"}}]}}
没问题就输出 {{"issues":[]}}。
数据：
{data}"""


def review(settings, scope_label, data):
    """data 是 {中文标签: 值}；返回 [(字段, 问题, 建议), ...]"""
    cfg = config_of(settings)
    if not cfg["key"]:
        raise RuntimeError("还没配置 AI 接口（点「AI 设置」填好密钥）")
    prompt = PROMPT.format(scope=scope_label,
                           data=json.dumps(data, ensure_ascii=False, indent=2))
    text = (_call(cfg, [{"role": "user", "content": prompt}]) or "").strip()
    if "```" in text:
        text = text.split("```")[1]
        if text.lower().startswith("json"):
            text = text[4:]
    try:
        obj = json.loads(text[text.find("{"):text.rfind("}") + 1])
    except Exception:
        return [("", "模型返回的不是 JSON", text[:200])]
    out = []
    for it in obj.get("issues") or []:
        out.append(((it.get("field") or "").strip(),
                    (it.get("problem") or "").strip(),
                    (it.get("suggestion") or "").strip()))
    return out
