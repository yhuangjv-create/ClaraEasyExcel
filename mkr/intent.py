"""Keyword → formula intent detection.

A small hand-tuned keyword map for MVP v1.0. No NLP / LLM yet.
Each formula has a list of keyword groups; user input is tokenized and
matched against each group. Matched groups contribute to a score, returned
in descending order.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class IntentHit:
    formula: str
    score: float
    matched_keywords: tuple[str, ...]


# keyword groups — any token in a group matches; multiple groups hit → score += len(group)
INTENT_MAP: dict[str, list[tuple[str, ...]]] = {
    "SUM": [("sum", "求和", "加总", "合计")],
    "AVERAGE": [("average", "平均值", "算术平均", "求平均")],
    "COUNT": [("count", "数值计数", "数字个数")],
    "COUNTA": [("counta", "非空计数", "非空单元格个数")],
    "MAX": [("max", "最大值", "最高值")],
    "MIN": [("min", "最小值", "最低值")],
    "IF": [("if", "条件判断", "如果", "判断是否")],
    "AND": [("and", "所有条件都", "同时满足")],
    "OR": [("or", "任一条件", "任意一个条件")],
    "NOT": [("not", "逻辑取反", "相反条件")],
    "ROUND": [("round", "四舍五入", "保留小数")],
    "ROUNDUP": [("roundup", "向上舍入")],
    "ROUNDDOWN": [("rounddown", "向下舍入")],
    "TEXT": [("text", "格式代码", "按格式转文本")],
    "TRIM": [("trim", "多余空格", "清理空格")],
    "CLEAN": [("clean", "不可打印字符")],
    "LEN": [("len", "文本长度", "字符数")],
    "UPPER": [("upper", "转大写")],
    "LOWER": [("lower", "转小写")],
    "PROPER": [("proper", "首字母大写")],
    "VALUE": [("value", "文本转数值", "文本转数字")],
    "DATE": [("date", "组合日期", "年月日")],
    "YEAR": [("year", "提取年份")],
    "MONTH": [("month", "提取月份")],
    "DAY": [("day", "提取日", "几号")],
    "SUMPRODUCT": [("sumproduct", "乘积求和", "数组乘积")],
    "VLOOKUP": [
        ("匹配", "查找", "搜索", "对应", "vlookup", "lookup", "找一下", "对应值"),
        ("匹配表", "查找表", "数据表", "字典表"),
    ],
    "XLOOKUP": [
        ("xlookup", "新式查找", "从左查找", "双维查找"),
        ("匹配", "查找", "对应", "找一下"),
    ],
    "MULTILOOKUP": [
        ("多条件查找", "两个条件", "双条件", "多条件匹配", "按两个条件找"),
        ("反向查找", "从右往左找", "往回找", "返回值在左边"),
        ("multilookup",),
    ],
    "INDEX_MATCH": [
        ("index", "match", "index+match", "两维查找", "双向查找"),
        ("匹配", "查找", "对应", "找一下"),
    ],
    "SUMIF": [
        ("求和", "汇总", "加总", "sumif", "条件求和", "合计"),
        ("条件", "满足", "大于", "小于", "等于"),
    ],
    "SUMIFS": [
        ("sumifs", "多条件求和", "多条件汇总", "多条件合计"),
        ("求和", "汇总", "加总", "合计"),
    ],
    "COUNTIF": [
        ("计数", "个数", "次数", "countif", "统计数量", "出现次数"),
        ("条件", "满足", "大于", "小于", "等于", "包含"),
    ],
    "COUNTIFS": [
        ("countifs", "多条件计数", "多条件统计", "多条件个数"),
        ("计数", "个数", "次数", "统计数量"),
    ],
    "COUNTUNIQUE": [
        ("去重计数", "不重复个数", "去重统计", "有多少个不重复", "有几个不重复"),
        ("unique", "distinct", "countunique", "不重复数量"),
    ],
    "AVERAGEIF": [
        ("averageif", "条件平均", "条件求平均", "满足条件平均"),
        ("平均", "均值", "求平均"),
    ],
    "IFERROR": [
        ("错误", "报错", "容错", "iferror", "空白", "显示无", "避免报错", "#n/a", "#div/0"),
    ],
    "IFS": [
        ("ifs", "多条件", "多判断", "多返回", "多个条件判断"),
    ],
    "CONCATENATE": [
        ("拼接", "合并文本", "连起来", "concatenate", "concat", "&", "组合起来", "加在一起"),
        ("文本", "文字", "字符串", "单元格内容"),
    ],
    "LEFT": [
        ("left", "right", "mid", "截取", "子串", "前几个字", "后几个字", "中间几个字", "取前", "取后"),
    ],
    "FIND": [
        ("find", "search", "位置", "查找字符", "找字符串", "@在哪", "邮箱位置"),
    ],
    "SUBTOTAL": [
        ("subtotal", "忽略隐藏行", "筛选求和", "筛选计数", "可见行"),
    ],
    "NOW_TODAY": [
        ("now", "today", "当前时间", "当前日期", "今天日期", "现在时间"),
    ],
}


def detect(query: str) -> list[IntentHit]:
    """Tokenize `query` (split by whitespace + punctuation) and score each formula.

    Returns list of hits sorted by score desc, score > 0 only.
    """
    if not query or not query.strip():
        return []

    # normalize: lowercase, split on CJK punctuation + ASCII whitespace
    tokens = []
    buf = []
    for ch in query.lower():
        if ch.isspace() or ch in "，。！？、；：,.;:!?，":
            if buf:
                tokens.append("".join(buf))
                buf = []
        else:
            buf.append(ch)
    if buf:
        tokens.append("".join(buf))
    # also split compound tokens on ASCII whitespace
    flat: list[str] = []
    for t in tokens:
        flat.extend([x for x in t.split(" ") if x])
    tokens = flat

    hits: list[IntentHit] = []
    for formula, groups in INTENT_MAP.items():
        matched_kw: set[str] = set()
        score = 0.0
        for group in groups:
            for kw in group:
                for token in tokens:
                    if kw.lower() in token or token in kw.lower():
                        matched_kw.add(kw)
                        score += 1.0
                        if token == kw.lower():
                            score += 0.5
                        break
        if score > 0:
            hits.append(IntentHit(formula=formula, score=score, matched_keywords=tuple(sorted(matched_kw))))

    hits.sort(key=lambda h: h.score, reverse=True)
    return hits
