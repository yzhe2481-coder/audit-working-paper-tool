#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
审计底稿自动填写工具（全部科目版：86 个实质性测试模板）

本地运行，数据不出本机。依赖: pip install openpyxl

用法:
  python audit_pilot_fill.py \
      --balance 科目余额表.xlsx \
      --journal 序时账.xlsx \
      --templates 底稿模板目录 \
      --out 输出目录 \
      [--cutoff 2026-12-31] [--company 公司名]

输入要求（金蝶导出）:
  - 科目余额表: 含核算项目明细，双行表头（年初余额/本期发生额/本年累计/期末余额
    下分借方/贷方），科目行后跟核算项目明细行。
  - 序时账: 可选；用于借贷平衡勾稽，并填管理费用年度/明细项目分析、
    销售费用明细项目分析、研发费用年度分析的月度发生额。未提供时
    上述分析表留空并在汇总中说明。
  - 模板目录: 含 SX2应收账款.xlsx / CG3应付账款.xlsx / ZJ1货币资金.xlsx
    （可在子目录中，程序会递归查找）。

自动填写:
  - SX2 账面余额明细表: 按客户汇总 1122（年初净额、本年累计借/贷），
    坏账准备明细表信用风险组合行填 1231 年初/计提/转回。
  - CG3 应付账款明细表: 按供应商汇总 2202（年初净额、本年累计借/贷）。
  - ZJ1 货币资金明细表人民币行填 1001/1002/1012 年初/期末净额；
    银行存款明细表按银行账户汇总 1002。
  - 各工作簿表头信息设定: 被审计单位、会计报表截止日。
  - 明细行数超过模板容量时自动插行（复制样式与公式），
    并修正合计行公式、审定表引用与打印区域。
  - 明细按期末余额降序；只保留有年初/发生/期末金额的行。

往来类（SX2/CG3/ZJ2/ZJ3/CG1/SX7/SX8）自动填写账龄（序时账FIFO，
  年初余额假设上年年中形成）、前十名、函证信息表，并生成函证清单.xlsx。

抽样测试引导表 / 截止测试 / 检查表（事实性填写）：
  - 抽样测试引导表：规模计算表填入余额表总体（明细行数/方向侧金额；
    费用类按费用项目分行填前几项），并按分层抽样（单笔>=总体金额5%
    全部入选为特定样本，其余种子42随机抽选，目标25笔/10%上限50笔）
    生成“<前缀>抽样样本清单”表（凭证号/记账日期/业务日期/金额/
    对方科目/抽样类型/是否跨期）。实际执行的重要性水平、保证系数、
    特定与极不重要样本的正式划分是审计判断，工具不编造，留空请手工
    填列，填后规模计算公式自动计算。
  - 截止测试：序时账在截止日±15天窗口内的分录（记账日期或业务日期
    落入窗口），按业务日期与记账日期分属截止日前后标识是否跨期，
    收入/费用类优先列跨期分录；入库单/出库单/发货单等外部单据列无
    来源，留空手工核对。
  - 检查表：凭证清单类按同一抽样样本填日期/凭证号/业务内容/明细
    科目/对方科目/金额，核对内容/检查记录/结论等判断列一律留空；
    结构化检查表（减值/合同/估值/税会计算等）全部手工，仅 SX8
    合同负债长期挂账表按账龄事实填单位/金额/账龄段。模板检查表中
    没有“明细表与审定表核对”判断行可供勾选，该核对仍以审定表核
    对行公式与填写汇总的勾稽结果为准。
不自动填写（留给审计人员）:
  关联方关系、款项性质、坏账计提类别、函证地址/联系人/回函、
  重要性水平与保证系数、被审计单位调整与审计调整、审计结论。

--credit-scale: 仅用于本项目脱敏样例（样例贷方列未乘缩放系数），
  真实数据不要使用，默认 1.0。
"""
import argparse
import datetime
import collections
import difflib
import copy
import json
import random
import re
import sys
from pathlib import Path

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("请先安装依赖: pip install openpyxl")


# ---------------------------------------------------------------- 余额表解析
class Balance:
    """金蝶科目余额表：科目层级 + 核算项目明细行。"""

    AMOUNT_KEYS = ("open_d", "open_c", "period_d", "period_c",
                   "ytd_d", "ytd_c", "close_d", "close_c")

    def __init__(self, path, credit_scale=1.0):
        self.credit_scale = credit_scale
        wb = load_workbook(path, read_only=True, data_only=True)
        last_err = None
        for ws in wb.worksheets:
            ws.reset_dimensions()
            rows = list(ws.iter_rows(values_only=True))
            try:
                self.header_row, self.cols, self.data_start = \
                    self._detect_columns(rows)
                break
            except ValueError as e:
                last_err = e
        else:
            wb.close()
            raise last_err
        wb.close()
        self.rows = rows[self.data_start:]
        self.top = {}          # 一级科目代码 -> 金额 dict
        self.top_names = {}    # 一级科目名称 -> 代码
        self.sections = {}     # 一级科目代码 -> [核算项目行...]
        self.subaccounts = {}  # 一级科目代码 -> [(明细代码, 明细名称, 金额)...]
        self._parse()

    def _detect_columns(self, rows):
        groups = {"年初余额": "open", "期初余额": "open",
                  "年初数": "open", "期初数": "open",
                  "本期发生额": "period", "本期发生": "period",
                  "本年累计": "ytd", "累计发生": "ytd",
                  "期末余额": "close", "期末数": "close"}
        for i, row in enumerate(rows[:30]):
            cells = [str(c).strip() if isinstance(c, str) else "" for c in row]
            if not any("科目代码" in c or "科目编码" in c for c in cells):
                continue
            sub = [str(c).strip() if isinstance(c, str) else ""
                   for c in rows[i + 1]] if i + 1 < len(rows) else []
            has_sub = sum(c in ("借方", "贷方") for c in sub) >= 2
            cols = {"code": 0, "name": 1}
            for j, c in enumerate(cells):
                if "科目代码" in c or "科目编码" in c:
                    cols["code"] = j
                elif "科目名称" in c:
                    cols["name"] = j
                for gname, gkey in groups.items():
                    if gname not in c:
                        continue
                    if "借方" in c:          # 单行表头: 年初余额借方
                        cols[gkey + "_d"] = j
                    elif "贷方" in c:        # 单行表头: 年初余额贷方
                        cols[gkey + "_c"] = j
                    elif has_sub and j < len(sub) and sub[j] == "贷方":
                        cols[gkey + "_c"] = j
                        cols[gkey + "_d"] = j + 1
                    else:                    # 双行表头: 本列借方, 下一列贷方
                        cols[gkey + "_d"] = j
                        cols[gkey + "_c"] = j + 1
            # 期初与年初同时存在时优先年初: 上面期初可能覆盖, 重新扫年初
            for j, c in enumerate(cells):
                if "年初余额" in c and "借方" in c:
                    cols["open_d"] = j
                elif "年初余额" in c and "贷方" in c:
                    cols["open_c"] = j
                elif c == "年初余额":
                    cols["open_d"] = j
                    cols["open_c"] = j + 1
            for j, c in enumerate(cells):
                if c in ("本期借方", "本期借方发生额"):
                    cols.setdefault("period_d", j)
                elif c in ("本期贷方", "本期贷方发生额"):
                    cols.setdefault("period_c", j)
                elif c in ("累计借方", "本年累计借方"):
                    cols.setdefault("ytd_d", j)
                elif c in ("累计贷方", "本年累计贷方"):
                    cols.setdefault("ytd_c", j)
            missing = [k for k in self.AMOUNT_KEYS if k not in cols]
            if missing:
                continue  # 可能是序时账表头, 继续找真正的余额表表头
            first_amount = min(cols[k] for k in self.AMOUNT_KEYS)
            cols["aux"] = list(range(cols["name"] + 1, first_amount))
            return i, cols, i + (2 if has_sub else 1)
        raise ValueError(
            "未找到科目余额表表头。第一个文件应是含核算项目明细的科目余额表"
            "（表头含科目代码、年初余额、本年累计、期末余额）；"
            "如果拖的是序时账，请把余额表一起拖进来，程序会自动识别顺序。")

    def _amounts(self, row):
        out = {}
        for k in self.AMOUNT_KEYS:
            v = row[self.cols[k]] if self.cols[k] < len(row) else None
            v = float(v) if isinstance(v, (int, float)) else 0.0
            if k.endswith("_c"):
                v *= self.credit_scale
            out[k] = v
        out["open_net_d"] = out["open_d"] - out["open_c"]
        out["close_net_d"] = out["close_d"] - out["close_c"]
        return out

    def _parse(self):
        current = None
        for row in self.rows:
            code = str(row[self.cols["code"]] or "").strip()
            name = str(row[self.cols["name"]] or "").strip()
            if re.fullmatch(r"\d{4}", code):
                current = code
                self.top[code] = self._amounts(row)
                if name:
                    self.top_names[name] = code
                self.sections.setdefault(code, [])
                self.subaccounts.setdefault(code, [])
            elif current is not None and code:
                # 明细科目行（6/8/10位代码；脱敏样例中长代码可能被打码为***）
                self.subaccounts[current].append(
                    (code, name, self._amounts(row)))
            elif current is not None and not code:
                # 核算项目明细行
                dims = {}
                for c in self.cols["aux"]:
                    v = row[c] if c < len(row) else None
                    if isinstance(v, str) and ":" in v:
                        label, value = v.split(":", 1)
                        label = re.sub(r"^核算项目\d+\s*", "", label.strip())
                        dims[label] = value.strip()
                if dims:
                    self.sections[current].append((dims, self._amounts(row)))

    def has_data(self, codes):
        for code in codes:
            a = self.top.get(code)
            if a and any(abs(a[k]) > 0.004 for k in
                         ("open_net_d", "ytd_d", "ytd_c", "close_net_d")):
                return True
        return False

    def top_amounts(self, codes):
        """多个一级科目合并金额。"""
        agg = collections.defaultdict(float)
        for code in codes:
            for k, v in self.top.get(code, {}).items():
                agg[k] += v
        return dict(agg)

    def aggregate_sub(self, codes, leaves_only=True):
        """按明细科目汇总（名称取一级名_明细名中的明细名）。
        只取最末级：同名明细保留金额最大层级，避免父子重复。
        简化处理：取代码最长的一组；无明细科目时返回一级科目本身。"""
        rows = []
        for code in codes:
            subs = [x for x in self.subaccounts.get(code, [])
                    if any(abs(x[2][k]) > 0.004 for k in
                           ("open_net_d", "ytd_d", "ytd_c", "close_net_d"))]
            if not subs:
                continue
            # 父级明细 = 其他明细代码的前缀时剔除（***打码时无法判断，保留）
            codes_only = [x[0] for x in subs if x[0].isdigit()]
            all_names = [x[1] for x in subs]
            for scode, sname, amounts in subs:
                if leaves_only and scode.isdigit() and any(
                        o != scode and o.startswith(scode) for o in codes_only):
                    continue
                if leaves_only and any(
                        o != sname and o.startswith(sname + "_")
                        for o in all_names):
                    continue
                short = sname.split("_", 1)[1] if "_" in sname else sname
                rows.append((short or sname, dict(amounts)))
        # 同名合并
        agg = {}
        for name, a in rows:
            if name in agg:
                for k, v in a.items():
                    agg[name][k] += v
            else:
                agg[name] = dict(a)
        result = [(n, a) for n, a in agg.items()
                  if any(abs(a[k]) > 0.004 for k in
                         ("open_net_d", "ytd_d", "ytd_c", "close_net_d"))]
        result.sort(key=lambda kv: abs(kv[1]["close_net_d"]) +
                    abs(kv[1]["ytd_d"]) + abs(kv[1]["ytd_c"]), reverse=True)
        return result

    def aggregate_aux(self, code, label):
        """按核算维度（如客户/供应商/银行账户）汇总。
        code 可为单个代码或代码列表；label 可为单个标签或候选列表。"""
        codes = [code] if isinstance(code, str) else list(code)
        labels = [label] if isinstance(label, str) else list(label)
        agg = collections.defaultdict(lambda: collections.defaultdict(float))
        for c in codes:
         for dims, amounts in self.sections.get(c, []):
            key = next((dims[l] for l in labels if dims.get(l)), None)
            if key:
                key = re.sub(r"^\d+\s+", "", key).strip() or key
            if not key or key == "*":
                continue
            for k, v in amounts.items():
                agg[key][k] += v
        result = []
        for key, a in agg.items():
            if any(abs(a[k]) > 0.004 for k in
                   ("open_net_d", "ytd_d", "ytd_c", "close_net_d")):
                result.append((key, dict(a)))
        result.sort(key=lambda kv: kv[1]["close_net_d"], reverse=True)
        return result


# ---------------------------------------------------------------- 序时账（月度分析）
_ITEM_LABELS = ("成本项目", "费用项目", "项目", "部门", "成本中心")
# 成本项目名与模板项目名常见别名（归一化后匹配）
_ITEM_ALIASES = {
    "职工薪酬": "职工薪酬费用", "通信费": "通讯费", "邮电通信费": "通讯费",
    "会议费": "会务费", "车辆费用": "车辆使用费", "交通费": "市内交通费",
    "维修费": "维护修理费", "聘请中介机构费": "中介机构费",
    "折旧": "折旧费", "摊销费": "无形资产摊销",
}


def _strip_item_code(name):
    """去掉成本项目编码前缀，如 '010 职工薪酬费用'/'00101.00101001职工薪酬费用'。"""
    name = str(name or "").strip()
    name = re.sub(r"^[\d.]+\s*", "", name)
    return name.strip()


def _parse_aux_items(text):
    """解析核算项目串 '成本项目:010 职工薪酬费用 行政组织:...' -> {标签: 值}。
    标签可直接相邻无空格；值取到下一个已知标签前。"""
    if not isinstance(text, str) or not text.strip():
        return {}
    labels = _ITEM_LABELS + ("行政组织", "业务类型", "业务系统", "客户",
                             "供应商", "银行账户", "资产类别", "存货类别",
                             "增值税税率", "职员", "员工", "往来单位")
    pat = re.compile("(" + "|".join(labels) + r")\s*[:：]")
    hits = list(pat.finditer(text))
    out = {}
    for i, m in enumerate(hits):
        end = hits[i + 1].start() if i + 1 < len(hits) else len(text)
        value = text[m.end():end].strip()
        if value and m.group(1) not in out:
            out[m.group(1)] = value
    return out


def _parse_jdate(v):
    """序时账日期列 -> datetime.date（datetime/str/空均可）。"""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str):
        m = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})", v)
        if m:
            try:
                return datetime.date(int(m.group(1)), int(m.group(2)),
                                     int(m.group(3)))
            except ValueError:
                return None
    return None


class Journal:
    """金蝶序时账：按科目代码前缀汇总月度发生额与成本项目月度额。

    口径：费用类取借方发生额、收入类取贷方发生额。损益科目每月
    结转至本年利润的贷方（费用）与正常冲销贷方在序时账中无法区分，
    故不扣减贷方；借方红字（负数）正常计入。月度合计与余额表
    本年累计方向侧的差额在填写汇总中提示。"""

    def __init__(self, path):
        wb = load_workbook(path, read_only=True, data_only=True)
        self.rows = []  # (code, month, debit, credit, item, sub_name)
        self.entries = []  # (code, name, date, debit, credit, unit) 账龄用
        self.vlines = []  # 逐笔分录：抽样/截止/检查表凭证清单用
        self.total_d = self.total_c = 0.0
        self.months = set()
        found = False
        for ws in wb.worksheets:
            ws.reset_dimensions()
            it = ws.iter_rows(values_only=True)
            header = None
            for _ in range(15):
                try:
                    row = next(it)
                except StopIteration:
                    break
                cells = [str(c).strip() if isinstance(c, str) else ""
                          for c in row]
                if any("科目编码" in c or "科目代码" in c for c in cells) \
                        and "借方" in cells and "贷方" in cells:
                    header = cells
                    break
            if header is None:
                continue
            found = True
            idx = {}
            for i, h in enumerate(header):
                idx.setdefault(h, i)
            code_i = next(i for i, h in enumerate(header)
                          if "科目编码" in h or "科目代码" in h)

            def get(row, key):
                i = idx.get(key)
                return row[i] if i is not None and i < len(row) else None

            for row in it:
                code = str(row[code_i] or "").strip() \
                    if code_i < len(row) else ""
                if code.endswith(".0"):
                    code = code[:-2]
                d = get(row, "借方")
                c = get(row, "贷方")
                d = float(d) if isinstance(d, (int, float)) else 0.0
                c = float(c) if isinstance(c, (int, float)) else 0.0
                self.total_d += d
                self.total_c += c
                if not code:
                    continue
                per = str(get(row, "期间") or "").strip()
                m = re.search(r"(\d{4})\D(\d{1,2})", per)
                month = int(m.group(2)) if m else None
                if month is None:
                    m = re.fullmatch(r"(\d{4})(\d{2})(?:\.0)?", per)
                    month = int(m.group(2)) if m else None
                if month is None:
                    date = get(row, "记账日期")
                    month = getattr(date, "month", None)
                    if month is None and isinstance(date, str):
                        m = re.search(r"\d{4}\D(\d{1,2})\D\d{1,2}", date)
                        month = int(m.group(1)) if m else None
                if not month or not 1 <= month <= 12:
                    continue
                self.months.add(month)
                dims = _parse_aux_items(get(row, "核算项目"))
                for k in ("核算项1", "核算项2", "核算项3", "核算项4", "核算项5"):
                    v = get(row, k)
                    if isinstance(v, str):
                        for lab, val in _parse_aux_items(v).items():
                            dims.setdefault(lab, val)
                item = next((dims[l] for l in _ITEM_LABELS if dims.get(l)),
                            None)
                if not item:
                    # 核算项列可能直接是 "010 职工薪酬费用" 无标签,
                    # 或核算项目串里标签写法不同; 扫所有核算列找编码+名称
                    cands = [get(row, "核算项目")] + [
                        get(row, k) for k in
                        ("核算项1", "核算项2", "核算项3", "核算项4", "核算项5")]
                    for v in cands:
                        if not isinstance(v, str):
                            continue
                        m = re.search(
                            r"(?:成本项目|费用项目)\s*[:：=]?\s*"
                            r"(\d+\s*[\u4e00-\u9fff][^\s]*)", v)
                        if m:
                            item = m.group(1)
                            break
                        m = re.fullmatch(
                            r"\s*(\d{2,}\s*[\u4e00-\u9fff][^\s]*)\s*", v)
                        if m and not any(k in v for k in
                                         ("组织", "客户", "供应商", "银行")):
                            item = m.group(1)
                            break
                item = _strip_item_code(item) if item else None
                name = str(get(row, "科目名称") or "").strip()
                sub = name.split("_")[-1].strip() if "_" in name else ""
                self.rows.append((code, month, d, c, item, sub))
                # 账龄: 日期 + 往来单位
                raw_date = get(row, "记账日期")
                if isinstance(raw_date, datetime.datetime):
                    edate = raw_date.date()
                elif isinstance(raw_date, datetime.date):
                    edate = raw_date
                elif isinstance(raw_date, str):
                    mm = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})", raw_date)
                    edate = (datetime.date(int(mm.group(1)), int(mm.group(2)),
                                           int(mm.group(3))) if mm else None)
                else:
                    edate = None
                if edate is None:
                    ym = re.search(r"(\d{4})\D(\d{1,2})", per)
                    if ym:
                        edate = datetime.date(int(ym.group(1)),
                                              int(ym.group(2)), 15)
                    else:
                        ym = re.fullmatch(r"(\d{4})(\d{2})(?:\.0)?", per)
                        edate = (datetime.date(int(ym.group(1)),
                                               int(ym.group(2)), 15)
                                 if ym else None)
                unit = next((dims[l] for l in
                             ("客户", "供应商", "往来单位") if dims.get(l)),
                            None)
                if unit:
                    unit = re.sub(r"^\d+\s+", "", unit).strip() or unit
                self.entries.append((code, name, edate, d, c, unit))
                self.vlines.append({
                    "code": code, "name": name,
                    "vno": str(get(row, "凭证号") or "").strip(),
                    "vtype": str(get(row, "凭证类型") or "").strip(),
                    "book": edate,
                    "biz": _parse_jdate(get(row, "业务日期")),
                    "summary": (str(get(row, "摘要") or "").strip()
                                or None),
                    "debit": d, "credit": c,
                    "counterpart": (str(get(row, "对方科目") or "")
                                    .strip() or None),
                    "unit": unit, "item": item,
                })
            break
        # 对方科目：列值缺失时按同一凭证（类型+凭证号+记账月份）内
        # 其他分录的科目名称推导，最多列两个；同凭证只有本科目时留空
        if self.vlines:
            groups = collections.defaultdict(set)
            for v in self.vlines:
                key = (v["vtype"], v["vno"],
                       (v["book"].year, v["book"].month)
                       if v["book"] else (None, None))
                groups[key].add(v["name"])
            for v in self.vlines:
                if v["counterpart"]:
                    continue
                key = (v["vtype"], v["vno"],
                       (v["book"].year, v["book"].month)
                       if v["book"] else (None, None))
                others = sorted(n for n in groups[key]
                                if n and n != v["name"])
                v["counterpart"] = "、".join(others[:2]) or None
        wb.close()
        if not found:
            raise ValueError("序时账表头未识别（需含科目编码、借方、贷方）")

    def monthly(self, codes, direction="debit", sub_filter=None):
        """返回 (月度合计{月:额}, 项目月度{名:{月:额}}, 有数据月份集合)。
        sub_filter: 明细科目名须含此词（如研发费用化）；若无一行匹配则不限。"""
        rows = [r for r in self.rows
                if any(r[0].startswith(code) for code in codes)]
        if sub_filter and any(sub_filter in r[5] for r in rows):
            rows = [r for r in rows if sub_filter in r[5]]
        side = 2 if direction == "debit" else 3
        by_month = collections.defaultdict(float)
        by_item = collections.defaultdict(lambda: collections.defaultdict(float))
        months = set()
        for r in rows:
            amt = r[side]
            by_month[r[1]] += amt
            months.add(r[1])
            item = r[4] or r[5] or "其他"
            by_item[item][r[1]] += amt
        return dict(by_month), {k: dict(v) for k, v in by_item.items()}, months


def journal_check(path, balance):
    j = Journal(path)
    return {"journal_debit_minus_credit": round(j.total_d - j.total_c, 2)}


# ---------------------------------------------------------------- 模板填表工具
def find_template(template_dir, prefix):
    hits = sorted(Path(template_dir).rglob(f"{prefix}*.xlsx"))
    if not hits:
        raise FileNotFoundError(f"模板目录下未找到 {prefix}*.xlsx")
    return hits[0]


def set_header(wb, company, cutoff):
    if "表头信息设定" in wb.sheetnames:
        ws = wb["表头信息设定"]
        ws["C3"] = company
        ws["C4"] = cutoff


def _translate_formula(formula, from_row, to_row):
    return re.sub(rf"(\$?[A-Z]{{1,3}}\$?){from_row}\b",
                  rf"\g<1>{to_row}", formula)


def _repair_row_formulas(ws, data_start, data_end):
    """模板个别明细行（如最后一行）可能只有部分公式，
    用公式最完整的一行补齐其他行的缺失公式。"""
    src_row = max(
        range(data_start, data_end + 1),
        key=lambda r: sum(1 for c in ws[r]
                          if isinstance(c.value, str) and c.value.startswith("=")))
    for r in range(data_start, data_end + 1):
        if r == src_row:
            continue
        for src in ws[src_row]:
            if isinstance(src.value, str) and src.value.startswith("="):
                dst = ws.cell(row=r, column=src.column)
                if type(dst).__name__ == "MergedCell":
                    continue
                if dst.value in (None, ""):
                    dst.value = _translate_formula(src.value, src_row, r)


def ensure_capacity(wb, ws, data_start, data_end, total_row, needed):
    """明细行数超过模板容量时，在合计行前插行并修正公式引用。
    返回新的合计行号。"""
    _repair_row_formulas(ws, data_start, data_end)
    capacity = data_end - data_start + 1
    if needed <= capacity:
        return total_row
    extra = needed - capacity
    sheet_name = ws.title
    # 记录合计行原公式，插行后按新范围重写
    total_formulas = {}
    for cell in ws[total_row]:
        if isinstance(cell.value, str) and cell.value.startswith("="):
            total_formulas[cell.column] = cell.value
    # openpyxl insert_rows 不移动合计行下方的合并区域（如审计说明），
    # 手动下移，避免合并区侵入新明细行导致名称/金额写不进去
    below_merges = [str(r) for r in ws.merged_cells.ranges
                    if r.min_row >= total_row]
    for rng in below_merges:
        ws.unmerge_cells(rng)
    ws.insert_rows(total_row, extra)
    for rng in below_merges:
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", rng)
        if m:
            ws.merge_cells(
                f"{m.group(1)}{int(m.group(2)) + extra}:"
                f"{m.group(3)}{int(m.group(4)) + extra}")
    new_total = total_row + extra
    new_end = new_total - 1
    # 新插入行复制样式与公式。注意模板最后一行明细可能只有部分公式，
    # 应选数据区内公式最完整的一行作为源行。
    src_row = max(
        range(data_start, data_end + 1),
        key=lambda r: sum(1 for c in ws[r]
                          if isinstance(c.value, str) and c.value.startswith("=")))
    for r in range(total_row, new_total):
        ws.row_dimensions[r].height = ws.row_dimensions[src_row].height
        for src in ws[src_row]:
            dst = ws.cell(row=r, column=src.column)
            if type(dst).__name__ == "MergedCell":
                continue
            if src.has_style:
                dst.font = copy.copy(src.font)
                dst.fill = copy.copy(src.fill)
                dst.border = copy.copy(src.border)
                dst.alignment = copy.copy(src.alignment)
                dst.number_format = src.number_format
                dst.protection = copy.copy(src.protection)
            if isinstance(src.value, str) and src.value.startswith("="):
                dst.value = _translate_formula(src.value, src_row, r)
    # 合计行公式：SUM 范围扩展到新明细末行
    for col, formula in total_formulas.items():
        new_formula = re.sub(
            rf"(\$?[A-Z]{{1,3}}\$?{data_start}:)(\$?[A-Z]{{1,3}}\$?){data_end}\b",
            rf"\g<1>\g<2>{new_end}", formula)
        ws.cell(row=new_total, column=col).value = new_formula
    # 合计行以下同表公式：引用旧合计行及以下行号的整体下移
    # (openpyxl insert_rows 不平移公式，SC1-03/04/05/07 教训)
    def _shift_refs(formula, sheet_prefix=None):
        def sub(m):
            row = int(m.group(2))
            if row >= total_row:
                return f"{m.group(1)}{row + extra}"
            return m.group(0)
        if sheet_prefix:
            pat = re.compile(
                rf"((?:'{re.escape(sheet_prefix)}'|{re.escape(sheet_prefix)})!"
                rf"\$?[A-Z]{{1,3}}\$?)(\d+)\b")
        else:
            pat = re.compile(r"(?<![A-Z0-9_!])((?:\$?[A-Z]{1,3}\$?))(\d+)\b")
        return pat.sub(sub, formula)
    for r in range(new_total + 1, (ws.max_row or new_total) + 1):
        for cell in ws[r]:
            if _is_formula(cell):
                cell.value = _shift_refs(cell.value)
    # 其他工作表对合计行及以下行号的引用（审定表等）
    ref_re = re.compile(rf"({re.escape(sheet_name)}!\$?[A-Z]{{1,3}}\$?){total_row}\b")
    range_re = re.compile(
        rf"({re.escape(sheet_name)}!\$?[A-Z]{{1,3}}\$?(\d+):\$?[A-Z]{{1,3}}\$?)(\d+)\b")
    for other in wb.worksheets:
        if other is ws:
            continue
        for row in other.iter_rows():
            for cell in row:
                if type(cell).__name__ == "MergedCell":
                    continue
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    def _expand(m):
                        start_r, end_r = int(m.group(2)), int(m.group(3))
                        if data_start <= end_r <= data_end and start_r >= data_start - 2:
                            return f"{m.group(1)}{new_end}"
                        return m.group(0)
                    cell.value = range_re.sub(_expand, cell.value)
                    cell.value = _shift_refs(cell.value, sheet_name)
    # 打印区域下移
    if ws.print_area:
        pa = str(ws.print_area)
        m = re.search(r":(\$?[A-Z]+\$?)(\d+)$", pa.replace("'", ""))
        if m:
            ws.print_area = re.sub(r":(\$?[A-Z]+\$?)\d+$",
                                   rf":\g<1>{int(m.group(2)) + extra}",
                                   pa.replace("'", ""))
    return new_total


def fill_detail(ws, data_start, rows_data, col_map):
    """rows_data: [(名称, 金额dict), ...]；col_map: 列字母 -> 金额键或函数。"""
    for i, (name, amounts) in enumerate(rows_data):
        r = data_start + i
        ws.cell(row=r, column=1).value = i + 1
        for col_letter, key in col_map.items():
            col = ws[f"{col_letter}1"].column
            value = key(name, amounts) if callable(key) else amounts.get(key, 0.0)
            ws.cell(row=r, column=col).value = (
                round(value, 2) if isinstance(value, (int, float)) else value)




# ---------------------------------------------------------------- 通用引擎
def _norm_name(s):
    s = str(s or "").strip()
    s = re.sub(r"[\s　:：、，,（）()【】\[\]\"'“”‘’]", "", s)
    s = re.sub(r"^[一二三四五六七八九十]+", "", s)
    s = re.sub(r"^\d+", "", s)
    s = s.replace("其中", "")
    return s


def detect_layout(ws):
    """检测明细表布局：表头行、名称列、年初列、增加列、减少列、
    数据起止行、合计行。找不到返回 None。"""
    max_row = min(ws.max_row or 60, 80)
    header_row = None
    cols = {}
    for r in range(1, max_row + 1):
        texts = {}
        for cell in ws[r]:
            if isinstance(cell.value, str) and cell.value.strip():
                texts[cell.column] = re.sub(r"\s+", "", cell.value)
        joined = " ".join(texts.values())
        if not any(k in joined for k in ("年初账面余额", "年初金额", "年初数", "年初账面数", "年初账面价值", "期初账面余额", "期初余额")):
            if not (any(k in joined for k in
                        ("本年累计", "本期账面发生额", "本期发生额",
                         "本年发生额", "本期发生数", "本期增加", "年初")) and any(
                    k in joined for k in ("项目", "名称", "序号"))):
                continue
        header_row = r
        for col, t in texts.items():
            if t == "序号":
                cols["seq"] = col
            elif col <= 4 and "name" not in cols and "调整" not in t and any(
                    k in t for k in ("名称", "单位", "客户", "供应商",
                                     "银行", "项目", "类别", "种类")):
                cols["name"] = col
            if "年初账面" in t or t == "年初金额" or "年初数" in t or "期初账面" in t or t == "年初":
                cols.setdefault("open", col)
            # 增/减独立判断: "本期已交数（借方发生额）"含借方字样但属减少列
            if any(k in t for k in ("本期已交", "本期减少", "其他减少",
                                    "本期转入", "本期转出", "本期已付")):
                cols.setdefault("dec", col)
            elif "本期应交" in t or "本期增加" in t or "本期新增" in t \
                    or "借方发生额" in t or "本期应付" in t:
                if "inc" not in cols:
                    cols["inc"] = col
                    if "借方发生额" in t:
                        cols["dc"] = True
            elif "贷方发生额" in t:
                if "dec" not in cols:
                    cols["dec"] = col
                    cols["dc"] = True
            elif "本年累计" in t or "本期账面发生额" in t or \
                    t in ("本期发生额", "本年发生额", "本期数", "本期发生数"):
                cols.setdefault("inc", col)
        break
    if header_row is None or ("open" not in cols and "inc" not in cols):
        return None
    # 双行表头：本期增加/减少可能在上一行（如实收资本明细表）
    if header_row > 1 and ("inc" not in cols or "dec" not in cols):
        for cell in ws[header_row - 1]:
            if isinstance(cell.value, str):
                t = re.sub(r"\s+", "", cell.value)
                if ("本期增加" in t or "借方发生额" in t) and "inc" not in cols:
                    cols["inc"] = cell.column
                elif ("本期减少" in t or "贷方发生额" in t) and "dec" not in cols:
                    cols["dec"] = cell.column
    # 子表头行（表头下一行）的本期增加/减少（SX3/GZ1 教训）
    if "inc" not in cols or "dec" not in cols:
        for cell in ws[header_row + 1]:
            if isinstance(cell.value, str):
                t = re.sub(r"\s+", "", cell.value)
                if ("本期增加" in t or "本期新增" in t) and "inc" not in cols:
                    cols["inc"] = cell.column
                elif "本期减少" in t and "dec" not in cols:
                    cols["dec"] = cell.column
    if "open" not in cols:
        for cell in ws[header_row + 1]:
            if isinstance(cell.value, str) and "年初账面余额" in cell.value:
                cols["open"] = cell.column
                header_row += 1
                break
    cols.setdefault("name", 2 if "seq" in cols else 1)
    data_start = header_row + 1
    # 跳过空白行与子表头行（应付金额/未确认的融资费用/年初账面余额等），
    # 否则首行数据写进子表头行、合计公式漏掉首行（ZJ2/CZ8 教训）
    _subhdr = ("被审计单位调整", "审计调整", "账龄", "1年以内", "1年内",
               "应付金额", "未确认", "年初账面余额", "年初未审", "年初审定",
               "期末账面余额", "期末未审", "期末审定", "小计")
    for _ in range(3):
        row_vals = [c.value for c in ws[data_start]]
        texts = [str(v).strip() for v in row_vals
                 if isinstance(v, str) and v.strip()]
        joined = " ".join(texts)
        name_val = ws.cell(row=data_start, column=cols["name"]).value
        has_seq = isinstance(ws.cell(row=data_start,
                                     column=cols.get("seq", 1)).value,
                             (int, float))
        if has_seq and not any(k in joined for k in _subhdr):
            break
        if texts and not has_seq and not (
                isinstance(name_val, str) and name_val.strip()):
            nxt_seq = ws.cell(row=data_start + 1,
                              column=cols.get("seq", 1)).value
            if isinstance(nxt_seq, (int, float)):
                data_start += 1
                continue
        if not texts:
            data_start += 1
            continue
        if any(k in joined for k in _subhdr) and "合计" not in joined:
            if isinstance(name_val, str) and name_val.strip() and \
                    not any(k in name_val for k in _subhdr):
                break  # 名称列是真实项目名（固定项目表）
            data_start += 1
            continue
        break
    total_row = None
    for r in range(data_start, min(ws.max_row or 200, 400) + 1):
        vals = [c.value for c in ws[r]]
        texts = [str(v).strip() for v in vals if isinstance(v, str)]
        if any(t in ("合计", "合 计", "总计", "小计") or t.endswith("合计")
               for t in texts) and any(
                isinstance(v, str) and v.startswith("=") for v in vals):
            total_row = r
            break
    if total_row is None:
        return None
    return {"header_row": header_row, "data_start": data_start,
            "data_end": total_row - 1, "total_row": total_row, "cols": cols}


def _directed(amounts, direction, pnl=False):
    """按科目方向换算年初/增加/减少（模板期末=年初+增加-减少）。
    损益类取本年累计方向侧发生额：金蝶余额表损益科目借贷累计
    含结转至本年利润的一侧，两侧相等，净额为0；费用取借方累计、
    收入取贷方累计才是账面发生额。"""
    if pnl:
        net = (amounts.get("ytd_c", 0.0) if direction == "credit"
               else amounts.get("ytd_d", 0.0))
        return {"open": 0.0, "inc": net, "dec": 0.0, "close": net}
    if direction == "credit":
        return {"open": -amounts.get("open_net_d", 0.0),
                "inc": amounts.get("ytd_c", 0.0),
                "dec": amounts.get("ytd_d", 0.0),
                "close": -amounts.get("close_net_d", 0.0)}
    return {"open": amounts.get("open_net_d", 0.0),
            "inc": amounts.get("ytd_d", 0.0),
            "dec": amounts.get("ytd_c", 0.0),
            "close": amounts.get("close_net_d", 0.0)}


def _is_formula(cell):
    return isinstance(cell.value, str) and cell.value.startswith("=")


def _safe_set(ws, row, col, value, overwrite_formula=False):
    """写单元格；默认不覆盖模板公式格（注意公式：父行/合计/审定拉数
    必须保持公式）。overwrite_formula 仅用于明确重写的缺陷公式。"""
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == "MergedCell":
        return False
    if _is_formula(cell) and not overwrite_formula:
        return False
    cell.value = value
    return True


def _strip_external_refs(wb):
    """模板历史遗留的 [n]表名! 外部自引用：被引表在本工作簿内时
    去掉 [n]，否则 openpyxl 保存后 LibreOffice/Excel 显示 #NAME?。"""
    names = set(wb.sheetnames)
    pat = re.compile(r"'(\[\d+\])([^']+)'!|\[(\d+)\]([^!\s]+)!")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if not _is_formula(cell) or "[" not in cell.value:
                    continue
                def _sub(m):
                    sheet = m.group(2) or m.group(4)
                    if sheet in names:
                        return f"'{sheet}'!" if m.group(2) else f"{sheet}!"
                    return m.group(0)
                cell.value = pat.sub(_sub, cell.value)


def _save(wb, out_path):
    _strip_external_refs(wb)
    wb.save(out_path)


def _write_amounts(ws, row, cols, directed, pnl=False, swap=False):
    """swap=True：模板发生额列为借方/贷方发生额且科目为贷方方向时，
    借方列填减少额(ytd_d)、贷方列填增加额(ytd_c)。"""
    def put(col, value):
        cell = ws.cell(row=row, column=col)
        if _is_formula(cell):
            # 如 GZ14 H=SUM(C:G)：金额改写首个空的被加列，保留合计公式
            m = re.match(r"=SUM\(\$?([A-Z]+)\$?\d+:\$?([A-Z]+)\$?\d+\)$",
                         cell.value.replace(" ", ""))
            if m:
                from openpyxl.utils import column_index_from_string
                for c in range(column_index_from_string(m.group(1)),
                               column_index_from_string(m.group(2)) + 1):
                    if _safe_set(ws, row, c, value):
                        return
            return  # 其他公式格不覆盖
        _safe_set(ws, row, col, value)
    if "open" in cols and not pnl:
        put(cols["open"], round(directed["open"], 2))
    inc_key, dec_key = ("dec", "inc") if swap else ("inc", "dec")
    if "inc" in cols:
        put(cols["inc"], round(directed[inc_key], 2))
    if "dec" in cols:
        put(cols["dec"], round(directed[dec_key], 2))


def _resolve_name(wb, ws, row, col):
    """名称格可能是公式 =审定表!A6, 解析为被引项目名。"""
    v = ws.cell(row=row, column=col).value
    if isinstance(v, str) and v.startswith("="):
        m = re.fullmatch(r"='?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)", v.strip())
        if m and m.group(1) in wb.sheetnames:
            from openpyxl.utils import column_index_from_string
            ref = wb[m.group(1)].cell(
                row=int(m.group(3)),
                column=column_index_from_string(m.group(2))).value
            return ref.strip() if isinstance(ref, str) else None
        return None
    return v.strip() if isinstance(v, str) and v.strip() else None


def _name_score(a, b):
    a, b = _norm_name(a), _norm_name(b)
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    # 末级名
    la, lb = a.split("_")[-1], b.split("_")[-1]
    if la == lb:
        return 0.98
    if la in lb or lb in la:
        return 0.9
    return difflib.SequenceMatcher(None, la, lb).ratio()


def fill_free_detail(wb, ws, layout, rows_data, direction, pnl=False):
    """自由明细型：序号+名称+年初+发生，超容量插行。
    损益表模板预填固定项目名时按名称匹配填入对应行, 不按金额
    排序覆盖名称（SX12 税种错位教训）。"""
    cols = layout["cols"]
    directed = [(name, _directed(a, direction, pnl)) for name, a in rows_data]
    if pnl:
        tpl = []
        for r in range(layout["data_start"], layout["data_end"] + 1):
            nm = _resolve_name(wb, ws, r, cols["name"])
            if nm and nm not in ("合计", "总计"):
                tpl.append((r, nm))
        if len(tpl) >= 3:
            total_row = layout["total_row"]
            placed = {}
            unmatched = []
            for name, d in directed:
                best_r, best = None, 0.0
                for r, tn in tpl:
                    sc = _name_score(name, tn)
                    if sc > best:
                        best_r, best = r, sc
                if best >= 0.62 and best_r is not None:
                    acc = placed.setdefault(
                        best_r, collections.defaultdict(float))
                    for k, v in d.items():
                        acc[k] += v
                else:
                    unmatched.append((name, d))
            # 未匹配进空白/其他/……行并改名, 不够则汇总进其他行
            blank = [r for r in range(layout["data_start"],
                                      layout["data_end"] + 1)
                     if _resolve_name(wb, ws, r, cols["name"]) is None]
            other = [r for r, tn in tpl
                     if _norm_name(tn) in ("其他", "……", "…")]
            for name, d in unmatched:
                if blank:
                    r = blank.pop(0)
                    _safe_set(ws, r, cols["name"], name)
                elif other:
                    r = other[0]
                else:
                    continue
                acc = placed.setdefault(r, collections.defaultdict(float))
                for k, v in d.items():
                    acc[k] += v
            _repair_row_formulas(ws, layout["data_start"],
                                 layout["data_end"])
            for r, d in placed.items():
                _write_amounts(ws, r, cols, dict(d), pnl=pnl,
                               swap=bool(cols.get("dc"))
                               and direction == "credit")
            return {"rows": len(placed), "total_row": total_row}
    total_row = ensure_capacity(wb, ws, layout["data_start"],
                                layout["data_end"], layout["total_row"],
                                len(rows_data))
    directed.sort(key=lambda kv: abs(kv[1]["close"]) + abs(kv[1]["inc"]),
                  reverse=True)
    for i, (name, d) in enumerate(directed):
        r = layout["data_start"] + i
        if "seq" in cols:
            _safe_set(ws, r, cols["seq"], i + 1)
        _safe_set(ws, r, cols["name"], name)
        _write_amounts(ws, r, cols, d, pnl=pnl,
                       swap=bool(cols.get("dc")) and direction == "credit")
    return {"rows": len(directed), "total_row": total_row}


def fill_fixed_project(wb, ws, layout, amounts_by_name, direction,
                       aliases=None, pnl=False):
    """固定项目型：项目行已预填，按名称匹配填年初/本期增减。"""
    cols = layout["cols"]
    aliases = {_norm_name(k): _norm_name(v)
               for k, v in (aliases or {}).items()}
    filled, unmatched_rows, used = 0, [], set()
    written = collections.defaultdict(float)
    written_keys = []
    for r in range(layout["data_start"], layout["data_end"] + 1):
        raw = ws.cell(row=r, column=cols["name"]).value
        if not isinstance(raw, str) or not raw.strip():
            continue
        name = _norm_name(raw)
        if name in ("合计", "总计") or name.endswith("合计"):
            continue
        key = aliases.get(name, name)
        amounts = amounts_by_name.get(key)
        if amounts is None:
            cands = [k for k in amounts_by_name
                     if k and (k in name or name in k)]
            if cands:
                # 按末级名称匹配: 增值税->应交增值税(非销项税额_已开票),
                # 工资->基本工资, 奖金->奖金; 避免最长路径误配父子层级
                _alias = {"工资": "基本工资", "城建税": "城市维护建设税",
                          "城市维护建设税": "应交城建税"}
                def _score(k):
                    last = k.split("_")[-1]
                    if _alias.get(name) == last:
                        return (5, -k.count("_"))
                    if last == name:
                        return (4, -k.count("_"), len(k))
                    if name in last:
                        return (3, len(name) / max(len(last), 1), -k.count("_"))
                    if last in name:
                        return (2, len(last))
                    return (1, len(k))
                key = max(cands, key=_score)
                amounts = amounts_by_name[key]
        if amounts is None:
            unmatched_rows.append(raw.strip())
            continue
        # 已填父级科目后, 其子级行不再填, 否则父子重复计数
        # (SX9 增值税已含待转销项税额)
        if any(key.startswith(wk + "_") or wk.startswith(key + "_")
               for wk in written_keys):
            used.add(key)
            continue
        # 父行输入列为SUM公式时不覆盖
        probe = ws.cell(row=r, column=cols.get("open", cols.get("inc", 2)))
        if isinstance(probe.value, str) and probe.value.startswith("="):
            used.add(key)
            continue
        directed = _directed(amounts, direction, pnl)
        _write_amounts(ws, r, cols, directed, pnl=pnl,
                       swap=bool(cols.get("dc")) and direction == "credit")
        for k2, v2 in directed.items():
            written[k2] += v2
        written_keys.append(key)
        filled += 1
        used.add(key)
    leftover = [k for k in amounts_by_name if k not in used]
    return {"rows": filled, "unmatched_template_rows": unmatched_rows,
            "leftover_balance_names": leftover,
            "written_directed": dict(written)}


# ---------------------------------------------------------------- 三个试点
def fill_sx2(balance, template, out_path, company, cutoff, journal=None):
    wb = load_workbook(template)
    set_header(wb, company, cutoff)
    customers = balance.aggregate_aux("1122", "客户")
    ws = wb["账面余额明细表"]
    total_row = ensure_capacity(wb, ws, 8, 38, 39, len(customers))
    fill_detail(ws, 8, customers, {
        "B": lambda name, a: name,
        "D": "open_net_d",
        "Q": "ytd_d",
        "R": "ytd_c",
    })
    # 坏账准备：信用风险组合第一行（行14）
    bad = balance.top.get("1231", {})
    ws2 = wb["坏账准备明细表"]
    ws2["B14"] = round(bad.get("open_c", 0.0), 2)
    ws2["G14"] = round(bad.get("ytd_c", 0.0), 2)
    ws2["I14"] = round(bad.get("ytd_d", 0.0), 2)
    cfg = next(c for c in CONFIG if c["prefix"] == "SX2")
    disc = fill_disclosure(wb, balance, cfg)
    aging = fill_aging_top10_confirmation(wb, balance, journal, cfg, cutoff)
    new = _fill_sampling_cutoff_checklists(wb, balance, journal, cfg, cutoff)
    _save(wb, out_path)
    return {"customers": len(customers), "total_row": total_row,
            **disc, **aging, **new}


def fill_cg3(balance, template, out_path, company, cutoff, journal=None):
    wb = load_workbook(template)
    set_header(wb, company, cutoff)
    suppliers = balance.aggregate_aux("2202", "供应商")
    # 应付账款为贷方科目：年初/期末取净贷方，排序按期末净贷方降序
    for _, a in suppliers:
        a["open_net_c"] = -a["open_net_d"]
        a["close_net_c"] = -a["close_net_d"]
    suppliers.sort(key=lambda kv: kv[1]["close_net_c"], reverse=True)
    ws = wb["应付账款明细表"]
    total_row = ensure_capacity(wb, ws, 9, 29, 30, len(suppliers))
    fill_detail(ws, 9, suppliers, {
        "B": lambda name, a: name,
        "E": "open_net_c",
        "N": "ytd_d",
        "O": "ytd_c",
    })
    # 披露表合计与明细表联动（账龄拆分留给审计人员）
    if "披露表" in wb.sheetnames:
        d = wb["披露表"]
        d["B7"] = f"=应付账款明细表!R{total_row}"
        d["C7"] = f"=应付账款明细表!I{total_row}"
    cfg = next(c for c in CONFIG if c["prefix"] == "CG3")
    disc = fill_disclosure(wb, balance, cfg)
    aging = fill_aging_top10_confirmation(wb, balance, journal, cfg, cutoff)
    new = _fill_sampling_cutoff_checklists(wb, balance, journal, cfg, cutoff)
    _save(wb, out_path)
    return {"suppliers": len(suppliers), "total_row": total_row,
            **disc, **aging, **new}


def fill_zj1(balance, template, out_path, company, cutoff, journal=None):
    wb = load_workbook(template)
    set_header(wb, company, cutoff)
    # 货币资金明细表人民币行：现金10 / 银行存款18 / 其他货币资金26
    ws = wb["货币资金明细表"]
    for code, row in (("1001", 10), ("1002", 18), ("1012", 26)):
        top = balance.top.get(code, {})
        ws.cell(row=row, column=2).value = round(top.get("close_net_d", 0.0), 2)  # B期末原币
        ws.cell(row=row, column=3).value = 1                                       # C汇率
        ws.cell(row=row, column=9).value = round(top.get("open_net_d", 0.0), 2)   # I年初原币
        ws.cell(row=row, column=10).value = 1                                      # J汇率
    # 银行存款明细表：按银行账户
    accounts = balance.aggregate_aux("1002", "银行账户")
    ws2 = wb["银行存款明细表"]
    total_row = ensure_capacity(wb, ws2, 9, 29, 30, len(accounts))
    for i, (name, a) in enumerate(accounts):
        r = 9 + i
        ws2.cell(row=r, column=1).value = i + 1
        ws2.cell(row=r, column=2).value = name          # B开户银行名称
        ws2.cell(row=r, column=5).value = "人民币"       # E币种
        ws2.cell(row=r, column=6).value = round(a["open_net_d"], 2)   # F年初原币
        ws2.cell(row=r, column=7).value = 1                            # G汇率
        ws2.cell(row=r, column=8).value = f"=ROUND(F{r}*G{r},2)"       # H人民币余额
        ws2.cell(row=r, column=13).value = round(a["ytd_d"], 2)       # M本期增加
        ws2.cell(row=r, column=14).value = round(a["ytd_c"], 2)       # N本期减少
        ws2.cell(row=r, column=16).value = 1                           # P期末汇率
        ws2.cell(row=r, column=17).value = f"=ROUND(O{r}*P{r},2)"     # Q人民币余额
    # 披露表与货币资金明细表联动
    if "披露表" in wb.sheetnames:
        d = wb["披露表"]
        d["B4"] = "=货币资金明细表!F9"
        d["C4"] = "=货币资金明细表!M9"
        d["B5"] = "=货币资金明细表!F17"
        d["C5"] = "=货币资金明细表!M17"
        d["B6"] = "=货币资金明细表!F25"
        d["C6"] = "=货币资金明细表!M25"
        d["B8"] = "=SUM(B4:B7)"
        d["C8"] = "=SUM(C4:C7)"
    disc = fill_disclosure(wb, balance,
                           next(c for c in CONFIG if c["prefix"] == "ZJ1"))
    new = _fill_sampling_cutoff_checklists(
        wb, balance, journal,
        next(c for c in CONFIG if c["prefix"] == "ZJ1"), cutoff)
    _save(wb, out_path)
    return {"bank_accounts": len(accounts), "total_row": total_row,
            **disc, **new}



# ---------------------------------------------------------------- 映射配置
# 每条: prefix=模板文件名前缀, codes=一级科目代码, dir=debit/credit,
# type=free(自由明细)/fixed(固定项目)/pnl-free/pnl-fixed/special/skip,
# source=aux:标签列表 / sub(明细科目) / top(一级总额一行),
# sheet=明细表名关键词(可选), aliases=模板项目名->余额表名称,
# note=手工/跳过说明。用户可按本单位科目表调整 codes。
CONFIG = [
    # 1 采购与付款
    dict(prefix="CG1", codes=["1123"], dir="debit", type="free",
         source="aux:供应商", sheet="预付款项明细表"),
    dict(prefix="CG2", codes=["2201"], dir="credit", type="special",
         source="sub", sheet="应付票据明细表",
         note="逐票信息（承兑银行/收款人/出票到期日/保证金）手工"),
    dict(prefix="CG3", codes=["2202"], dir="credit", type="pilot"),
    # 2 工薪与人事
    dict(prefix="GX1", codes=["2211"], dir="credit", type="fixed",
         source="sub", sheet="应付职工薪酬明细表",
         note="列支范围/月度分析手工"),
    dict(prefix="GX2", codes=["2212"], dir="credit", type="fixed",
         source="sub", sheet="明细表", note="设定受益计划精算手工"),
    dict(prefix="GX3", codes=[], dir="credit", type="skip",
         note="股份支付授予/行权/公允价值余额表无数据，手工"),
    # 3 生产与仓储
    dict(prefix="SC1-00", codes=["1401", "1402", "1403", "1404", "1406",
         "1407", "1409", "1410", "1411", "1471", "5001", "5051", "5401",
         "5451"], dir="debit", type="special", source="sub",
         sheet="存货及存货跌价准备明细表"),
    dict(prefix="SC1-01", codes=["1403"], dir="debit", type="special",
         source="sub", sheet="原材料进销存明细表",
         note="数量/规格/售价手工"),
    dict(prefix="SC1-02", codes=["5101", "5151"], dir="debit",
         type="pnl-free", source="sub", sheet="制造费用明细表",
         note="生产成本月度要素矩阵手工"),
    dict(prefix="SC1-03", codes=["1404", "1407"], dir="debit", type="free",
         source="sub", sheet="库存商品"),
    dict(prefix="SC1-04", codes=["1410"], dir="debit", type="free",
         source="sub", sheet="委托加工物资"),
    dict(prefix="SC1-05", codes=["1406"], dir="debit", type="free",
         source="sub", sheet="发出商品"),
    dict(prefix="SC1-06", codes=["5401", "5451"], dir="debit",
         type="special", source="aux:项目", sheet="合同履约成本明细表",
         note="账面原值/累计摊销拆分手工"),
    dict(prefix="SC1-07", codes=["5401", "5451"], dir="debit",
         type="special", source="aux:项目", sheet="合同履约成本明细表",
         name_filter=["工程", "施工"],
         note="仅工程施工类项目填此表，避免与SC1-06重复；项目名不含工程/施工时跳过，可删name_filter强制填"),
    dict(prefix="SC2", codes=["6401", "6402"], dir="debit", type="special",
         source="top", sheet="明细表", note="上期数手工"),
    # 4 销售与收款
    dict(prefix="SX1", codes=["1121"], dir="debit", type="free",
         source="sub", sheet="应收票据明细表",
         note="逐票信息、票据种类（银行/商业承兑）、减少分类（收款/背书/贴现/转应收）手工"),
    dict(prefix="SX2", codes=["1122"], dir="debit", type="pilot"),
    dict(prefix="SX3", codes=["1125"], dir="debit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="SX4", codes=["1163", "1164"], dir="debit", type="free",
         source="aux:客户", sheet="合同资产明细表",
         note="减值准备1165在减值表手工核对"),
    dict(prefix="SX5", codes=["1531"], dir="debit", type="free",
         source="aux:客户", sheet="长期应收款明细表",
         note="部分自动：类型（融资租赁/分期收款等）、未实现融资收益/应计利息/坏账构成手工"),
    dict(prefix="SX6", codes=["1811", "1812"], dir="debit", type="skip",
         note="可抵扣暂时性差异/税率余额表无数据，手工"),
    dict(prefix="SX7", codes=["2203"], dir="credit", type="free",
         source="aux:客户", sheet="预收款项明细表", note="账龄拆分手工，审定表上期末按账龄列汇总"),
    dict(prefix="SX8", codes=["2204"], dir="credit", type="free",
         source="aux:客户", sheet="合同负债明细表"),
    dict(prefix="SX9", codes=["2221"], dir="credit", type="fixed",
         source="sub", sheet="应交税费明细表"),
    dict(prefix="SX10", codes=["2901", "2902"], dir="credit", type="skip",
         note="应纳税暂时性差异/税率余额表无数据，手工"),
    dict(prefix="SX11", codes=["6001", "6002", "6051"], dir="credit",
         type="special", source="top", sheet="明细表", note="上期数手工"),
    dict(prefix="SX12", codes=["6403"], dir="debit", type="pnl-free",
         source="sub", sheet="明细表"),
    dict(prefix="SX13", codes=["6601"], dir="debit", type="pnl-free",
         source="sub", sheet="销售费用明细表"),
    dict(prefix="SX14", codes=["6702"], dir="debit", type="special",
         source="sub", sheet="明细表"),
    dict(prefix="SX15", codes=["6801"], dir="debit", type="skip",
         source="sub", sheet="明细表",
         note="所得税费用为汇算测算表（纳税调整/税率），余额表不能直填，手工"),
    # 5 筹资与投资
    dict(prefix="CZ1", codes=["2001"], dir="credit", type="free",
         source="sub", sheet="短期借款明细表(人民币)",
         note="贷款银行/合同/利率/期限手工"),
    dict(prefix="CZ2", codes=["2101"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ3", codes=["2208"], dir="credit", type="free",
         source="sub", sheet="明细表",
         note="衍生金融负债无统一科目代码，2208为预置候选，请按本单位科目表核对（或改3101贷方）"),
    dict(prefix="CZ4", codes=["2251"], dir="credit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="CZ5", codes=["2245"], dir="credit",
         type="free", source="sub", sheet="明细表",
         note="应付利息2231/应付股利2232改由ZJ3专用明细表填，此处不再重复"),
    dict(prefix="CZ6", codes=["2501"], dir="credit", type="free",
         source="sub", sheet="长期借款明细表(人民币)",
         note="贷款银行/合同/利率/期限手工"),
    dict(prefix="CZ7", codes=["2502"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ8", codes=["2701"], dir="credit", type="free",
         source="aux:供应商", sheet="长期应付款明细表",
         note="未确认融资费用2702手工核对"),
    dict(prefix="CZ9", codes=["2801"], dir="credit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="CZ10", codes=["2704"], dir="credit", type="free",
         source="sub", sheet="明细表",
         note="租赁负债在GZ13单独填，此处不含；2704为预置候选，请按本单位科目表核对"),
    dict(prefix="CZ11", codes=["2401"], dir="credit", type="free",
         source="sub", sheet="递延收益明细表"),
    dict(prefix="CZ12", codes=["4001", "4003"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ13", codes=["4401"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ14", codes=["4002"], dir="credit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="CZ15", codes=["4201"], dir="debit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ16", codes=["4301"], dir="credit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="CZ17", codes=["4102"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="CZ18", codes=["4101"], dir="credit", type="fixed",
         source="sub", sheet="明细表"),
    dict(prefix="CZ19", codes=["4104", "4103"], dir="credit", type="special",
         source="top", sheet="明细表"),
    dict(prefix="CZ20", codes=["6603"], dir="debit", type="special",
         source="sub", sheet="财务费用明细表"),
    dict(prefix="CZ21", codes=["2246"], dir="credit", type="free",
         source="sub", sheet="明细表",
         note="持有待售负债无统一科目代码，2246为预置候选，请按本单位科目表核对"),
    dict(prefix="TZ1", codes=["1101"], dir="debit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="TZ2", codes=["1102"], dir="debit", type="free",
         source="sub", sheet="明细表",
         note="衍生金融资产无统一科目代码，1102为预置候选，请按本单位科目表核对（或改3101借方）"),
    dict(prefix="TZ3", codes=["1201", "1211"], dir="debit", type="free",
         source="sub", sheet="明细表",
         note="其他流动资产无单一科目（待抵扣税额/合同取得成本等），1201/1211为预置候选，请按本单位科目表核对"),
    dict(prefix="TZ4", codes=["1501"], dir="debit", type="free",
         source="sub", sheet="债权投资",
         note="减值准备1502手工核对"),
    dict(prefix="TZ5", codes=["1503"], dir="debit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="TZ6", codes=["1511"], dir="debit", type="special",
         source="sub", sheet="长期股权投资及减值准备明细表",
         note="持股比例/权益法手工"),
    dict(prefix="TZ7", codes=["1711"], dir="debit", type="fixed",
         source="sub", sheet="明细表", note="商誉减值测试手工"),
    dict(prefix="TZ8", codes=["1504"], dir="debit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="TZ9", codes=["1506"], dir="debit", type="free",
         source="sub", sheet="明细表",
         note="其他非流动金融资产多为企业自设科目，1506为预置候选，请按本单位科目表核对"),
    dict(prefix="TZ10", codes=["6111"], dir="credit", type="pnl-free",
         source="sub", sheet="明细表"),
    dict(prefix="TZ11", codes=["6102"], dir="credit", type="pnl-free",
         source="sub", sheet="明细表",
         note="净敞口套期收益无统一科目代码，6102为预置候选，请按本单位科目表核对"),
    dict(prefix="TZ12", codes=["6101"], dir="credit", type="pnl-free",
         source="sub", sheet="明细表"),
    # 6 固定资产及其他长期资产
    dict(prefix="GZ1", codes=["1481"], dir="debit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="GZ2", codes=["1525"], dir="debit", type="free",
         source="sub", sheet="明细表",
         note="一年内到期的非流动资产为重分类，无专用科目，1525为预置候选，请按本单位科目表核对"),
    dict(prefix="GZ3", codes=["1521", "1522", "1523"], dir="debit",
         type="special", source="sub", sheet="投资性房地产(成本模式)明细表"),
    dict(prefix="GZ4", codes=["1601", "1602", "1603", "1606"], dir="debit",
         type="special", source="sub", sheet="固定资产明细表"),
    dict(prefix="GZ5", codes=["1604", "1605"], dir="debit", type="free",
         source="aux:项目", sheet="在建工程明细表"),
    dict(prefix="GZ6", codes=["1621"], dir="debit",
         type="fixed", source="sub", sheet="明细表",
         note="累计折旧1622/减值1623在审定表手工拆分"),
    dict(prefix="GZ7", codes=["1631"], dir="debit", type="fixed",
         source="sub", sheet="明细表",
         note="累计折耗1632/减值1633手工拆分"),
    dict(prefix="GZ8", codes=["1625", "1626", "1627"], dir="debit",
         type="special", source="sub", sheet="使用权资产明细表"),
    dict(prefix="GZ9", codes=["1701", "1705", "1702", "1706", "1703",
         "1707"], dir="debit", type="special", source="sub",
         sheet="无形资产明细表"),
    dict(prefix="GZ10", codes=["5301"], dir="debit", type="fixed",
         source="sub", sheet="明细表", name_filter=["资本化"],
         note="仅资本化支出填此表，避免与GZ14研发费用重复；明细名不含资本化时跳过"),
    dict(prefix="GZ11", codes=["1801"], dir="debit", type="free",
         source="sub", sheet="长期待摊费用明细表"),
    dict(prefix="GZ12", codes=["1815", "1821"], dir="debit", type="free",
         source="sub", sheet="明细表",
         note="其他非流动资产无单一科目，1815/1821为预置候选，请按本单位科目表核对"),
    dict(prefix="GZ13", codes=["2703"], dir="credit", type="free",
         source="sub", sheet="明细表"),
    dict(prefix="GZ14", codes=["5301"], dir="debit", type="pnl-free",
         source="sub", sheet="研发费用明细表",
         name_filter=["费用化", "研发费用"],
         note="仅费用化支出填此表，避免与GZ10开发支出重复；明细名不含费用化/研发费用时跳过"),
    dict(prefix="GZ15", codes=["6701"], dir="debit", type="pnl-free",
         source="sub", sheet="明细表"),
    dict(prefix="GZ16", codes=["6115"], dir="credit", type="special",
         source="sub", sheet="明细表"),
    # 7 货币资金
    dict(prefix="ZJ1", codes=["1001", "1002", "1012"], dir="debit",
         type="pilot"),
    dict(prefix="ZJ2", codes=["1221"], dir="debit", type="free",
         source="aux:客户", sheet="其他应收款明细表",
         extra_codes=["1131", "1132"],
         extra_sheets=[("应收股利明细表", "1131"),
                       ("应收利息明细表", "1132")],
         note="应收股利1131/应收利息1132填专用明细表（审定表对应行拉数），"
              "不混入其他应收款明细表"),
    dict(prefix="ZJ3", codes=["2241"], dir="credit", type="free",
         source="aux:供应商", sheet="其他应付款明细表",
         extra_codes=["2231", "2232"],
         extra_sheets=[("应付利息明细表", "2231"),
                       ("应付股利明细表", "2232")],
         note="应付利息2231/应付股利2232填专用明细表（审定表对应行拉数），"
              "不混入其他应付款明细表；原在CZ5混填，已移出"),
    dict(prefix="ZJ4", codes=["6602"], dir="debit", type="special",
         source="sub", sheet="管理费用明细表"),
    dict(prefix="ZJ5", codes=["6117"], dir="credit", type="special",
         source="sub", sheet="其他收益明细表"),
    dict(prefix="ZJ6", codes=["6301"], dir="credit", type="special",
         source="sub", sheet="营业外收入明细表"),
    dict(prefix="ZJ7", codes=["6711"], dir="debit", type="special",
         source="sub", sheet="营业外支出明细表"),
]


def _rows_for(balance, cfg):
    """按配置取明细行 [(名称, 金额dict)]，无明细时退化为一级总额一行。"""
    codes = cfg["codes"]
    source = cfg.get("source", "sub")
    rows = []
    if source.startswith("aux:"):
        labels = [source[4:]]
        # 往来类标签互备：客户/供应商/往来单位
        if labels[0] in ("客户", "供应商"):
            labels += ["往来单位", "供应商" if labels[0] == "客户" else "客户"]
        rows = balance.aggregate_aux(codes, labels)
    elif source == "sub":
        rows = balance.aggregate_sub(
            codes, leaves_only=cfg["type"] not in ("fixed", "pnl-fixed"))
    if cfg.get("name_filter"):
        rows = [(n, a) for n, a in rows
                if any(k in n for k in cfg["name_filter"])]
        return rows
    if cfg["type"].startswith("pnl") or cfg["prefix"] in (
            "ZJ4", "ZJ5", "ZJ6", "ZJ7", "CZ20"):
        # 费用细分可能在明细科目、费用项目、项目、部门任一维度;
        # 选行数最多且金额覆盖一级总额的来源, 避免只剩一行总额
        top_amt = balance.top_amounts(codes)
        side = "ytd_c" if cfg["dir"] == "credit" else "ytd_d"
        total = abs(top_amt.get(side, 0.0))
        candidates = [rows]
        for label in ("成本项目", "费用项目", "项目", "部门", "成本中心"):
            candidates.append(balance.aggregate_aux(codes, [label]))
        def _score(cand):
            if len(cand) <= 1:
                return (-1, 0)
            cover = (sum(abs(a.get(side, 0.0)) for _, a in cand) / total
                     if total else 0)
            return (len(cand) if cover >= 0.9 else -1, cover)
        best = max(candidates, key=_score)
        if _score(best)[0] > 0:
            rows = best
    if not rows and balance.has_data(codes):
        name = "、".join(
            n for n, c in balance.top_names.items() if c in codes) or cfg["prefix"]
        rows = [(name, balance.top_amounts(codes))]
    elif rows and cfg["type"] in ("free", "pnl-free") and balance.has_data(codes):
        # 明细汇总与一级科目差额补一行，避免合计勾稽不上
        top_amt = balance.top_amounts(codes)
        diff = {}
        for k in ("open_d", "open_c", "ytd_d", "ytd_c", "close_d", "close_c"):
            diff[k] = top_amt.get(k, 0.0) - sum(a.get(k, 0.0) for _, a in rows)
        diff["open_net_d"] = diff["open_d"] - diff["open_c"]
        diff["close_net_d"] = diff["close_d"] - diff["close_c"]
        if any(abs(diff[k]) > 1.0 for k in
               ("open_net_d", "ytd_d", "ytd_c", "close_net_d")):
            rows.append(("其他（未分明细）", diff))
    return rows


def _pick_sheet(wb, keyword):
    cands = [ws for ws in wb.worksheets
             if "明细" in ws.title
             and not any(k in ws.title for k in ("外币", "函证", "替代", "上市公司"))]
    if keyword:
        exact = [ws for ws in cands if keyword in ws.title]
        if exact:
            return exact[0]
    return cands[0] if cands else None



def _fix_audit_sheet(wb, cfg):
    """审定表项目行B/F为手工格时，直写明细表合计引用；
    GX1/GX2核对行模板公式引用错误一并修正。"""
    for ws in wb.worksheets:
        if "审定表" not in ws.title:
            continue
        check_row = None
        refs = {}
        for r in range(1, min(ws.max_row or 30, 40) + 1):
            v = ws.cell(row=r, column=1).value
            if isinstance(v, str) and "审定表与明细表核对" in v:
                check_row = r
                for col, key in ((2, "close"), (5, "audited"), (6, "open")):
                    f = ws.cell(row=r, column=col).value
                    if isinstance(f, str):
                        m = re.search(
                            r"-\s*\(?\s*'?([^'!()\-]+)'?!\$?([A-Z]+)\$?(\d+)", f)
                        if m and m.group(1) in wb.sheetnames:
                            refs[key] = (m.group(1), m.group(2), int(m.group(3)))
                break
        if check_row is None:
            continue
        for col in range(1, 9):
            cell = ws.cell(row=check_row, column=col)
            if _is_formula(cell) and "--" in cell.value:
                cell.value = cell.value.replace("--", "-")
        if cfg["prefix"] in ("GX1", "GX2"):
            # 核对公式应为 K/M/F 列，模板误写 G/I/D
            for col, letter in ((2, "K"), (5, "M"), (6, "F")):
                cell = ws.cell(row=check_row, column=col)
                if type(cell).__name__ != "MergedCell" and \
                        isinstance(cell.value, str):
                    cell.value = re.sub(r"(!\$?)[A-Z]+(\$?\d+)",
                                        rf"\g<1>{letter}\g<2>", cell.value)
            continue
        # 守卫：项目区 B 列已有任一公式/数值 = 审定表已逐行拉数，
        # 再写明细合计必然双计（ZJ7/CZ4/CZ16/SX1 教训），整表跳过。
        # 仅 B 列全空（如 ZJ4）才把明细合计填首个项目行。
        project_rows = []
        for r in range(5, check_row):
            a = ws.cell(row=r, column=1).value
            b = ws.cell(row=r, column=2).value
            if isinstance(a, str) and (a.strip() in ("合计", "项目名称")
                    or a.strip().startswith("减")
                    or a.strip().endswith("小计")
                    or re.match(r"^[一二三四五六七八九十]、", a.strip())):
                continue
            if isinstance(b, str) and not b.startswith("="):
                continue  # 表头文字行（借方/贷方等）
            project_rows.append(r)
        if any(isinstance(ws.cell(row=r, column=2).value, (int, float))
               or (isinstance(ws.cell(row=r, column=2).value, str)
                   and ws.cell(row=r, column=2).value.startswith("=")
                   and ("明细" in ws.cell(row=r, column=2).value
                        or "SUMIF" in ws.cell(row=r, column=2).value))
               for r in project_rows):
            continue
        # 审定项目与明细项目同名时逐行拉数, 不能把明细合计填首行
        # (SX12 消费税=税金及附加总额教训)
        if "close" in refs:
            dsheet, dcol, dtotal = refs["close"]
            dws = wb[dsheet]
            name_to_row = {}
            for r in range(1, dtotal):
                for c in range(1, 5):
                    nm = _resolve_name(wb, dws, r, c)
                    if nm and nm not in ("合计", "项目", "项目名称"):
                        name_to_row.setdefault(_norm_name(nm), r)
            matched = 0
            for r in project_rows:
                a = ws.cell(row=r, column=1).value
                if not isinstance(a, str):
                    continue
                dr = name_to_row.get(_norm_name(a))
                if dr is None:
                    # 模糊: 城市维护建设税 vs 城市建设税
                    best, best_sc = None, 0.0
                    for nm, rr in name_to_row.items():
                        sc = _name_score(a, nm)
                        if sc > best_sc:
                            best, best_sc = rr, sc
                    dr = best if best_sc >= 0.75 else None
                if dr is not None and ws.cell(row=r, column=2).value in (None, ""):
                    ws.cell(row=r, column=2).value = f"='{dsheet}'!{dcol}{dr}"
                    if "open" in refs:
                        s2, c2, _r2 = refs["open"]
                        fcell = ws.cell(row=r, column=6)
                        if type(fcell).__name__ != "MergedCell" and \
                                fcell.value in (None, ""):
                            fcell.value = f"='{s2}'!{c2}{dr}"
                    matched += 1
            if matched >= 2:
                continue
        for r in project_rows:
            b = ws.cell(row=r, column=2)
            if type(b).__name__ == "MergedCell":
                continue
            if b.value in (None, "") and "close" in refs:
                sheet, col, row = refs["close"]
                b.value = f"='{sheet}'!{col}{row}"
                if "open" in refs:
                    s2, c2, r2 = refs["open"]
                    fcell = ws.cell(row=r, column=6)
                    if type(fcell).__name__ != "MergedCell" and \
                            fcell.value in (None, ""):
                        fcell.value = f"='{s2}'!{c2}{r2}"
                break

def _repair_detail_total(ws, layout, total_row, n_rows):
    """修复平铺明细表合计行模板缺陷（注意公式）：
    合计格为空 -> 补 SUM；SUM 起点漏首行 -> 扩展到 data_start；
    选择性子集求和 =C8+C10+C11 -> 改完整 SUM。仅处理数据列，
    带符号的选择性合计（如 CZ20）走 special 不经此函数。"""
    from openpyxl.utils import get_column_letter
    start, end = layout["data_start"], total_row - 1
    if end < start:
        return
    for col in range(1, (ws.max_column or 20) + 1):
        cell = ws.cell(row=total_row, column=col)
        if type(cell).__name__ == "MergedCell":
            continue
        letter = get_column_letter(col)
        # 该列数据区是否有数值/公式
        has_data = any(ws.cell(row=r, column=col).value not in (None, "")
                       for r in range(start, end + 1))
        if not has_data:
            continue
        v = cell.value
        if v in (None, ""):
            # 仅当相邻列有合计公式时才补，避免给名称/序号列造合计
            neigh = [ws.cell(row=total_row, column=c).value
                     for c in (col - 1, col + 1) if c >= 1]
            if any(isinstance(x, str) and x.startswith("=SUM") for x in neigh):
                cell.value = f"=SUM({letter}{start}:{letter}{end})"
        elif isinstance(v, str) and v.startswith("="):
            f = v.replace(" ", "")
            # 合计格误写横向公式如 =R19+T19 (GZ5 V147), 改纵向SUM
            if not re.match(r"=SUM\(", f) and any(
                    isinstance(ws.cell(row=total_row, column=c).value, str)
                    and ws.cell(row=total_row, column=c).value.startswith("=SUM")
                    for c in range(1, (ws.max_column or 20) + 1) if c != col):
                cell.value = f"=SUM({letter}{start}:{letter}{end})"
                continue
            m = re.fullmatch(
                rf"=SUM\(\$?{letter}\$?(\d+):\$?{letter}\$?(\d+)\)", f)
            if m and int(m.group(2)) == end and int(m.group(1)) > start:
                cell.value = f"=SUM({letter}{start}:{letter}{end})"
            elif re.fullmatch(rf"(=\$?{letter}\$?\d+)(\+\$?{letter}\$?\d+)+", f):
                cell.value = f"=SUM({letter}{start}:{letter}{end})"


# ---------------------------------------------------------------- 月度分析表
def _item_variants(name):
    """项目名匹配变体：原名、别名、去/加 费/费用 后缀。"""
    n = _norm_name(_strip_item_code(name))
    out = {n}
    if n in _ITEM_ALIASES:
        out.add(_norm_name(_ITEM_ALIASES[n]))
    for suf in ("费用", "费"):
        if n.endswith(suf) and len(n) > len(suf):
            out.add(n[:-len(suf)])
        else:
            out.add(n + suf)
    return out


def _analysis_data(journal, balance, cfg):
    """月度分析数据与勾稽差额。小额差额（四舍五入）调整进最后一月，
    使分析表合计与余额表本年累计方向侧勾稽；大额差额不强行调整，
    在汇总中提示（序时账期间与余额表不一致等）。"""
    codes = cfg["codes"]
    sub_filter = "费用化" if cfg["prefix"] == "GZ14" else None
    by_month, by_item, months = journal.monthly(
        codes, cfg["dir"], sub_filter=sub_filter)
    side = "ytd_c" if cfg["dir"] == "credit" else "ytd_d"
    balance_total = balance.top_amounts(codes).get(side, 0.0)
    journal_total = sum(by_month.values())
    diff = round(balance_total - journal_total, 2)
    adjust = 0.0
    if months and abs(diff) <= max(1.0, abs(balance_total) * 0.001):
        adjust = diff
    info = {"analysis_months": sorted(months),
            "analysis_journal_total": round(journal_total, 2),
            "analysis_balance_total": round(balance_total, 2),
            "analysis_diff": diff}
    if abs(diff) > 0.01 and not adjust:
        info["analysis_note"] = (
            "序时账月度合计与余额表本年累计差额较大，分析表按序时账"
            "原样填写未强行勾稽，请核对序时账期间是否与余额表一致")
    return by_month, by_item, months, adjust, info


def _fill_annual_analysis(wb, by_month, months, adjust):
    """年度分析表：A5:A16=1-12月，B=本期发生额，C上期留空。"""
    ws = next((w for w in wb.worksheets if "年度分析表" in w.title), None)
    if ws is None or not months:
        return None
    last = max(months)
    for m in range(1, 13):
        r = 4 + m
        if str(ws.cell(row=r, column=1).value).strip() != str(m):
            continue
        if m < min(months) or m > last:
            continue  # 序时账未覆盖月份留空
        amt = by_month.get(m, 0.0) + (adjust if m == last else 0.0)
        _safe_set(ws, r, 2, round(amt, 2))
    return ws.title


def _fill_item_analysis(wb, by_item, months, adjust):
    """明细项目分析：A=项目名，B:M=1-12月，N合计公式。
    按项目名匹配模板行；未匹配进其他行（无其他行时填空白行，
    溢出汇总进末行其他），保证合计与月度总额勾稽。"""
    ws = next((w for w in wb.worksheets if "明细项目分析" in w.title), None)
    if ws is None or not months:
        return None, 0
    # 表头行：含 1月..12月
    header_row = None
    for r in range(1, 10):
        texts = [str(c.value).strip() if isinstance(c.value, str) else ""
                 for c in ws[r]]
        if "1月" in texts and "12月" in texts:
            header_row = r
            break
    if header_row is None:
        return None, 0
    total_row = None
    for r in range(header_row + 1, min(ws.max_row or 80, 120) + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.strip() in ("合计", "总计"):
            total_row = r
            break
    if total_row is None:
        return None, 0
    # 明细表参考: C列明细项目与分析表A列同一分类, B列tb披露项作别名
    tb_alias = {}
    for w in wb.worksheets:
        if "明细表" in w.title and "分析" not in w.title:
            for r in range(1, (w.max_row or 0) + 1):
                b = w.cell(row=r, column=2).value
                c = w.cell(row=r, column=3).value
                if isinstance(b, str) and isinstance(c, str) and b.strip():
                    tb_alias.setdefault(_norm_name(_strip_item_code(c)),
                                        set()).add(_norm_name(b))
            break
    tpl = []  # (row, variants)
    other_row = None
    blank_rows = []
    for r in range(header_row + 1, total_row):
        v = ws.cell(row=r, column=1).value
        if not isinstance(v, str) or not v.strip():
            blank_rows.append(r)
            continue
        name = _strip_item_code(v)
        variants = _item_variants(name)
        variants |= tb_alias.get(_norm_name(name), set())
        tpl.append((r, variants))
        if _norm_name(name) in ("其他", "其他支出", "其他费用", "其他项目"):
            other_row = r
    # 项目按总额降序，空白行优先填大额项目
    items = sorted(by_item.items(),
                   key=lambda kv: abs(sum(kv[1].values())), reverse=True)
    placed = {}  # row -> {month: amt}
    unmatched = 0
    overflow = collections.defaultdict(float)
    for name, mmap in items:
        variants = _item_variants(name)
        hit = next((r for r, tv in tpl if variants & tv), None)
        if hit is None:
            best_r, best_score = None, 0.0
            for r, tv in tpl:
                for v in variants:
                    for t in tv:
                        if not v or not t:
                            continue
                        score = difflib.SequenceMatcher(None, v, t).ratio()
                        if v in t or t in v:
                            score = max(score, 0.85)
                        if score > best_score:
                            best_r, best_score = r, score
            if best_score >= 0.55:
                hit = best_r
        if hit is None and blank_rows:
            # 空白行预留一行给溢出其他（项目多于空白行时）
            if len(blank_rows) > 1 or len(items) <= len(blank_rows):
                hit = blank_rows.pop(0)
                _safe_set(ws, hit, 1, name)
                tpl.append((hit, variants))
        if hit is None:
            unmatched += 1
            for m, amt in mmap.items():
                overflow[m] += amt
            continue
        acc = placed.setdefault(hit, collections.defaultdict(float))
        for m, amt in mmap.items():
            acc[m] += amt
    if overflow:
        target = other_row
        if target is None and blank_rows:
            target = blank_rows.pop(0)
            _safe_set(ws, target, 1, "其他")
        if target is None:
            target = total_row - 1
            if not ws.cell(row=target, column=1).value:
                _safe_set(ws, target, 1, "其他")
        acc = placed.setdefault(target, collections.defaultdict(float))
        for m, amt in overflow.items():
            acc[m] += amt
        other_row = target
    if adjust:
        target = other_row if other_row is not None else (
            max(placed) if placed else total_row - 1)
        acc = placed.setdefault(target, collections.defaultdict(float))
        acc[max(months)] += adjust
    for r, mmap in placed.items():
        for m, amt in mmap.items():
            if abs(amt) > 0.004:
                _safe_set(ws, r, 1 + m, round(amt, 2))
    return ws.title, unmatched


def fill_monthly_analysis(wb, journal, balance, cfg):
    """填年度分析表/明细项目分析（有哪张填哪张）。无序时账时说明。"""
    has_sheet = any("年度分析表" in w.title or "明细项目分析" in w.title
                    for w in wb.worksheets)
    if not has_sheet:
        return {}
    if journal is None:
        return {"analysis_note": "未提供序时账，月度分析表未填"}
    by_month, by_item, months, adjust, info = _analysis_data(
        journal, balance, cfg)
    if not months:
        info["analysis_note"] = "序时账中无此科目发生额，月度分析表未填"
        return info
    filled = []
    title = _fill_annual_analysis(wb, by_month, months, adjust)
    if title:
        filled.append(title)
    title, unmatched = _fill_item_analysis(wb, by_item, months, adjust)
    if title:
        filled.append(title)
        if unmatched:
            info["analysis_unmatched_to_other"] = unmatched
    info["analysis_sheets"] = filled
    return info


# ---------------------------------------------------------------- 账龄/前十名/函证
# 往来类模板: prefix -> 往来单位核算维度标签候选
_AGING_LABELS = {
    "SX2": ("客户", "往来单位"),
    "CG3": ("供应商", "往来单位"),
    "ZJ2": ("客户", "往来单位", "供应商"),
    "ZJ3": ("供应商", "往来单位", "客户"),
    "CG1": ("供应商", "往来单位", "客户"),
    "SX7": ("客户", "往来单位", "供应商"),
    "SX8": ("客户", "往来单位", "供应商"),
}
_AGING_SHEET = {"SX2": "账面余额明细表", "CG3": "应付账款明细表"}
# canonical buckets: 0=0-6月 1=6月-1年 2=1-2年 3=2-3年 4=3-4年 5=4-5年 6=5年以上


def _bucket_indices(label):
    """账龄列标签 -> canonical bucket 下标列表；小计列返回 'subtotal'。"""
    t = re.sub(r"\s+", "", str(label or ""))
    if not t:
        return None
    if "小计" in t:
        return "subtotal"
    if "0-6个月" in t or "6个月以内" in t or t in ("6个月内",):
        return [0]
    if "6个月-1年" in t or "7-12月" in t or "6-12个月" in t:
        return [1]
    if t.startswith("1年以内") or t.startswith("1年内") or t == "1年":
        return [0, 1]
    if "1-2年" in t or "1至2年" in t:
        return [2]
    if "2-3年" in t or "2至3年" in t:
        return [3]
    if "3-4年" in t or "3至4年" in t:
        return [4]
    if "4-5年" in t or "4至5年" in t:
        return [5]
    if "5年以上" in t:
        return [6]
    if "3年以上" in t:
        return [4, 5, 6]
    if "1年以上" in t:
        return [2, 3, 4, 5, 6]
    return None


def _bucket_of(layer_date, cutoff):
    months = ((cutoff.year - layer_date.year) * 12
              + cutoff.month - layer_date.month
              + (cutoff.day - layer_date.day) / 30.0)
    for i, limit in enumerate((6, 12, 24, 36, 48, 60)):
        if months <= limit:
            return i
    return 6


def _parse_cutoff(cutoff):
    if isinstance(cutoff, datetime.date):
        return cutoff
    m = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})", str(cutoff or ""))
    if m:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return datetime.date.today()


def _aging_units(balance, journal, cfg, cutoff):
    """逐户 FIFO 账龄。返回 {单位: dict(open, close, open_buckets[7],
    close_buckets[7])}，金额为方向侧（借方科目取净借方，贷方科目取净贷方）。

    假设（README 同步说明）：年初余额无形成日期，假设上年年中形成——
    年初账龄列入 1 年以内（6个月-1年），期末未结清部分列入 1-2 年；
    本期发生按序时账日期分层，结清（反方向发生）按 FIFO 先冲最老层。
    无序时账时按年初余额先结清近似。账龄合计与余额表期末的差额
    （序时账与余额表口径差）调整进 0-6 个月档保证勾稽。"""
    prefix = cfg["prefix"]
    labels = _AGING_LABELS[prefix]
    codes = cfg["codes"]
    sign = 1.0 if cfg["dir"] == "debit" else -1.0
    units = {}
    for name, a in balance.aggregate_aux(codes, list(labels)):
        units[name] = {
            "open": sign * a["open_net_d"],
            "close": sign * a["close_net_d"],
            "ytd_inc": a["ytd_d"] if sign > 0 else a["ytd_c"],
            "ytd_dec": a["ytd_c"] if sign > 0 else a["ytd_d"],
        }
    if not units:
        return units, "无往来单位明细"
    # 序时账逐户发生
    top_names = [n for n, c in balance.top_names.items() if c in codes]
    entries = collections.defaultdict(list)
    if journal is not None:
        for code, name, edate, d, c, unit in getattr(journal, "entries", []):
            if not unit or edate is None or edate > cutoff:
                continue
            if any(code.startswith(cd) for cd in codes):
                pass
            elif not code[:1].isdigit() and any(
                    name.startswith(tn) for tn in top_names):
                pass  # 脱敏样例长代码打码，按科目名称映射一级科目
            else:
                continue
            amt = (d - c) if sign > 0 else (c - d)
            if abs(amt) > 0.004:
                entries[unit].append((edate, amt))
    opening_date = datetime.date(cutoff.year - 1, 7, 1)
    matched = 0
    for name, u in units.items():
        layers = []  # [date, signed amt] FIFO 队列
        if abs(u["open"]) > 0.004:
            layers.append([opening_date, u["open"]])

        def add(edate, amt):
            # 反方向发生先冲最老层，剩余形成新层
            while abs(amt) > 0.004 and layers and \
                    (layers[0][1] > 0) != (amt > 0):
                head = layers[0]
                if abs(head[1]) <= abs(amt):
                    amt += head[1]
                    layers.pop(0)
                else:
                    head[1] += amt
                    amt = 0.0
            if abs(amt) > 0.004:
                layers.append([edate, amt])

        ev = sorted(entries.get(name, []))
        if ev:
            matched += 1
            for edate, amt in ev:
                add(edate, amt)
        else:
            # 无序时账记录：本期增加视为年末层、减少先冲年初层近似
            if u["ytd_dec"]:
                add(cutoff, -u["ytd_dec"])
            if u["ytd_inc"]:
                add(cutoff, u["ytd_inc"])
        buckets = [0.0] * 7
        for edate, amt in layers:
            buckets[_bucket_of(edate, cutoff)] += amt
        diff = u["close"] - sum(buckets)
        if abs(diff) > 0.004:
            buckets[0] += diff  # 口径差进最年轻档，保证与期末余额勾稽
        u["close_buckets"] = buckets
        ob = [0.0] * 7
        ob[1] = u["open"]  # 年初账龄假设 1 年以内（6个月-1年）
        u["open_buckets"] = ob
    method = ("序时账FIFO" if matched else "无序时账记录，年初先结清近似")
    return units, method


def _fill_detail_aging(wb, cfg, units, balance=None):
    """填明细表年初/期末账龄列。返回 (filled_rows, sheet_title)。"""
    sheet_kw = _AGING_SHEET.get(cfg["prefix"]) or cfg.get("sheet")
    ws = _pick_sheet(wb, sheet_kw) if sheet_kw else None
    if ws is None:
        return 0, None
    # 发生额列位置（区分年初/期末账龄）与名称列
    inc_col = None
    name_col = 2
    bucket_cols = []  # (col, indices, 'open'/'close', header_row)
    for r in range(1, 13):
        for cell in ws[r]:
            v = cell.value
            if not isinstance(v, str):
                continue
            t = re.sub(r"\s+", "", v)
            if "借方发生额" in t and inc_col is None:
                inc_col = cell.column
            if t in ("客户名称", "单位名称", "供应商名称"):
                name_col = cell.column
    if inc_col is None:
        return 0, None
    logic_col = None
    for r in range(1, 13):
        for cell in ws[r]:
            if isinstance(cell.value, str) and "逻辑核对" in cell.value:
                logic_col = cell.column if logic_col is None else min(
                    logic_col, cell.column)
    for r in range(1, 13):
        for cell in ws[r]:
            idx = _bucket_indices(cell.value)
            if idx is None or idx == "subtotal":
                continue
            if logic_col and cell.column >= logic_col:
                continue  # 账龄逻辑核对列不是账龄输入列
            side = "open" if cell.column < inc_col else "close"
            bucket_cols.append((cell.column, idx, side, r))
    if not bucket_cols:
        return 0, None
    header_row = max(r for _, _, _, r in bucket_cols)
    # 期末账龄列无标签时（如 SX2 X-AE/CG1 U-X 公式 =年初账龄列）按公式推断
    if True:
        open_cols = {col: idx for col, idx, side, _ in bucket_cols
                     if side == "open"}
        for scan_r in (header_row, header_row + 1):
         for cell in ws[scan_r]:
            if _is_formula(cell):
                m = re.fullmatch(r"=([A-Z]+)(\d+)", cell.value.strip())
                if m:
                    from openpyxl.utils import column_index_from_string
                    src = column_index_from_string(m.group(1))
                    if src in open_cols and cell.column > inc_col and \
                            cell.column not in [c for c, _, _, _ in bucket_cols] and \
                            not (logic_col and cell.column >= logic_col):
                        bucket_cols.append(
                            (cell.column, open_cols[src], "close", header_row))
    # 数据行：表头下至合计行
    total_row = None
    for r in range(header_row + 1, min(ws.max_row or 200, 400) + 1):
        v = ws.cell(row=r, column=name_col).value
        a = ws.cell(row=r, column=1).value
        if (isinstance(v, str) and v.strip() in ("合计", "总计")) or \
                (isinstance(a, str) and a.strip() in ("合计", "总计")):
            total_row = r
            break
    if total_row is None:
        return 0, None
    # “其他（未分明细）”行账龄 = 一级科目总额 - 已分户账龄，保证合计勾稽
    residual = None
    if balance is not None:
        sign = 1.0 if cfg["dir"] == "debit" else -1.0
        top = balance.top_amounts(cfg["codes"])
        residual = {
            "open_buckets": [0.0, sign * top.get("open_net_d", 0.0)
                             - sum(u["open"] for u in units.values())]
                            + [0.0] * 5,
            "close_buckets": [sign * top.get("close_net_d", 0.0)
                              - sum(u["close"] for u in units.values())]
                             + [0.0] * 6,
        }
    filled = 0
    for r in range(header_row + 1, total_row):
        name = ws.cell(row=r, column=name_col).value
        if not isinstance(name, str):
            continue
        if name.strip() in units:
            u = units[name.strip()]
        elif "未分明细" in name and residual is not None:
            u = residual
        else:
            continue
        for col, idx, side, _ in bucket_cols:
            buckets = u["open_buckets"] if side == "open" \
                else u["close_buckets"]
            val = round(sum(buckets[i] for i in idx), 2)
            # 期末账龄模板多为 =年初账龄 的占位公式，须覆盖为实际账龄
            _safe_set(ws, r, col, val, overwrite_formula=True)
        filled += 1
    # 合计行账龄公式补齐（空白时）
    for col, idx, side, _ in bucket_cols:
        cell = ws.cell(row=total_row, column=col)
        if cell.value in (None, ""):
            L = get_column_letter(col)
            cell.value = f"=SUM({L}{header_row + 1}:{L}{total_row - 1})"
    return filled, ws.title


def _fill_top10(wb, units):
    """前十名表：年初/期末两段，按余额降序填单位与账龄分段。"""
    ws = next((w for w in wb.worksheets if "前十" in w.title), None)
    if ws is None:
        return 0
    filled = 0
    for r in range(1, (ws.max_row or 40) + 1):
        texts = {}
        for c in ws[r]:
            if not isinstance(c.value, str):
                continue
            v = c.value
            m = re.fullmatch(r"=([A-Z]+)(\d+)", v.strip())
            if m:  # 期末段账龄表头常为公式引用年初段表头
                ref = ws[f"{m.group(1)}{m.group(2)}"].value
                v = str(ref or "")
            texts[c.column] = re.sub(r"\s+", "", v)
        if "单位名称" not in texts.values():
            continue
        name_col = next(c for c, t in texts.items() if t == "单位名称")
        bucket_cols = [(c, _bucket_indices(t)) for c, t in texts.items()
                       if _bucket_indices(t) not in (None, "subtotal")]
        if not bucket_cols:
            continue
        # 段别：表头上方最近的“年初/期末余额前十名”
        side = "close"
        for rr in range(r - 1, max(r - 4, 0), -1):
            joined = "".join(str(c.value or "") for c in ws[rr])
            if "年初" in joined:
                side = "open"
                break
            if "期末" in joined:
                side = "close"
                break
        ranked = sorted(units.items(),
                        key=lambda kv: kv[1][side], reverse=True)
        ranked = [kv for kv in ranked if kv[1][side] > 0.004][:10]
        for i in range(10):
            row = r + 1 + i
            if i < len(ranked):
                name, u = ranked[i]
                buckets = u["open_buckets"] if side == "open" \
                    else u["close_buckets"]
                _safe_set(ws, row, name_col, name)
                for col, idx in bucket_cols:
                    _safe_set(ws, row, col,
                              round(sum(buckets[j] for j in idx), 2),
                              overwrite_formula=True)
                filled += 1
    return filled


def _fill_confirmation(wb, cfg, units):
    """函证信息表填被函证单位（期末余额前20或占比>1%，含负余额户）；
    地址/联系人留空手工。返回函证对象清单（供汇总函证清单文件）。"""
    total = sum(u["close"] for u in units.values())
    ranked = sorted(units.items(), key=lambda kv: abs(kv[1]["close"]),
                    reverse=True)
    selected = []
    for i, (name, u) in enumerate(ranked):
        share = abs(u["close"]) / abs(total) if total else 0
        if i < 20 or share > 0.01 or u["close"] < -0.004:
            if abs(u["close"]) > 0.004 or abs(u["open"]) > 0.004:
                selected.append((name, u, share))
    ws = next((w for w in wb.worksheets if "函证信息表" in w.title), None)
    if ws is not None and selected:
        # 表头行含“被函证单位”
        header_row = next(
            (r for r in range(1, 10)
             if any(isinstance(c.value, str) and "被函证单位" in c.value
                    for c in ws[r])), 3)
        name_col = next(
            (c.column for c in ws[header_row]
             if isinstance(c.value, str) and "被函证单位" in c.value), 2)
        remark_col = next(
            (c.column for c in ws[header_row]
             if isinstance(c.value, str) and c.value.strip() == "备注"),
            name_col + 6)
        start = header_row + 1
        capacity = max((ws.max_row or start) - start + 1, 0)
        if len(selected) > capacity:
            ws.insert_rows(start + capacity, len(selected) - capacity)
        for i, (name, u, share) in enumerate(selected):
            r = start + i
            _safe_set(ws, r, 1, i + 1)
            _safe_set(ws, r, name_col, name)
            _safe_set(ws, r, remark_col,
                      f"期末余额{u['close']:,.2f}；年初余额{u['open']:,.2f}")
    return [{"prefix": cfg["prefix"], "unit": name,
             "open": round(u["open"], 2), "close": round(u["close"], 2),
             "share": round(share, 4),
             "aging_over_1y": round(sum(u["close_buckets"][2:]), 2)}
            for name, u, share in selected]


def _fill_disclosure_aging(wb, units):
    """披露表按账龄段填期末/期初；审定表账龄项目行填期末账龄汇总。"""
    close_tot = [sum(u["close_buckets"][i] for u in units.values())
                 for i in range(7)]
    open_tot = [sum(u["open_buckets"][i] for u in units.values())
                for i in range(7)]
    filled = 0
    ws = next((w for w in wb.worksheets if w.title == "披露表"), None)
    if ws is not None:
        # 期末/期初列：账龄段上方表头
        for r in range(1, min(ws.max_row or 60, 80) + 1):
            label = None
            label_col = None
            for c in ws[r][:3]:
                if _bucket_indices(c.value) not in (None,):
                    label, label_col = c.value, c.column
                    break
            if label is None:
                continue
            idx = _bucket_indices(label)
            if idx == "subtotal":
                continue
            # 向上找期末余额/期初余额列
            close_col = open_col = None
            for rr in range(r - 1, max(r - 12, 0), -1):
                for c in ws[rr]:
                    if isinstance(c.value, str):
                        t = re.sub(r"\s+", "", c.value)
                        if t.startswith("期末余额") and close_col is None:
                            close_col = c.column
                        if t.startswith("期初余额") and open_col is None:
                            open_col = c.column
                if close_col and open_col:
                    break
            if close_col is None:
                continue
            # 1年以内父行下有 6个月以内/7-12月 子行时，父行改公式汇总子行
            sub_rows = [rr for rr in (r + 1, r + 2)
                        if _bucket_indices(
                            ws.cell(row=rr, column=label_col).value)
                        in ([0], [1])]
            if idx == [0, 1] and len(sub_rows) == 2:
                for col in (close_col, open_col):
                    if col:
                        L = get_column_letter(col)
                        _safe_set(ws, r, col,
                                  f"={L}{sub_rows[0]}+{L}{sub_rows[1]}",
                                  overwrite_formula=True)
                continue
            _safe_set(ws, r, close_col,
                      round(sum(close_tot[i] for i in idx), 2),
                      overwrite_formula=True)
            if open_col:
                _safe_set(ws, r, open_col,
                          round(sum(open_tot[i] for i in idx), 2),
                          overwrite_formula=True)
            filled += 1
    # 审定表账龄项目行（如 SX7 1年内/1-2年/2-3年/3年以上，B列空白）
    audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
    if audit is not None:
        bucket_rows = []
        for r in range(4, 16):
            idx = _bucket_indices(audit.cell(row=r, column=1).value)
            if idx not in (None, "subtotal"):
                bucket_rows.append((r, idx))
        if len(bucket_rows) >= 3:
            for r, idx in bucket_rows:
                _safe_set(audit, r, 2,
                          round(sum(close_tot[i] for i in idx), 2),
                          overwrite_formula=True)
                filled += 1
            # 合计公式范围修正（SX7 模板只加前两行）
            total_r = bucket_rows[-1][0] + 1
            if isinstance(audit.cell(row=total_r, column=1).value, str) and \
                    "合计" in audit.cell(row=total_r, column=1).value:
                first = bucket_rows[0][0]
                for col in (2, 3, 4, 5, 6):
                    cell = audit.cell(row=total_r, column=col)
                    if _is_formula(cell) and "SUM" in cell.value:
                        L = get_column_letter(col)
                        cell.value = f"=SUM({L}{first}:{L}{total_r - 1})"
    # 披露表“账龄超过1年重要…”清单与“前五名”清单
    if ws is not None:
        over1 = sorted(
            ((n, u) for n, u in units.items()
             if sum(u["close_buckets"][2:]) > 0.004),
            key=lambda kv: sum(kv[1]["close_buckets"][2:]), reverse=True)
        top5 = sorted(units.items(), key=lambda kv: kv[1]["close"],
                      reverse=True)
        top5 = [kv for kv in top5 if kv[1]["close"] > 0.004][:5]
        close_sum = sum(u["close"] for u in units.values())
        for r in range(1, min(ws.max_row or 80, 100) + 1):
            joined = "".join(str(c.value or "") for c in ws[r])
            if "账龄超过1年" in joined and "重要" in joined:
                # 下一行为表头, 再下为数据行至合计
                hdr = r + 1
                name_col = amt_col = None
                for c in ws[hdr]:
                    if isinstance(c.value, str):
                        if "单位" in c.value or "债务" in c.value:
                            name_col = c.column
                        if "期末余额" in c.value:
                            amt_col = c.column
                if name_col and amt_col:
                    row = hdr + 1
                    for name, u in over1[:5]:
                        if isinstance(ws.cell(row=row, column=1).value, str) \
                                and "合计" in ws.cell(row=row, column=1).value:
                            break
                        _safe_set(ws, row, name_col, name)
                        _safe_set(ws, row, amt_col, round(u["close"], 2),
                                  overwrite_formula=True)
                        row += 1
                        filled += 1
            if "前五名" in joined:
                hdr = r + 1
                name_col = amt_col = pct_col = None
                for c in ws[hdr]:
                    if isinstance(c.value, str):
                        if "单位名称" in c.value:
                            name_col = c.column
                        if "期末余额" in c.value:
                            amt_col = c.column
                        if "比例" in c.value:
                            pct_col = c.column
                if name_col and amt_col:
                    for i, (name, u) in enumerate(top5):
                        row = hdr + 2 + i  # 表头可能占两行
                        if ws.cell(row=row, column=name_col).value not in (None, ""):
                            row = hdr + 1 + i
                        _safe_set(ws, row, name_col, name)
                        _safe_set(ws, row, amt_col, round(u["close"], 2),
                                  overwrite_formula=True)
                        if pct_col and close_sum:
                            _safe_set(ws, row, pct_col,
                                      round(u["close"] / close_sum * 100, 2),
                                      overwrite_formula=True)
                        filled += 1
    return filled


def fill_aging_top10_confirmation(wb, balance, journal, cfg, cutoff):
    """往来类：账龄（明细/披露/审定）+ 前十名 + 函证信息表。"""
    if cfg["prefix"] not in _AGING_LABELS:
        return {}
    cutoff_date = _parse_cutoff(cutoff)
    units, method = _aging_units(balance, journal, cfg, cutoff_date)
    if not units:
        return {"aging_note": "无往来单位明细，账龄/前十名/函证未填"}
    detail_rows, sheet = _fill_detail_aging(wb, cfg, units, balance)
    top10 = _fill_top10(wb, units)
    disc = _fill_disclosure_aging(wb, units)
    confirmations = _fill_confirmation(wb, cfg, units)
    close_total = sum(u["close"] for u in units.values())
    bucket_total = sum(sum(u["close_buckets"]) for u in units.values())
    return {
        "aging_units": len(units),
        "aging_detail_rows": detail_rows,
        "aging_top10_rows": top10,
        "aging_disclosure_rows": disc,
        "confirmation_units": len(confirmations),
        "aging_close_diff": round(bucket_total - close_total, 2),
        "aging_note": (f"账龄按{method}；年初余额假设上年年中形成，"
                       "年初列1年以内、期末未结清列1-2年，请复核；"
                       "函证地址/联系人手工"),
        "_confirmations": confirmations,
    }


# ---------------------------------------------------------------- 抽样 / 截止 / 检查表
# 抽样与截止的口径（README 同步说明）：
#   特定样本：单笔方向侧金额 >= 交易总体金额 5%（重要性水平未知时
#   的默认分层阈值，全部入选）；其余用 random.Random(42) 随机抽选。
#   目标笔数：总体<=25笔全选；<=250笔取25笔；更大总体取10%，上限50笔。
#   截止窗口：截止日±15天（记账日期或业务日期落入窗口即入选）；
#   是否跨期：业务日期与记账日期分属截止日前后。
#   检查表只填可验证的事实（凭证行、跨期标识、账龄事实），判断列
#   （核对内容/检查记录/是否一致/结论）一律留空，绝不编造是/否。
_SAMPLE_SEED = 42
_SAMPLE_TARGET_SMALL = 25
_SAMPLE_TARGET_CAP = 50
_CUTOFF_DAYS = 15
_CUTOFF_LIMIT = 30
_CHECK_EXCLUDE = ("关联", "核销", "质押", "出售", "长期挂账", "退税",
                  "股利", "利息", "减值", "估值", "处置", "出口", "退回",
                  "折扣", "产品销售收入", "XXX")
_AGE_LABELS = ("0-6个月", "6个月-1年", "1-2年", "2-3年",
               "3-4年", "4-5年", "5年以上")


def _journal_lines(journal, cfg):
    """该科目在序时账中的分录行（尊重 cfg name_filter，有匹配才限）。"""
    if journal is None:
        return []
    lines = [v for v in getattr(journal, "vlines", [])
             if any(v["code"].startswith(c) for c in cfg["codes"])]
    nf = cfg.get("name_filter")
    if nf and any(any(k in v["name"] for k in nf) for v in lines):
        lines = [v for v in lines
                 if any(k in v["name"] for k in nf)]
    return lines


def _line_amount(v, direction):
    return v["debit"] if direction == "debit" else v["credit"]


def _population(balance, cfg, journal=None):
    """抽样总体（余额表口径）：明细行数（不含“其他（未分明细）”补行）
    与一级科目方向侧金额绝对值。往来类按核算项目户数；损益/流量类
    （余额表期末净额为0）取本年累计方向侧发生额；有序时账时流量类
    总体直接用交易笔数/发生额，与样本清单口径一致。"""
    if cfg["prefix"] in _AGING_LABELS:
        rows = balance.aggregate_aux(cfg["codes"],
                                     list(_AGING_LABELS[cfg["prefix"]]))
        n = len(rows)
    else:
        rows = _rows_for(balance, cfg)
        n = len([1 for name, _a in rows if name != "其他（未分明细）"])
    pnl = cfg["type"].startswith("pnl")
    top = balance.top_amounts(cfg["codes"])
    amt = abs(_directed(top, cfg["dir"], pnl)["close"])
    if amt < 0.01:  # 损益类期末净额为0，取本年累计方向侧
        amt = abs(top.get("ytd_c" if cfg["dir"] == "credit" else "ytd_d",
                          0.0))
    if (cfg["type"].startswith("pnl") or cfg["prefix"] in ("SX11", "SC2")) \
            and journal is not None:
        plan = _sample_plan(journal, cfg)
        if plan["pop_n"]:
            n, amt = plan["pop_n"], plan["pop_amt"]
    return n, round(amt, 2)


def _sample_plan(journal, cfg, side=None):
    """分层抽样计划。返回总体笔数/金额、特定/随机样本与目标笔数。"""
    direction = side or cfg["dir"]
    lines = [dict(v, amt=_line_amount(v, direction))
             for v in _journal_lines(journal, cfg)]
    lines = [v for v in lines if v["amt"] != 0]
    pop_n = len(lines)
    pop_amt = round(sum(abs(v["amt"]) for v in lines), 2)
    if pop_n == 0:
        return {"pop_n": 0, "pop_amt": 0.0, "specific": [], "random": [],
                "sample": [], "threshold": 0.0, "target": 0}
    threshold = round(0.05 * pop_amt, 2)
    specific = sorted([v for v in lines if abs(v["amt"]) >= threshold],
                      key=lambda v: -abs(v["amt"]))
    rest = [v for v in lines if abs(v["amt"]) < threshold]
    if pop_n <= _SAMPLE_TARGET_SMALL:
        target = pop_n
    elif pop_n <= 250:
        target = _SAMPLE_TARGET_SMALL
    else:
        target = min(_SAMPLE_TARGET_CAP, -(-pop_n // 10))
    need = max(0, target - len(specific))
    rnd = random.Random(_SAMPLE_SEED)
    chosen = rnd.sample(rest, min(need, len(rest))) if need and rest else []
    for v in specific:
        v["kind"] = "特定"
    for v in chosen:
        v["kind"] = "随机"
    sample = sorted(specific + chosen,
                    key=lambda v: (v["book"] or datetime.date.min,
                                   v["vno"], v["code"]))
    return {"pop_n": pop_n, "pop_amt": pop_amt, "specific": specific,
            "random": chosen, "sample": sample, "threshold": threshold,
            "target": target}


def _is_cross(v, cutoff_date):
    book, biz = v.get("book"), v.get("biz")
    if not book or not biz:
        return False
    return (biz <= cutoff_date < book) or (book <= cutoff_date < biz)


def _cutoff_entries(journal, cfg, cutoff_date, days=_CUTOFF_DAYS,
                    post_only=False, side=None):
    """截止窗口内分录：跨期分录优先，其次按金额降序；上限30笔。"""
    direction = side or cfg["dir"]
    lo = cutoff_date - datetime.timedelta(days=days)
    hi = cutoff_date + datetime.timedelta(days=days)
    out = []
    for v in _journal_lines(journal, cfg):
        amt = _line_amount(v, direction)
        if amt == 0:
            continue
        book, biz = v.get("book"), v.get("biz")
        if post_only:
            in_window = any(d is not None and cutoff_date < d <= hi
                            for d in (book, biz))
        else:
            in_window = any(d is not None and lo <= d <= hi
                            for d in (book, biz))
        if not in_window:
            continue
        out.append((dict(v, amt=amt), _is_cross(v, cutoff_date)))
    out.sort(key=lambda t: (not t[1], -abs(t[0]["amt"]),
                            t[0]["book"] or datetime.date.min, t[0]["vno"]))
    return out[:_CUTOFF_LIMIT]


def _row_text(ws, r):
    return " ".join(str(ws.cell(row=r, column=c).value or "")
                    for c in range(1, (ws.max_column or 20) + 1)).strip()


def _find_row(ws, pred, start=1, end=60):
    for r in range(start, min(end, ws.max_row or end) + 1):
        if pred(_row_text(ws, r), r):
            return r
    return None


def _stop_row(ws, start, stop_words=("合计", "核对内容说明", "审计说明",
                                     "审计提示", "截止日", "报表截止日")):
    """data_start 之后第一个合计/说明类行的行号（插入边界），无则 None。
    无“合计”文字的合计行（如 GZ4 减少检查表行13只有 SUM 公式）也按
    SUM 公式数量识别，避免合计行被当成数据行、公式被错拷成自引用。"""
    for r in range(start, min((ws.max_row or start) + 1, start + 80)):
        if any(w in _row_text(ws, r) for w in stop_words):
            return r
        n_sum = sum(1 for c in ws[r]
                    if isinstance(c.value, str)
                    and c.value.startswith("=SUM("))
        if n_sum >= 2:
            return r
    return None


_LABEL_WORDS = ("借方", "贷方", "品名", "数量", "单价", "金额", "编号",
                "日期", "凭证号", "凭证编号", "发票号", "原价", "累计折旧",
                "减值准备", "账面价值", "处置收入", "处置费用")
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩"


def _is_subheader_row(ws, r):
    """表头下一行是否为副表头：A列为空，且非空值全是小数字/省略号/
    表头标签词/圈号（不是真实凭证/日期/名称数据）。"""
    if ws.cell(row=r, column=1).value not in (None, ""):
        return False
    vals = [ws.cell(row=r, column=c).value
            for c in range(1, (ws.max_column or 20) + 1)]
    vals = [v for v in vals if v not in (None, "")]
    if not vals:
        return False
    for v in vals:
        if isinstance(v, (int, float)) and abs(v) <= 10:
            continue
        if str(v).strip() in ("…", "..."):
            continue
        if any(w in str(v) for w in _LABEL_WORDS):
            continue
        if any(ch in str(v) for ch in _CIRCLED):
            continue
        return False
    return True


def _header_last_col(ws, *rows):
    """表头行最右非空列（供跳过纵向合并表头行时界定列范围）。"""
    last = 1
    for r in rows:
        for c in range(1, (ws.max_column or 20) + 1):
            if ws.cell(row=r, column=c).value not in (None, ""):
                last = max(last, c)
    return last


def _skip_merged_header_rows(ws, r, last_col):
    """跳过表头纵向合并占用的行（如 CZ20 的 A4:A5，行5全是合并格，
    写值会被 _safe_set 以 MergedCell 拒绝而丢行）。只看表头列范围，
    避免 max_column 含表头外空列导致误判。"""
    while r <= (ws.max_row or r):
        cells = [ws.cell(row=r, column=c) for c in range(1, last_col + 1)]
        if cells and any(type(c).__name__ == "MergedCell" for c in cells) \
                and all(type(c).__name__ == "MergedCell"
                        or c.value in (None, "") for c in cells):
            r += 1
        else:
            break
    return r


def _map_voucher_cols(ws, header_row, sub_row=None):
    """按表头文字找凭证清单列。返回 {key: col}，判断列不映射。"""
    cols = {}
    for c in range(1, (ws.max_column or 20) + 1):
        parts = [str(ws.cell(row=header_row, column=c).value or "").strip()]
        if sub_row:
            parts.append(str(ws.cell(row=sub_row, column=c).value or "")
                         .strip())
        t = "".join(parts)
        if not t:
            continue
        if any(k in t for k in ("核对内容", "检查记录", "索引号", "是否",
                                "判断", "合同", "发货单", "运输单", "发票",
                                "交易价格", "品名", "数量", "单价")):
            continue
        if "序号" in t:
            cols.setdefault("seq", c)
        elif "凭证" in t:
            cols.setdefault("vno", c)
        elif "日期" in t:
            cols.setdefault("date", c)
        elif "业务内容" in t or "明细账内容" in t or t in ("摘要", "内容") \
                or t.endswith("内容"):
            cols.setdefault("summary", c)
        elif "明细科目" in t:
            cols.setdefault("name", c)
        elif "对方科目" in t or "对应科目" in t:
            cols.setdefault("counterpart", c)
        elif "单位名称" in t:
            cols.setdefault("unit", c)
        elif "金额" in t:
            if "借方" in t:
                cols.setdefault("amt_d", c)
            elif "贷方" in t:
                cols.setdefault("amt_c", c)
            else:
                cols.setdefault("amount", c)
        elif t == "借方":
            cols.setdefault("amt_d", c)
        elif t == "贷方":
            cols.setdefault("amt_c", c)
    return cols


def _write_voucher_row(ws, r, seq, v, cols, direction, amt=None):
    """写一行凭证事实；公式格不覆盖（_safe_set 保护）。
    返回 (成功写入格数, 金额是否写入：False 表示金额列为公式未覆盖)。"""
    n_written = 0
    amt_written = None
    if amt is None:
        amt = _line_amount(v, direction)
    if "seq" in cols:
        n_written += 1 if _safe_set(ws, r, cols["seq"], seq) else 0
    if "date" in cols and v.get("book"):
        if _safe_set(ws, r, cols["date"], v["book"]):
            ws.cell(row=r, column=cols["date"]).number_format = "yyyy-mm-dd"
            n_written += 1
    if "vno" in cols and v.get("vno"):
        n_written += 1 if _safe_set(ws, r, cols["vno"], v["vno"]) else 0
    if "summary" in cols and v.get("summary"):
        n_written += 1 if _safe_set(ws, r, cols["summary"],
                                     v["summary"]) else 0
    if "name" in cols:
        n_written += 1 if _safe_set(ws, r, cols["name"], v["name"]) else 0
    if "counterpart" in cols and v.get("counterpart"):
        n_written += 1 if _safe_set(ws, r, cols["counterpart"],
                                     v["counterpart"]) else 0
    if "unit" in cols and v.get("unit"):
        n_written += 1 if _safe_set(ws, r, cols["unit"], v["unit"]) else 0
    if "amt_d" in cols or "amt_c" in cols:
        if "amt_d" in cols:
            n_written += 1 if _safe_set(
                ws, r, cols["amt_d"],
                round(v["debit"], 2) if v["debit"] else None) else 0
        if "amt_c" in cols:
            n_written += 1 if _safe_set(
                ws, r, cols["amt_c"],
                round(v["credit"], 2) if v["credit"] else None) else 0
        amt_written = True
    elif "amount" in cols:
        cell = ws.cell(row=r, column=cols["amount"])
        if _is_formula(cell):
            amt_written = False  # 金额列为公式（如数量×单价），不覆盖
        else:
            if _safe_set(ws, r, cols["amount"], round(amt, 2)):
                n_written += 1
            amt_written = True
    return n_written, amt_written


def _cross_text(ws, header_row, cross):
    """是否跨期列的写法：表头含√用 √/×，否则 是/否；无此列返回 None。"""
    for c in range(1, (ws.max_column or 20) + 1):
        t = str(ws.cell(row=header_row, column=c).value or "")
        if "是否跨期" in t:
            return c, ("√" if cross else "×") if "√" in t \
                else ("是" if cross else "否")
    return None, None


def _add_sample_list_sheet(wb, cfg, plan, pop_n, pop_amt, cutoff):
    """新增抽样样本清单表（模板引导表本身只有规模计算表，没有样本行）。"""
    title = f"{cfg['prefix']}抽样样本清单"
    if title in wb.sheetnames:
        wb.remove(wb[title])
    ws = wb.create_sheet(title)
    sample_amt = round(sum(abs(v["amt"]) for v in plan["sample"]), 2)
    ws["A1"] = ("抽样样本清单（工具自动抽取，种子42；实际执行的重要性水平与"
                "保证系数请在抽样测试引导表中手工填列，填后规模计算公式自动计算）")
    ws["A2"] = (f"总体（余额表）：明细 {pop_n} 行，方向侧金额 "
                f"{pop_amt:,.2f} 元；交易总体（序时账）：{plan['pop_n']} 笔，"
                f"方向侧发生额 {plan['pop_amt']:,.2f} 元；特定样本（单笔≥交易"
                f"总体金额5%，即 {plan['threshold']:,.2f} 元）"
                f"{len(plan['specific'])} 笔，随机样本 {len(plan['random'])} 笔，"
                f"样本合计 {len(plan['sample'])} 笔，样本金额 {sample_amt:,.2f} 元")
    ws["A3"] = (f"选取方法：分层抽样——特定样本全部选取＋随机抽样"
                f"（random.Random(42)）；截止日 {cutoff}。结论/异常列请手工填写。")
    headers = ["序号", "凭证号", "记账日期", "业务日期", "科目名称",
               "核算项目/往来单位", "金额", "对方科目", "抽样类型", "是否跨期"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=4, column=c, value=h)
    for i, v in enumerate(plan["sample"], start=1):
        r = 4 + i
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=v["vno"])
        ws.cell(row=r, column=3, value=v["book"])
        ws.cell(row=r, column=4, value=v["biz"])
        ws.cell(row=r, column=5, value=v["name"])
        ws.cell(row=r, column=6, value=v.get("unit") or v.get("item") or "")
        ws.cell(row=r, column=7, value=round(v["amt"], 2))
        ws.cell(row=r, column=8, value=v.get("counterpart") or "")
        ws.cell(row=r, column=9, value=v["kind"])
        ws.cell(row=r, column=10,
                value="是" if _is_cross(v, _parse_cutoff(cutoff)) else "否")
        for c in (3, 4):
            ws.cell(row=r, column=c).number_format = "yyyy-mm-dd"
    tr = 5 + len(plan["sample"])
    ws.cell(row=tr, column=1, value="合计")
    ws.cell(row=tr, column=7, value=f"=SUM(G5:G{tr - 1})")
    for col, w in zip("ABCDEFGHIJ", (6, 12, 12, 12, 22, 20, 16, 22, 10, 10)):
        ws.column_dimensions[col].width = w
    return title


def _fill_sampling(wb, cfg, balance, journal, cutoff):
    sheets = [ws for ws in wb.worksheets if "抽样" in ws.title]
    if not sheets:
        return {}
    pop_n, pop_amt = _population(balance, cfg, journal)
    plan = _sample_plan(journal, cfg) if journal is not None else None
    # ②/⑧分项（默认5%规则）：费用类与①同一交易总体口径，可按项目拆；
    # 余额类①是往来余额口径，交易分录的特定额不能直接减余额总体，
    # 故只填⑧样本总金额，②/③留空等正式重要性水平。
    spec_by_item = collections.defaultdict(lambda: [0, 0.0])
    rand_by_item = collections.defaultdict(lambda: [0, 0.0])
    sample_total = 0.0
    if plan:
        sample_total = round(sum(abs(v["amt"]) for v in plan["sample"]), 2)
        for v in plan["specific"]:
            k = v.get("item") or v["name"] or "其他"
            spec_by_item[k][0] += 1
            spec_by_item[k][1] += abs(v["amt"])
        for v in plan["random"]:
            k = v.get("item") or v["name"] or "其他"
            rand_by_item[k][0] += 1
            rand_by_item[k][1] += abs(v["amt"])
    stats = {}
    for ws in sheets:
        title_row = _find_row(ws, lambda t, r: "测试样本规模计算表" in t)
        if title_row is None:
            stats[ws.title] = "规模计算表未识别，未填"
            continue
        header_row = title_row + 1
        data_start = title_row + 3
        total_row = _find_row(ws, lambda t, r: t.strip().startswith("合"),
                              start=data_start, end=data_start + 10)
        b_head = str(ws.cell(row=header_row, column=2).value or "")
        filled = 0
        if "费用项目" in b_head and journal is not None:
            by_item = collections.defaultdict(lambda: [0, 0.0])
            for v in _journal_lines(journal, cfg):
                amt = _line_amount(v, cfg["dir"])
                if amt == 0:
                    continue
                item = v.get("item") or v["name"] or "其他"
                by_item[item][0] += 1
                by_item[item][1] += abs(amt)
            items = sorted(by_item.items(), key=lambda kv: -kv[1][1])
            cap = (total_row - data_start) if total_row else 4
            if len(items) > cap:
                top = items[:cap - 1]
                rest = items[cap - 1:]
                rest_n = sum(n for _, (n, _a) in rest)
                rest_a = sum(a for _, (_n, a) in rest)
                items = top + [("其他费用项目", [rest_n, round(rest_a, 2)])]
            for i, (name, (n, a)) in enumerate(items):
                r = data_start + i
                _safe_set(ws, r, 2, name)
                _safe_set(ws, r, 3, n)
                _safe_set(ws, r, 4, round(a, 2))
                if name == "其他费用项目":
                    keys = [k for k in by_item
                            if k not in [t[0] for t in items[:-1]]]
                else:
                    keys = [name]
                sn = sum(spec_by_item[k][0] for k in keys)
                sa = sum(spec_by_item[k][1] for k in keys)
                ra = sum(rand_by_item[k][1] for k in keys)
                if sn:
                    _safe_set(ws, r, 5, sn)   # E 特定样本数量②
                if sa:
                    _safe_set(ws, r, 6, round(sa, 2))  # F 特定样本金额②
                if ra:
                    _safe_set(ws, r, 14, round(ra, 2))  # N 抽样金额⑧
                filled += 1
        else:
            _safe_set(ws, data_start, 2, "全部（合计）")
            _safe_set(ws, data_start, 3, pop_n)
            _safe_set(ws, data_start, 4, round(pop_amt, 2))
            if sample_total:
                _safe_set(ws, data_start, 14, round(sample_total, 2))
            filled = 1
        stats[ws.title] = {
            "population_rows": pop_n, "population_amount": pop_amt,
            "scale_rows_filled": filled,
            "sample_rows": len(plan["sample"]) if plan else 0,
            "sample_amount": sample_total,
            "specific_rows": len(plan["specific"]) if plan else 0,
            "random_rows": len(plan["random"]) if plan else 0,
            "manual": ("实际执行的重要性水平、保证系数、特定/极不重要样本"
                       "正式划分手工；未提供序时账时样本清单未生成"
                       if plan is None else
                       "实际执行的重要性水平、保证系数、特定/极不重要样本"
                       "正式划分手工，填后规模公式自动计算；⑧抽样金额按"
                       "默认5%规则填列（余额类为样本总金额，费用类按项目"
                       "拆随机样本金额），正式重要性水平确定后请复核调整"),
        }
    if plan and plan["sample"]:
        _add_sample_list_sheet(wb, cfg, plan, pop_n, pop_amt, cutoff)
    return {"sampling": stats}


def _fill_cutoff_simple(wb, ws, cfg, journal, cutoff_date):
    header_row = _find_row(ws, lambda t, r: "凭证号" in t and "日期" in t,
                           end=10)
    if header_row is None:
        return "表头未识别，未填"
    sub_row = header_row + 1 if _is_subheader_row(ws, header_row + 1) else None
    cols = _map_voucher_cols(ws, header_row, sub_row)
    hlc = _header_last_col(ws, header_row,
                           *( [sub_row] if sub_row else []))
    data_start = _skip_merged_header_rows(ws, (sub_row or header_row) + 1,
                                          hlc)
    end_row = _stop_row(ws, data_start)
    data_end = (end_row - 1) if end_row else header_row + 13
    entries = _cutoff_entries(journal, cfg, cutoff_date)
    n = len(entries)
    truncated = 0
    if n > (data_end - data_start + 1) and end_row:
        end_row = ensure_capacity(wb, ws, data_start, data_end, end_row, n)
        data_end = end_row - 1
    cross_col, _ = _cross_text(ws, header_row, False)
    filled = 0
    lost = 0
    for i, (v, cross) in enumerate(entries):
        r = data_start + i
        if r > data_end:
            truncated += 1
            continue
        nw, _aw = _write_voucher_row(ws, r, i + 1, v, cols, cfg["dir"],
                                     amt=v["amt"])
        if nw:
            if cross_col:
                _c, text = _cross_text(ws, header_row, cross)
                _safe_set(ws, r, cross_col, text)
            filled += 1
        else:
            lost += 1
    return {"window": (f"{cutoff_date - datetime.timedelta(days=_CUTOFF_DAYS)}"
                       f"~{cutoff_date + datetime.timedelta(days=_CUTOFF_DAYS)}"),
            "found": n, "filled": filled, "truncated": truncated,
            "lost": lost,
            "cross_rows": sum(1 for _v, c in entries if c),
            "manual": "入库单/出库单/发货单等外部单据列无来源，留空手工核对；"
                      "检查记录/结论手工"}


def _cutoff_label_row(ws, start, end):
    """存货截止测试节内“截止日”行：文字含“截止日期”，或 A 列为
    =表头信息设定!C4 形式的公式（SC1-01 的写法，文字在公式里看不到）。"""
    for r in range(start, min(end, ws.max_row or end) + 1):
        if "截止日期" in _row_text(ws, r):
            return r
        a = ws.cell(row=r, column=1).value
        if isinstance(a, str) and a.startswith("=") \
                and "表头信息设定" in a:
            return r
    return None


def _fill_cutoff_inventory(wb, ws, cfg, journal, cutoff_date):
    """存货入库/出库截止测试：两节，第一节明细账凭证在左，第二节在右。"""
    direction = "debit" if "入库" in ws.title else "credit"
    entries = _cutoff_entries(journal, cfg, cutoff_date, side=direction)
    sec1 = _find_row(ws, lambda t, r: t.startswith("一、"))
    sec2 = _find_row(ws, lambda t, r: t.startswith("二、"))
    out = {"direction": "借方发生额" if direction == "debit" else "贷方发生额",
           "found": len(entries),
           "cross_rows": sum(1 for _v, c in entries if c),
           "manual": "第二节外部单据列（入库单/出库单）无来源，留空手工核对；"
                     "是否跨期以业务/记账日期判断，结论手工"}
    # 先填第二节（在下），再填第一节，避免插行移位
    for sec_row, (vno_c, date_c, amt_c) in (
            (sec2, (6, 7, 8)), (sec1, (3, 4, 5))):
        if sec_row is None:
            continue
        label = _cutoff_label_row(ws, sec_row + 1, sec_row + 12)
        ds = sec_row + 3
        de = (label - 1) if label else sec_row + 8
        n = len(entries)
        if n > (de - ds + 1) and label:
            label = ensure_capacity(wb, ws, ds, de, label, n)
            de = label - 1
        filled = 0
        for i, (v, cross) in enumerate(entries):
            r = ds + i
            if r > de:
                break
            _safe_set(ws, r, 1, i + 1)
            _safe_set(ws, r, vno_c, v["vno"])
            if v.get("book") and _safe_set(ws, r, date_c, v["book"]):
                ws.cell(row=r, column=date_c).number_format = "yyyy-mm-dd"
            _safe_set(ws, r, amt_c, round(v["amt"], 2))
            _safe_set(ws, r, 2, v.get("summary") or None)  # B列：摘要
            _safe_set(ws, r, 9, "是" if cross else "否")
            filled += 1
        out["section_filled"] = out.get("section_filled", 0) + filled
    return out


def _fill_cutoff_two_dir(wb, ws, cfg, journal, cutoff_date):
    """营业成本/主营收入截止测试：上下两节，记账凭证组位置因方向而异。"""
    entries = _cutoff_entries(journal, cfg, cutoff_date)
    cutoff_row = _find_row(ws, lambda t, r: "报表截止日" in t, end=30)
    audit_row = _find_row(ws, lambda t, r: "审计说明" in t, end=40)
    if cutoff_row is None or audit_row is None:
        return "两节边界未识别，未填"
    if "明细账到" in ws.title:
        vno_c, date_c, amt_c = 3, 2, 5
    else:  # 出库单/发货单到明细账：记账凭证组在右
        vno_c, date_c, amt_c = 7, 6, 9
    _cc, _t = _cross_text(ws, 4, False)
    cross_col = _cc
    out = {"found": len(entries),
           "cross_rows": sum(1 for _v, c in entries if c),
           "manual": "出库单/发货单/发票等外部单据列无来源，留空手工核对；"
                     "所载信息是否一致、结论手工"}
    for ds, de, bound in ((audit_row - 6, audit_row - 1, audit_row),
                          (6, cutoff_row - 1, cutoff_row)):
        # 下节先填（插行不影响上节行号）
        n = len(entries)
        if n > (de - ds + 1):
            bound = ensure_capacity(wb, ws, ds, de, bound, n)
            de = bound - 1
            if bound == audit_row:
                audit_row = bound
            else:
                cutoff_row = bound
        filled = 0
        for i, (v, cross) in enumerate(entries):
            r = ds + i
            if r > de:
                break
            _safe_set(ws, r, 1, i + 1)
            if v.get("book") and _safe_set(ws, r, date_c, v["book"]):
                ws.cell(row=r, column=date_c).number_format = "yyyy-mm-dd"
            _safe_set(ws, r, vno_c, v["vno"])
            _safe_set(ws, r, amt_c, round(v["amt"], 2))
            if cross_col:
                _safe_set(ws, r, cross_col, "是" if cross else "否")
            filled += 1
        out["section_filled"] = out.get("section_filled", 0) + filled
    return out


def _fill_cutoff(wb, cfg, journal, cutoff):
    sheets = [ws for ws in wb.worksheets if "截止" in ws.title]
    if not sheets:
        return {}
    if journal is None:
        return {"cutoff": {ws.title: "未提供序时账，未填"
                           for ws in sheets}}
    cutoff_date = _parse_cutoff(cutoff)
    stats = {}
    for ws in sheets:
        title = ws.title
        if "存货入库" in title or "存货出库" in title:
            stats[title] = _fill_cutoff_inventory(wb, ws, cfg, journal,
                                                  cutoff_date)
        elif "截止测试(" in title or "截止性测试(" in title:
            stats[title] = _fill_cutoff_two_dir(wb, ws, cfg, journal,
                                                cutoff_date)
        else:
            stats[title] = _fill_cutoff_simple(wb, ws, cfg, journal,
                                               cutoff_date)
    return {"cutoff": stats}


def _fill_checklist_voucher(wb, ws, cfg, plan, header_row):
    sub_row = header_row + 1 if _is_subheader_row(ws, header_row + 1) \
        else None
    cols = _map_voucher_cols(ws, header_row, sub_row)
    data_start = _skip_merged_header_rows(
        ws, (sub_row or header_row) + 1,
        _header_last_col(ws, header_row, *( [sub_row] if sub_row else [])))
    end_row = _stop_row(ws, data_start)
    total_row = end_row if end_row and "合计" in _row_text(ws, end_row) \
        else None
    data_end = (end_row - 1) if end_row else data_start + 20
    side = cfg["dir"]
    if "减少" in ws.title or "贷方发生额" in ws.title:
        side = "credit" if cfg["dir"] == "debit" else "debit"
        plan = _sample_plan(plan["_journal"], cfg, side=side) \
            if plan and "_journal" in plan else plan
    entries = plan["sample"] if plan else []
    n = len(entries)
    truncated = 0
    if n > (data_end - data_start + 1) and end_row:
        # 合计行或审计说明行前插行扩容（合计 SUM 范围由 ensure_capacity 重写）
        end_row = ensure_capacity(wb, ws, data_start, data_end, end_row, n)
        data_end = end_row - 1
    filled = 0
    lost = 0
    amt_formula = False
    for i, v in enumerate(entries):
        r = data_start + i
        if r > data_end:
            truncated += 1
            continue
        amt = _line_amount(v, side)
        nw, aw = _write_voucher_row(ws, r, i + 1, v, cols, side, amt=amt)
        if aw is False:
            amt_formula = True
        if nw:
            filled += 1
        else:
            lost += 1
    left = [k for k in ("核对内容", "检查记录/索引号", "是否跨期",
                        "所载信息是否一致", "结论")
            if k in _row_text(ws, header_row)]
    return {"type": "凭证清单", "filled": filled, "truncated": truncated,
            "lost": lost,
            "left_manual": left or ["核对内容", "检查记录/索引号"],
            "note": ("金额列为数量×单价公式，数量/单价无来源未填"
                     if amt_formula else "")}


def _fill_checklist_post_period(wb, ws, cfg, journal, cutoff_date):
    """期后/日后贷方检查表：截止日后15天内的贷方分录；截止是否适当手工。
    列位按表头写死（通用映射会把“发票日期/入库单日期”误认成凭证日期）。"""
    header_row = _find_row(ws, lambda t, r: "凭证" in t, end=10)
    if header_row is None:
        return "表头未识别，未填"
    sub_row = header_row + 1 if _is_subheader_row(ws, header_row + 1) \
        else None
    if "期后贷方" in ws.title:  # CG1：序号/凭证号/金额/业务内容/对方科目
        cols = {"seq": 1, "vno": 2, "amount": 3, "summary": 4,
                "counterpart": 5}
    else:  # CG3 日后贷方：序号/业务内容/金额/明细账凭证号/日期
        cols = {"seq": 1, "summary": 2, "amount": 3, "vno": 4, "date": 5}
    data_start = _skip_merged_header_rows(
        ws, (sub_row or header_row) + 1,
        _header_last_col(ws, header_row, *( [sub_row] if sub_row else [])))
    end_row = _stop_row(ws, data_start)
    data_end = (end_row - 1) if end_row else data_start + 20
    entries = _cutoff_entries(journal, cfg, cutoff_date,
                              post_only=True, side="credit")
    filled = 0
    lost = 0
    for i, (v, _cross) in enumerate(entries):
        r = data_start + i
        if r > data_end:
            break
        nw, _aw = _write_voucher_row(ws, r, i + 1, v, cols, "credit",
                                     amt=v["amt"])
        filled += 1 if nw else 0
        lost += 0 if nw else 1
    return {"type": "期后/日后贷方", "filled": filled, "lost": lost,
            "window": (f"{cutoff_date + datetime.timedelta(days=1)}"
                       f"~{cutoff_date + datetime.timedelta(days=_CUTOFF_DAYS)}"),
            "left_manual": ["截止是否适当", "购货发票", "入库单",
                            "检查记录/索引号"]}


def _fill_checklist_post_income(wb, ws, cfg, journal, cutoff_date):
    """SX8 合同负债期后结转收入检查表：第一节本期贷方发生额填贷方抽样
    （上限3行，合计公式保留），第二节期后结转填截止日后借方分录。"""
    out = {}
    plan_c = _sample_plan(journal, cfg, side="credit") \
        if journal is not None else None
    sec1 = plan_c["sample"][:3] if plan_c else []
    for i, v in enumerate(sec1):
        r = 7 + i
        if v.get("book"):
            _safe_set(ws, r, 2, v["book"])
            ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
        _safe_set(ws, r, 3, v["vno"])
        _safe_set(ws, r, 4, round(_line_amount(v, "credit"), 2))
    out["section1_credit_sample"] = len(sec1)
    post = _cutoff_entries(journal, cfg, cutoff_date,
                           post_only=True, side="debit") \
        if journal is not None else []
    for i, (v, _c) in enumerate(post[:3]):
        r = 14 + i
        if v.get("book"):
            _safe_set(ws, r, 2, v["book"])
            ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
        _safe_set(ws, r, 3, v["vno"])
        _safe_set(ws, r, 4, round(v["amt"], 2))
    out["section2_post_cutoff"] = min(len(post), 3)
    out["left_manual"] = ["银行进账单", "客户验收单/出库单", "销售发票",
                          "是否已实现销售", "索引号"]
    return out


def _fill_checklist_long_hanging(wb, ws, cfg, balance, journal, cutoff_date):
    """长期挂账检查表（仅 SX8 有可映射表头）：按 FIFO 账龄填 1 年以上
    单位的期末金额与主导账龄段，挂账原因/期后结转/检查记录手工。"""
    if cfg["prefix"] not in _AGING_LABELS:
        return {"filled": 0, "manual": "长期挂账原因需手工判断，未填"}
    units, _method = _aging_units(balance, journal, cfg, cutoff_date)
    rows = []
    for name, u in units.items():
        over = sum(u.get("close_buckets", [0.0] * 7)[2:])
        if over > 0.004:
            dom = max(range(2, 7),
                      key=lambda i: u["close_buckets"][i])
            rows.append((name, over, _AGE_LABELS[dom]))
    rows.sort(key=lambda kv: -kv[1])
    header_row = _find_row(ws, lambda t, r: "单位名称" in t and "期末金额" in t)
    if header_row is None:
        return {"filled": 0, "manual": "表头未识别，未填"}
    data_start = header_row + 1
    end_row = _stop_row(ws, data_start)
    data_end = (end_row - 1) if end_row else data_start + 12
    filled = 0
    for i, (name, amt, age) in enumerate(rows):
        r = data_start + i
        if r > data_end:
            break
        _safe_set(ws, r, 1, i + 1)
        _safe_set(ws, r, 2, name)
        _safe_set(ws, r, 3, round(amt, 2))
        _safe_set(ws, r, 4, age)
        filled += 1
    return {"type": "长期挂账（账龄事实）", "filled": filled,
            "left_manual": ["长期挂账原因", "期后是否结转收入", "检查记录"]}


def _fill_checklists(wb, cfg, balance, journal, cutoff):
    sheets = [ws for ws in wb.worksheets if "检查表" in ws.title]
    if not sheets:
        return {}
    cutoff_date = _parse_cutoff(cutoff)
    plan = _sample_plan(journal, cfg) if journal is not None else None
    if plan is not None:
        plan["_journal"] = journal
    stats = {}
    for ws in sheets:
        title = ws.title
        if "期后结转收入" in title:
            stats[title] = _fill_checklist_post_income(
                wb, ws, cfg, journal, cutoff_date)
            continue
        if "期后贷方" in title or "日后贷方" in title:
            stats[title] = _fill_checklist_post_period(
                wb, ws, cfg, journal, cutoff_date) \
                if journal is not None else \
                {"filled": 0, "manual": "未提供序时账，未填"}
            continue
        header_row = _find_row(ws, lambda t, r: "凭证" in t, end=10)
        if header_row is not None and \
                not any(k in title for k in _CHECK_EXCLUDE):
            if plan is None:
                stats[title] = {"filled": 0,
                                "manual": "未提供序时账，凭证行未填"}
            else:
                stats[title] = _fill_checklist_voucher(
                    wb, ws, cfg, plan, header_row)
        elif "长期挂账" in title:
            stats[title] = _fill_checklist_long_hanging(
                wb, ws, cfg, balance, journal, cutoff_date)
        else:
            stats[title] = {
                "filled": 0,
                "manual": ("全部判断/合同/外部证据项手工；模板检查表中无"
                           "“明细表与审定表核对”判断行可供事实勾选，"
                           "该核对以审定表核对行与填写汇总勾稽为准")}
    return {"checklists": stats}


def _fill_sampling_cutoff_checklists(wb, balance, journal, cfg, cutoff):
    """抽样引导表 + 截止测试 + 检查表（事实性填写）。任一环节出错只记
    入汇总，不让整份底稿填写失败。"""
    out = {}
    for fn in (_fill_sampling, _fill_cutoff, _fill_checklists):
        try:
            if fn is _fill_sampling:
                out.update(fn(wb, cfg, balance, journal, cutoff))
            elif fn is _fill_cutoff:
                out.update(fn(wb, cfg, journal, cutoff))
            else:
                out.update(fn(wb, cfg, balance, journal, cutoff))
        except Exception as e:  # noqa: BLE001 - 单环节失败不阻塞整单
            out.setdefault("sampling_cutoff_checklist_errors", {})[fn.__name__] = str(e)
    return out


# 股利/利息专用明细表（ZJ2/ZJ3）：科目代码按本单位科目表——
# 1131应收股利、1132应收利息、2231应付利息、2232应付股利。
# 主明细表只填 1221/2241，股利利息填各自专用子表，审定表对应行
# 直接拉子表合计；两边科目不重叠，不会重复计数。
def _fill_div_int_sheets(wb, balance, cfg):
    """填 ZJ2/ZJ3 的股利利息专用明细表。返回 {表名: 行数}。"""
    out = {}
    labels = (["客户", "往来单位", "供应商"] if cfg["dir"] == "debit"
              else ["供应商", "往来单位", "客户"])
    for sheet_name, code in cfg.get("extra_sheets", []):
        if sheet_name not in wb.sheetnames:
            out[sheet_name] = "模板无此表"
            continue
        if not balance.has_data([code]):
            continue
        rows = balance.aggregate_aux([code], labels)
        if not rows:
            # 只有一级总额、无往来单位维度时填总额一行
            name = next((n for n, c in balance.top_names.items()
                         if c == code), code)
            rows = [(name, balance.top_amounts([code]))]
        ws = wb[sheet_name]
        layout = detect_layout(ws)
        if layout is None:
            out[sheet_name] = "布局未识别，未填"
            continue
        res = fill_free_detail(wb, ws, layout, rows, cfg["dir"])
        _repair_detail_total(ws, layout, res["total_row"], res["rows"])
        if sheet_name == "应收股利明细表":
            # 模板缺陷：期末审定数列 O 误写 =SUM(K:N)，把期末账面余额
            # 与期末未审数重复相加（审定表核对列差 -14000 的原因）；
            # 改为 =期末未审数+审计调整，与应收利息明细表 P 列一致
            from openpyxl.utils import get_column_letter
            o_col = None
            for hr in (layout["header_row"], layout["header_row"] + 1):
                for col in range(1, (ws.max_column or 20) + 1):
                    v = ws.cell(row=hr, column=col).value
                    if isinstance(v, str) and "期末审定数" in v:
                        o_col = col
                if o_col:
                    break
            if o_col:
                m_col = o_col - 2  # 期末未审数列
                n_col = o_col - 1  # 审计调整列
                ml = get_column_letter(m_col)
                nl = get_column_letter(n_col)
                for r in range(layout["data_start"], res["total_row"]):
                    cell = ws.cell(row=r, column=o_col)
                    if _is_formula(cell) and "SUM(" in cell.value:
                        cell.value = f"={ml}{r}+{nl}{r}"
        out[sheet_name] = res["rows"]
    return out


def fill_generic(balance, cfg, template, out_path, company, cutoff, journal=None):
    wb = load_workbook(template)
    set_header(wb, company, cutoff)
    ws = _pick_sheet(wb, cfg.get("sheet"))
    if ws is None:
        raise ValueError("未找到明细表")
    layout = detect_layout(ws)
    if layout is None:
        raise ValueError(f"明细表布局未识别: {ws.title}")
    rows = _rows_for(balance, cfg)
    pnl = cfg["type"].startswith("pnl")
    if cfg["type"] in ("free", "pnl-free"):
        # 固定项目名预填但可覆盖的损益表也走 free（名称列B）
        result = fill_free_detail(wb, ws, layout, rows, cfg["dir"], pnl=pnl)
        _repair_detail_total(ws, layout, result["total_row"], result["rows"])
    else:  # fixed / pnl-fixed
        by_name = {}
        for name, a in rows:
            by_name[_norm_name(name)] = a
        # 一级科目名也作为可匹配名
        for code in cfg["codes"]:
            for n, c in balance.top_names.items():
                if c == code:
                    by_name.setdefault(_norm_name(n), balance.top[code])
        result = fill_fixed_project(wb, ws, layout, by_name, cfg["dir"],
                                    cfg.get("aliases"), pnl=pnl)
        if result["rows"] == 0 and balance.has_data(cfg["codes"]):
            _write_amounts(ws, layout["data_start"], layout["cols"],
                           _directed(balance.top_amounts(cfg["codes"]),
                                     cfg["dir"], pnl), pnl=pnl,
                           swap=bool(layout["cols"].get("dc"))
                           and cfg["dir"] == "credit")
            result["rows"] = 1
            result["leftover_balance_names"] = []  # 已填总额，勿再填其他行双计
            result["note"] = (cfg.get("note", "") +
                              " 项目名未匹配，一级科目总额填首行，请拆分").strip()
        # 未匹配差额进“其他”行: 一级总额-已填行, 不能汇总未用名称
        # (含父子层级会重复计数, GX1/SX9 教训)
        if result["leftover_balance_names"] and result["rows"]:
            top_d = _directed(balance.top_amounts(cfg["codes"]),
                              cfg["dir"], pnl)
            written = result.get("written_directed", {})
            agg = {k: top_d.get(k, 0.0) - written.get(k, 0.0)
                   for k in ("open", "inc", "dec", "close")}
            cols = layout["cols"]
            for r in range(layout["data_start"], layout["data_end"] + 1):
                raw = ws.cell(row=r, column=cols["name"]).value
                if isinstance(raw, str) and _norm_name(raw) in (
                        "其他", "十一其他", "其他项目", "……", "…", "……"):
                    if ws.cell(row=r, column=cols.get("open", 2)).value in (None, "", 0):
                        _write_amounts(ws, r, cols, agg, pnl=pnl,
                                       swap=bool(cols.get("dc"))
                                       and cfg["dir"] == "credit")
                        result["leftover_to_other"] = True
                    break
    if cfg["prefix"] == "SX13":
        # 审定表按明细 C 列披露项目 SUMIFS 汇总：必须填 C 列；
        # 合计公式 SUM(B6:B11) 截断项目行 12-15，一并修正
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            items = [str(audit.cell(row=r, column=1).value).strip()
                     for r in range(6, 16)
                     if isinstance(audit.cell(row=r, column=1).value, str)]
            for r in range(layout["data_start"], layout["data_end"] + 1):
                name = str(ws.cell(row=r, column=layout["cols"]["name"]).value or "")
                if not name:
                    continue
                match = next((it for it in items
                              if it and (it in name or name in it)), "其他")
                _safe_set(ws, r, 3, match)
            for col in range(2, 7):
                cell = audit.cell(row=17, column=col)
                if _is_formula(cell):
                    from openpyxl.utils import get_column_letter
                    L = get_column_letter(col)
                    cell.value = f"=SUM({L}6:{L}15)"
    if cfg["prefix"] == "SX12":
        # 核对行引用明细 B20（本期账面）应为 D20（本期未审）
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            for row in audit.iter_rows(min_row=1, max_row=30):
                for cell in row:
                    if _is_formula(cell) and "明细表!B" in cell.value:
                        cell.value = cell.value.replace("明细表!B", "明细表!D")
    if cfg["prefix"] == "SX1":
        for r in range(layout["data_start"],
                       layout["data_start"] + result.get("rows", 0)):
            if ws.cell(row=r, column=4).value in (None, ""):
                _safe_set(ws, r, 4, "银行承兑汇票")
        # 审定表 SUMIF 求和区域模板 #REF!：按审计调整符号拆借/贷重写
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            d = "应收票据明细表"
            audit["C6"] = f'=SUMIFS({d}!$T$9:$T$29,{d}!$D$9:$D$29,"银行承兑汇票",{d}!$T$9:$T$29,">0")'
            audit["D6"] = f'=-SUMIFS({d}!$T$9:$T$29,{d}!$D$9:$D$29,"银行承兑汇票",{d}!$T$9:$T$29,"<0")'
            audit["C7"] = f'=SUMIFS({d}!$T$9:$T$29,{d}!$D$9:$D$29,"商业承兑汇票",{d}!$T$9:$T$29,">0")'
            audit["D7"] = f'=-SUMIFS({d}!$T$9:$T$29,{d}!$D$9:$D$29,"商业承兑汇票",{d}!$T$9:$T$29,"<0")'
            b = "应收票据坏账准备明细表"
            audit["D8"] = f'=SUMIFS({b}!$P$8:$P$18,{b}!$B$8:$B$18,"银行承兑汇票",{b}!$P$8:$P$18,">0")'
            audit["C8"] = f'=-SUMIFS({b}!$P$8:$P$18,{b}!$B$8:$B$18,"银行承兑汇票",{b}!$P$8:$P$18,"<0")'
            audit["D9"] = f'=SUMIFS({b}!$P$8:$P$18,{b}!$B$8:$B$18,"商业承兑汇票",{b}!$P$8:$P$18,">0")'
            audit["C9"] = f'=-SUMIFS({b}!$P$8:$P$18,{b}!$B$8:$B$18,"商业承兑汇票",{b}!$P$8:$P$18,"<0")'
    if cfg["prefix"] in ("CZ1", "CZ6"):
        # 审定表按担保方式 SUMIFS：默认填信用借款，拆分手工
        for r in range(layout["data_start"],
                       layout["data_start"] + result.get("rows", 0)):
            for col in range(1, (ws.max_column or 20) + 1):
                hdr = ws.cell(row=layout["header_row"], column=col).value
                if isinstance(hdr, str) and ("担保" in hdr or "借款条件" in hdr):
                    if ws.cell(row=r, column=col).value in (None, ""):
                        _safe_set(ws, r, col, "信用借款")
        result["note"] = (cfg.get("note", "") +
                          " 担保方式默认信用借款，请按合同拆分").strip()
    if cfg["prefix"] == "SX8":
        # 明细D列项目分类与审定表项目名对齐，SUMIF才能汇总
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            if not audit["A6"].value:
                audit["A6"] = "合同负债"
            for r in range(layout["data_start"],
                           layout["data_start"] + result.get("rows", 0)):
                _safe_set(ws, r, 4, audit["A6"].value)
            # 模板缺陷：审定表SUMIF条件误写为$A$6:$A$11区域（B6还有
            # _xlfn.SINGLE数组公式），逐行重写为$A行
            d_start = layout["data_start"]
            d_end = d_start + max(result.get("rows", 1), 1) - 1
            # 模板缺陷：部分明细行期末审定数T误写=SUM(P:S)重复计期末余额，
            # 统一为=SUM(R:S)（期末未审+审计调整）
            for r in range(d_start, d_end + 1):
                _safe_set(ws, r, 20, f"=SUM(R{r}:S{r})", overwrite_formula=True)
                # 年初审定数I模板末行误写=SUM(E:H)重复计年初余额
                _safe_set(ws, r, 9, f"=SUM(G{r}:H{r})", overwrite_formula=True)
            for r in range(6, 12):
                audit.cell(row=r, column=2).value = (
                    f"=SUMIF('{ws.title}'!$D${d_start}:$D${d_end},$A{r},"
                    f"'{ws.title}'!$R${d_start}:$R${d_end})")
                audit.cell(row=r, column=6).value = (
                    f"=SUMIF('{ws.title}'!$D${d_start}:$D${d_end},$A{r},"
                    f"'{ws.title}'!$I${d_start}:$I${d_end})")
    if cfg["prefix"] in ("ZJ2", "ZJ3"):
        # 股利/利息专用明细表（审定表对应行拉子表合计）
        result.update(_fill_div_int_sheets(wb, balance, cfg))
    _fix_audit_sheet(wb, cfg)
    result.update(fill_disclosure(wb, balance, cfg))
    result.update(fill_monthly_analysis(wb, journal, balance, cfg))
    result.update(fill_aging_top10_confirmation(wb, balance, journal,
                                                cfg, cutoff))
    result.update(_fill_sampling_cutoff_checklists(wb, balance, journal,
                                                   cfg, cutoff))
    _save(wb, out_path)
    result["sheet"] = ws.title
    if cfg.get("note"):
        result["note"] = cfg["note"]
    return result


# ---------------------------------------------------------------- 特殊模板
def _fill_cells(ws, mapping):
    for cell, value in mapping.items():
        ws[cell] = round(value, 2) if isinstance(value, (int, float)) else value


def fill_special(balance, cfg, template, out_path, company, cutoff, journal=None):
    prefix = cfg["prefix"]
    wb = load_workbook(template)
    set_header(wb, company, cutoff)
    top = lambda codes: balance.top_amounts(codes)
    result = {"rows": 0}
    if prefix == "CG2":
        # 非关联方段 23-33 按票据种类（明细科目）填，审定表B/F直写
        ws = wb["应付票据明细表"]
        rows = balance.aggregate_sub(["2201"]) or _rows_for(balance, cfg)
        total_row = ensure_capacity(wb, ws, 23, 33, 34, len(rows))
        # ensure_capacity 已修正34行SUM范围与审定表引用中的34? 合计35引用需手动
        for i, (name, a) in enumerate(rows):
            r = 23 + i
            d = _directed(a, "credit")
            ws.cell(row=r, column=2).value = name
            ws.cell(row=r, column=4).value = name
            _write_amounts(ws, r, {"open": 7, "inc": 12, "dec": 13}, d)
        # 审定表按种类直写
        audit = wb["应付票据审定表"]
        matched = False
        for row_idx, key in ((6, "银行承兑"), (7, "商业承兑")):
            match = [a for n, a in rows if key in n]
            if match:
                matched = True
                d = _directed(match[0], "credit")
                audit.cell(row=row_idx, column=2).value = round(d["close"], 2)
                audit.cell(row=row_idx, column=6).value = round(d["open"], 2)
        if not matched:
            d = _directed(top(["2201"]), "credit")
            audit.cell(row=6, column=2).value = round(d["close"], 2)
            audit.cell(row=6, column=6).value = round(d["open"], 2)
        result = {"rows": len(rows), "total_row": total_row + 1}
    elif prefix == "SC1-00":
        ws = wb["存货及存货跌价准备明细表"]
        row_codes = {9: ["1401", "1402"], 10: ["1403"], 13: ["1409"],
                     15: ["1404", "1407"], 16: ["1410"], 17: ["1406"],
                     18: ["5001", "5051"], 20: ["5401", "5451"]}
        filled = 0
        for r, codes in row_codes.items():
            if balance.has_data(codes):
                _write_amounts(ws, r, {"open": 2, "inc": 7, "dec": 8},
                               _directed(top(codes), "debit"))
                filled += 1
        # 名称匹配行：材料成本差异/包装物/自制半成品/商品进销差价
        subs = {}
        for code in cfg["codes"]:
            for name, a in balance.aggregate_sub([code]):
                subs[_norm_name(name)] = a
        for r, keys in ((11, ["材料成本差异"]), (12, ["包装物"]),
                        (14, ["自制半成品", "半成品"]),
                        (19, ["商品进销差价"])):
            for k in keys:
                if _norm_name(k) in subs:
                    _write_amounts(ws, r, {"open": 2, "inc": 7, "dec": 8},
                                   _directed(subs[_norm_name(k)], "debit"))
                    filled += 1
                    break
        # 跌价准备段 28-41：1471 无分类时全额填41行
        if balance.has_data(["1471"]):
            _write_amounts(ws, 41, {"open": 2, "inc": 7, "dec": 8},
                           _directed(top(["1471"]), "credit"))
            result["note"] = "存货跌价准备未分类，全额填末行，请按类别拆分"
        result["rows"] = filled
    elif prefix == "CZ20":
        # 固定结构: 利息费用(8-10)/减利息收入(12)/汇兑损失13/收益14/手续费15/其他16
        # 合计17 = 利息费用-利息收入+汇兑净+手续费+其他, 须与6603借方累计勾稽
        ws = wb["财务费用明细表"]
        rows = balance.aggregate_sub(["6603"])
        total = top(["6603"]).get("ytd_d", 0.0)
        interest_exp = interest_inc = fee = fx = 0.0
        for name, a in rows:
            amt = a.get("ytd_d", 0.0)
            if "利息收入" in name:
                interest_inc += -amt
            elif "手续费" in name:
                fee += amt
            elif "汇兑" in name:
                fx += amt
            elif "利息" in name:
                interest_exp += amt
        other = total - (interest_exp - interest_inc + fx + fee)
        _fill_cells(ws, {
            "B8": interest_exp,          # 金融机构贷款利息费用(拆分手工)
            "B12": interest_inc,         # 银行存款利息收入
            "B13": fx if fx > 0 else 0,  # 汇兑损失
            "B14": -fx if fx < 0 else 0,  # 汇兑收益
            "B15": fee,                  # 金融机构手续费
            "B16": other,                # 其他(差额, 保证合计勾稽)
        })
        result = {"rows": 6, "sheet": ws.title,
                  "note": "利息费用拆分（金融机构/其他单位/贴现）手工；其他为差额"}
    elif prefix == "TZ6":
        # 成本法段行10-15：A名称 D年初投资成本 N本期增加 T本期减少
        ws = wb["长期股权投资及减值准备明细表"]
        rows = balance.aggregate_sub(["1511"]) or _rows_for(balance, cfg)
        if len(rows) > 6:
            agg = {}
            for _, a in rows[5:]:
                for k, v in a.items():
                    agg[k] = agg.get(k, 0.0) + v
            rows = rows[:5] + [("其他", agg)]
        for i, (name, a) in enumerate(rows):
            r = 10 + i
            ws.cell(row=r, column=1).value = name
            ws.cell(row=r, column=4).value = round(a.get("open_net_d", 0.0), 2)
            ws.cell(row=r, column=14).value = round(a.get("ytd_d", 0.0), 2)
            ws.cell(row=r, column=20).value = round(a.get("ytd_c", 0.0), 2)
        audit = wb["长期股权投资审定表"]
        tot = top(["1511"])
        audit["B6"] = round(tot.get("close_net_d", 0.0), 2)
        audit["F6"] = round(tot.get("open_net_d", 0.0), 2)
        result = {"rows": len(rows), "sheet": ws.title,
                  "note": "默认全填成本法段，权益法/减值拆分手工"}
    elif prefix == "ZJ4":
        # 新模板: 明细表固定53行 B=tb披露项 C=明细项目(带编码) D=本期账面
        # 按成本项目/明细名称匹配填 D, 不改 B/C; 未匹配进空白行, 差额进其他
        ws = wb["管理费用明细表"]
        rows = _rows_for(balance, cfg)
        total = top(["6602"]).get("ytd_d", 0.0)
        tpl = []
        for r in range(8, 62):
            b = ws.cell(row=r, column=2).value
            c = ws.cell(row=r, column=3).value
            cname = re.sub(r"^[\d.]+", "", str(c)).strip() if c else ""
            tpl.append((r, str(b or "").strip(), cname))
        filled = 0
        used_rows = set()
        leftover = []
        for name, a in rows:
            amt = a.get("ytd_d", 0.0)
            key = _norm_name(name)
            hit = None
            for r, b, cname in tpl:
                if r in used_rows or not cname:
                    continue
                if _norm_name(cname) == key or _norm_name(b) == key:
                    hit = r
                    break
            if hit is None:
                for r, b, cname in tpl:
                    if r in used_rows or not cname:
                        continue
                    cn = _norm_name(cname)
                    if cn and (cn in key or key in cn):
                        hit = r
                        break
            if hit is None:
                leftover.append((name, amt))
                continue
            ws.cell(row=hit, column=4).value = round(amt, 2)
            used_rows.add(hit)
            filled += 1
        # 未匹配: 先填空白行(写名称), 溢出并入"其他"行
        blank_rows = [r for r, b, cname in tpl if not cname and r not in used_rows]
        other_rows = [r for r, b, cname in tpl
                      if cname == "其他" and r not in used_rows]
        for name, amt in leftover:
            if blank_rows:
                r = blank_rows.pop(0)
                ws.cell(row=r, column=2).value = "其他支出"
                ws.cell(row=r, column=3).value = name
                ws.cell(row=r, column=4).value = round(amt, 2)
                if ws.cell(row=r, column=6).value in (None, ""):
                    ws.cell(row=r, column=6).value = f"=D{r}+E{r}"
                if ws.cell(row=r, column=8).value in (None, ""):
                    ws.cell(row=r, column=8).value = f"=F{r}+G{r}"
                used_rows.add(r)
                filled += 1
            elif other_rows:
                r = other_rows[0]
                cur = ws.cell(row=r, column=4).value or 0
                ws.cell(row=r, column=4).value = round(cur + amt, 2)
                used_rows.add(r)
        # 差额进其他行保证合计勾稽
        written = sum(ws.cell(row=r, column=4).value or 0
                      for r in range(8, 62)
                      if isinstance(ws.cell(row=r, column=4).value, (int, float)))
        diff = round(total - written, 2)
        if abs(diff) > 0.01:
            target = (other_rows[0] if other_rows else
                      next((r for r, b, cname in tpl if cname == "其他"), 59))
            cur = ws.cell(row=target, column=4).value or 0
            ws.cell(row=target, column=4).value = round(cur + diff, 2)
        # 披露表按 tb披露项 SUMIF 明细审定数 H 列
        if "披露表" in wb.sheetnames:
            disc = wb["披露表"]
            for r in range(4, 27):
                label = disc.cell(row=r, column=1).value
                if not isinstance(label, str) or not label.strip():
                    continue
                if disc.cell(row=r, column=2).value not in (None, ""):
                    continue
                if label.strip() == "合计":
                    disc.cell(row=r, column=2).value = "=SUM(B4:B25)"
                else:
                    disc.cell(row=r, column=2).value = (
                        f"=SUMIF(管理费用明细表!$B$8:$B$61,A{r},"
                        f"管理费用明细表!$H$8:$H$61)")
        result = {"rows": filled, "sheet": ws.title,
                  "note": "按成本项目名称匹配固定明细行，未匹配进空白/其他行"}
    elif prefix == "ZJ5":
        # 新模板: 明细 B8-B11 固定项目, J=本期账面; 审定 B/F 引明细 L/S
        ws = wb["其他收益明细表"]
        rows = _rows_for(balance, cfg)
        total = top(["6117"]).get("ytd_c", 0.0)
        keywords = [(8, ["政府补助", "补助"]), (9, ["债务重组"]),
                    (10, ["增值税加计", "加计抵减"]),
                    (11, ["个人所得税", "手续费返还"])]
        buckets = {}
        leftover = []
        for name, a in rows:
            amt = a.get("ytd_c", 0.0)
            hit = next((r for r, kws in keywords
                        if any(kw in name for kw in kws)), None)
            if hit:
                buckets[hit] = buckets.get(hit, 0.0) + amt
            else:
                leftover.append((name, amt))
        filled = 0
        for r, amt in buckets.items():
            ws.cell(row=r, column=10).value = round(amt, 2)
            filled += 1
        blank = [r for r in range(12, 19)
                 if not ws.cell(row=r, column=2).value]
        for name, amt in leftover:
            if blank:
                r = blank.pop(0)
                ws.cell(row=r, column=2).value = name
                ws.cell(row=r, column=10).value = round(amt, 2)
                filled += 1
            else:
                cur = ws.cell(row=8, column=10).value or 0
                ws.cell(row=8, column=10).value = round(cur + amt, 2)
        written = sum(ws.cell(row=r, column=10).value or 0
                      for r in range(8, 19)
                      if isinstance(ws.cell(row=r, column=10).value, (int, float)))
        diff = round(total - written, 2)
        if abs(diff) > 0.01:
            cur = ws.cell(row=8, column=10).value or 0
            ws.cell(row=8, column=10).value = round(cur + diff, 2)
        audit = wb["其他收益审定表"]
        for i, r in enumerate(range(8, 12)):
            ar = 6 + i
            if audit.cell(row=ar, column=2).value in (None, ""):
                audit.cell(row=ar, column=2).value = f"=其他收益明细表!L{r}"
            if audit.cell(row=ar, column=6).value in (None, ""):
                audit.cell(row=ar, column=6).value = f"=其他收益明细表!S{r}"
        result = {"rows": filled, "sheet": ws.title,
                  "note": "按关键词归入固定项目，未匹配进空白行"}
    elif prefix in ("ZJ6", "ZJ7", "SX14", "GZ16"):
        # 固定项目明细表: 审定表逐行拉明细E列, 不能插行/改名;
        # 按关键词把明细科目归入模板项目, 其余进"其他"行保证勾稽
        ws = _pick_sheet(wb, cfg.get("sheet"))
        keywords = {
            "ZJ6": [("固定资产报废", ["报废", "处置利得"]),
                    ("政府补助", ["政府补助", "补助"]),
                    ("拆迁赔偿", ["拆迁", "损坏赔偿", "赔偿"]),
                    ("盘盈", ["盘盈"]),
                    ("违约金", ["违约", "罚款"]),
                    ("无须支付", ["无须支付", "无需支付", "无法支付"]),
                    ("捐赠", ["捐赠"])],
            "ZJ7": [("在建工程毁损", ["在建工程"]),
                    ("固定资产报废", ["报废", "毁损"]),
                    ("捐赠", ["捐赠"]), ("赔偿", ["赔偿", "罚款", "违约"]),
                    ("非常损失", ["非常", "灾害"]),
                    ("盘亏", ["盘亏"])],
            "SX14": [("应收票据", ["应收票据"]), ("应收账款", ["应收账款"]),
                     ("其他应收款", ["其他应收款"]),
                     ("其他债权投资", ["其他债权"]),
                     ("债权投资", ["债权投资"]),
                     ("长期应收款", ["长期应收款"]),
                     ("财务担保", ["担保"])],
            "GZ16": [("持有待售", ["持有待售"]),
                     ("非货币性", ["非货币"]),
                     ("处置", ["处置", "固定资产", "无形资产", "在建工程"])],
        }[prefix]
        # 模板项目行: B列有项目名、C列为输入格
        proj_rows = []
        for r in range(1, min(ws.max_row, 40) + 1):
            name = ws.cell(row=r, column=2).value
            if isinstance(name, str) and name.strip() and \
                    name.strip() not in ("项目", "明细项目", "合计"):
                proj_rows.append((r, name.strip()))
        rows = _rows_for(balance, cfg)
        side = "ytd_c" if cfg["dir"] == "credit" else "ytd_d"
        total = top(cfg["codes"]).get(side, 0.0)
        buckets = {}
        other_amt = 0.0
        for name, a in rows:
            amt = a.get(side, 0.0)
            hit = next((k for k, kws in keywords
                        if any(kw in name for kw in kws)), None)
            if hit:
                buckets[hit] = buckets.get(hit, 0.0) + amt
            else:
                other_amt += amt
        # 差额也进其他, 合计与一级科目勾稽
        other_amt += total - (sum(buckets.values()) + other_amt)
        filled = 0
        other_row = None
        for r, pname in proj_rows:
            cell = ws.cell(row=r, column=3)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue  # 父行合计公式，不覆盖、不消费 bucket
            if pname in ("其他", "……", "..."):
                other_row = r
                continue
            hit = next((k for k, kws in keywords
                        if k in pname or any(kw in pname for kw in kws)), None)
            if hit and hit in buckets:
                ws.cell(row=r, column=3).value = round(buckets.pop(hit), 2)
                filled += 1
        if other_row is not None:
            ws.cell(row=other_row, column=3).value = round(
                other_amt + sum(buckets.values()), 2)
            filled += 1
        # 修明细合计行: 空格补SUM, 范围不一致的按众数范围统一
        for r in range(1, min(ws.max_row, 40) + 1):
            if str(ws.cell(row=r, column=1).value or "").strip() != "合计":
                continue
            ranges = []
            for c in range(3, 13):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str):
                    m = re.match(r"=SUM\([A-Z]+(\d+):[A-Z]+(\d+)\)", v)
                    if m:
                        ranges.append((int(m.group(1)), int(m.group(2))))
            if ranges:
                from collections import Counter
                lo, hi = Counter(ranges).most_common(1)[0][0]
                first_data = min(
                    (r for r, _ in proj_rows
                     if not (isinstance(ws.cell(row=r, column=3).value, str)
                             and ws.cell(row=r, column=3).value.startswith("="))),
                    default=lo)
                lo = min(lo, first_data)
                for c in range(3, 13):
                    col = get_column_letter(c)
                    cell = ws.cell(row=r, column=c)
                    if cell.value in (None, "") or (
                            isinstance(cell.value, str)
                            and cell.value.startswith("=SUM(")):
                        cell.value = f"=SUM({col}{lo}:{col}{hi})"
            break
        result = {"rows": filled, "sheet": ws.title,
                  "note": "按关键词归入模板固定项目，未匹配进其他行，请复核分类"}
    elif prefix in ("SC2", "SX11"):
        ws = _pick_sheet(wb, "明细表")
        # 明细表行8主营/行9其他：B收入账面，G成本账面
        main_rev = top(["6001", "6002"])
        other_rev = top(["6051"])
        main_cost = top(["6401", "6402"]) if prefix == "SX11" else top(["6401"])
        other_cost = top(["6402"]) if prefix == "SC2" else {}
        _fill_cells(ws, {
            "B8": main_rev.get("ytd_c", 0),
            "G8": main_cost.get("ytd_d", 0),
            "B9": other_rev.get("ytd_c", 0),
            "G9": other_cost.get("ytd_d", 0),
        })
        result = {"rows": 2, "note": "上期数手工；主营/其他拆分按科目代码"}
    elif prefix == "SC1-01":
        ws = wb["原材料进销存明细表"]
        rows = _rows_for(balance, cfg)
        total_row = ensure_capacity(wb, ws, 6, 20, 21, len(rows))
        for i, (name, a) in enumerate(rows):
            r = 6 + i
            d = _directed(a, "debit")
            ws.cell(row=r, column=2).value = name
            ws.cell(row=r, column=6).value = round(d["open"], 2)   # F期初金额
            ws.cell(row=r, column=8).value = round(d["inc"], 2)    # H购进
            ws.cell(row=r, column=10).value = round(d["dec"], 2)   # J发出
            ws.cell(row=r, column=12).value = 0                    # L出售
        result = {"rows": len(rows), "total_row": total_row}
    elif prefix == "SC1-06":
        ws = wb["合同履约成本明细表"]
        rows = _rows_for(balance, cfg)
        total_row = ensure_capacity(wb, ws, 5, 17, 18, len(rows))
        for i, (name, a) in enumerate(rows):
            r = 5 + i
            d = _directed(a, "debit")
            ws.cell(row=r, column=1).value = name
            ws.cell(row=r, column=3).value = round(d["inc"], 2)    # C本期发生
            ws.cell(row=r, column=7).value = round(d["close"], 2)  # G账面原值(净额占位)
            ws.cell(row=r, column=8).value = 0
            ws.cell(row=r, column=9).value = 0
        _repair_detail_total(ws, {"data_start": 5}, total_row, len(rows))
        result = {"rows": len(rows), "total_row": total_row,
                  "note": cfg.get("note")}
    elif prefix == "SC1-07":
        ws = wb["合同履约成本明细表"]
        rows = _rows_for(balance, cfg)
        total_row = ensure_capacity(wb, ws, 5, 17, 18, len(rows))
        for i, (name, a) in enumerate(rows):
            r = 5 + i
            d = _directed(a, "debit")
            ws.cell(row=r, column=1).value = i + 1
            ws.cell(row=r, column=2).value = name
            _write_amounts(ws, r, {"open": 5, "inc": 6, "dec": 7}, d)
        result = {"rows": len(rows), "total_row": total_row}
    elif prefix == "GZ8":
        ws = wb["使用权资产明细表"]
        # 矩阵表：类别为列，总额填B列首个类别，行9期初/11新增/15减少子行
        seg = [(9, 11, 16, ["1625"], "debit"),
               (20, 22, 25, ["1626"], "credit"),
               (29, 31, 34, ["1627"], "credit")]
        filled = 0
        for open_r, inc_r, dec_r, codes, direction in seg:
            if balance.has_data(codes):
                d = _directed(top(codes), direction)
                _fill_cells(ws, {f"B{open_r}": d["open"],
                                 f"B{inc_r}": d["inc"],
                                 f"B{dec_r}": d["dec"]})
                for rr, val in ((open_r, d["open"]), (inc_r, d["inc"]),
                                (dec_r, d["dec"])):
                    g = ws.cell(row=rr, column=7)
                    if not (isinstance(g.value, str)
                            and g.value.startswith("=")):
                        g.value = round(val, 2)
                filled += 1
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            # 审定表 B/F 手工行按段填明细合计引用（原值/折旧/减值）
            for cell, ref in (("B6", "G18"), ("B7", "G27"), ("B8", "G36"),
                              ("F6", "G9"), ("F7", "G20"), ("F8", "G29")):
                if audit[cell].value in (None, ""):
                    audit[cell] = f"='{ws.title}'!{ref}"
        result = {"rows": filled, "sheet": ws.title,
                  "note": "按资产类别拆分手工（总额填首个类别列）"}
    elif prefix in ("GZ3", "GZ4", "GZ9"):
        # 原价/累计折旧摊销/减值三段固定类别表：按段填一级科目总额到首个类别行
        ws = _pick_sheet(wb, cfg.get("sheet"))
        layout = detect_layout(ws)
        if layout is None and prefix == "GZ3":
            layout = {"header_row": 8, "data_start": 9, "data_end": 24,
                      "total_row": 25,
                      "cols": {"name": 1, "open": 2, "inc": 7, "dec": 8}}
        if layout is None:
            raise ValueError(f"明细表布局未识别: {ws.title}")
        # 找三段标题行
        segments = []
        for r in range(layout["data_start"], min(ws.max_row, 60) + 1):
            v = ws.cell(row=r, column=layout["cols"]["name"]).value
            if isinstance(v, str) and any(k in v for k in
                    ("原价", "账面原值", "累计折旧", "累计摊销", "减值准备")):
                segments.append((r, v))
        code_map = {
            "GZ3": [("原", ["1521"], "debit"), ("折旧", ["1522"], "credit"),
                    ("摊销", ["1522"], "credit"), ("减值", ["1523"], "credit")],
            "GZ4": [("原", ["1601"], "debit"), ("折旧", ["1602"], "credit"),
                    ("减值", ["1603"], "credit")],
            "GZ8": [("原", ["1625"], "debit"), ("折旧", ["1626"], "credit"),
                    ("减值", ["1627"], "credit")],
            "GZ9": [("原", ["1701", "1705"], "debit"),
                    ("摊销", ["1702", "1706"], "credit"),
                    ("减值", ["1703", "1707"], "credit")],
        }[prefix]
        filled = 0
        used_codes = set()
        for idx, (r, title) in enumerate(segments):
            for key, codes, direction in code_map:
                if key in title and not any(c in used_codes for c in codes):
                    # 段内第一个类别行（标题下一行，若为合计行则再下一行）
                    target = r + 1
                    for rr in range(r + 1, min(r + 12, ws.max_row) + 1):
                        v = ws.cell(row=rr,
                                    column=layout["cols"]["name"]).value
                        if isinstance(v, str) and _norm_name(v) == "其他":
                            target = rr
                            break
                        if isinstance(v, str) and "合计" in v and rr > r + 1:
                            break
                    if balance.has_data(codes):
                        _write_amounts(ws, target, layout["cols"],
                                       _directed(top(codes), direction))
                        filled += 1
                    used_codes.update(codes)
                    break
        # 审定表手工 B/F 行：按段标题找首个手工行填段总额
        audit = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit is not None:
            used = set()
            for r in range(5, min(audit.max_row or 40, 45) + 1):
                a = audit.cell(row=r, column=1).value
                if not isinstance(a, str):
                    continue
                for key, codes, direction in code_map:
                    if key in a and "合计" in a and key not in used:
                        # 合计行下一行即首个类别手工行
                        d = _directed(top(codes), direction)
                        if audit.cell(row=r + 1, column=2).value in (None, ""):
                            audit.cell(row=r + 1, column=2).value = round(d["close"], 2)
                        if audit.cell(row=r + 1, column=6).value in (None, ""):
                            audit.cell(row=r + 1, column=6).value = round(d["open"], 2)
                        used.add(key)
        result = {"rows": filled, "sheet": ws.title,
                  "note": "按资产类别拆分需手工（总额填入首个类别行）"}
    elif prefix == "CZ19":
        ws = wb["明细表"]
        open_c = -top(["4104"]).get("open_net_d", 0.0)
        profit = -top(["4103"]).get("close_net_d", 0.0)
        # 期末未分配利润 = 利润分配 + 本年利润(未结转时)
        close_c = -top(["4104", "4103"]).get("close_net_d", 0.0)
        decrease = open_c + profit - close_c
        _fill_cells(ws, {"C8": open_c, "C16": profit, "C24": decrease})
        audit = wb["未分配利润审定表"]
        audit["B6"] = round(open_c, 2)
        audit["B7"] = round(profit, 2)
        audit["B8"] = round(decrease, 2)
        audit["F6"] = round(open_c, 2)
        result = {"rows": 3, "note": "本期减少全额填其他减少，提取盈余公积/股利拆分手工"}
    else:
        raise ValueError(f"未实现特殊模板 {prefix}")
    if prefix not in ("CG2", "CZ19"):
        _fix_audit_sheet(wb, cfg)
    result.update(fill_disclosure(wb, balance, cfg))
    if prefix == "CZ19" and "披露表" in wb.sheetnames:
        disc = wb["披露表"]
        for r in range(1, 25):
            a = disc.cell(row=r, column=1).value
            if isinstance(a, str) and a.strip() == "期末未分配利润":
                disc.cell(row=r, column=2).value = "='未分配利润审定表'!E13"
    result.update(fill_monthly_analysis(wb, journal, balance, cfg))
    result.update(fill_aging_top10_confirmation(wb, balance, journal,
                                                cfg, cutoff))
    result.update(_fill_sampling_cutoff_checklists(wb, balance, journal,
                                                   cfg, cutoff))
    _save(wb, out_path)
    if cfg.get("note") and "note" not in result:
        result["note"] = cfg["note"]
    return result


# ---------------------------------------------------------------- 披露表
_DISC_ALIASES = {
    "库存现金": "现金", "现金": "库存现金",
    "手续费支出": "金融机构手续费", "金融机构手续费": "手续费支出",
    "其他支出": "其他", "其他": "其他支出",
    "利息费用": "利息支出", "利息支出": "利息费用",
    "主营业务": "主营业务收入", "其他业务": "其他业务收入",
    "股份总数": "实收资本", "股本": "实收资本",
    "固定资产": "账面价值", "无形资产": "账面价值",
    "存货": "存货余额", "存货余额": "合计",
    "应收账款": "账面价值", "其他应收款": "账面价值",
    "坏账准备": "坏账准备", "减坏账准备": "坏账准备",
    "减跌价准备": "跌价准备", "跌价准备": "存货跌价准备",
    "期末未分配利润": "未分配利润",
    "调整前上期末未分配利润": "未分配利润",
    "调整后期初未分配利润": "未分配利润",
    "加本期归属于母公司股东的净利润": "本年利润",
    "减提取法定盈余公积": "盈余公积",
}
_DISC_SKIP = ("年以内", "年以上", "至", "个月", "逾期", "关联方", "担保",
              "受限", "产权证书", "闲置", "租出", "减值测试", "数据资源",
              "单位名称", "借款单位", "债权单位", "被投资单位", "前五名",
              "前十名", "重要", "核销", "账龄超过", "未偿还", "未收回")


def _disc_ref(sheet, col, row):
    from openpyxl.utils import get_column_letter
    return f"='{sheet}'!{get_column_letter(col)}{row}"


def _disc_label(ws, r):
    for col in (1, 2, 3):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and v.strip() and not v.startswith("="):
            return col, v.strip()
    return None, ""


def _audit_sources(wb):
    """审定表项目 -> {close/open: 公式引用}。"""
    out = {}
    for ws in wb.worksheets:
        if "审定表" not in ws.title:
            continue
        header = close_col = open_col = None
        for r in range(1, min(ws.max_row or 30, 30) + 1):
            texts = {c.column: re.sub(r"\s+", "", str(c.value))
                     for c in ws[r] if isinstance(c.value, str)}
            if any("项目名称" in t or t == "项目" for t in texts.values()):
                header = r
                for col, t in texts.items():
                    if t.startswith("上"):
                        if "审定" in t:
                            open_col = col
                    elif "期末审定" in t or "本期审定" in t:
                        close_col = col
                if close_col is None:
                    for col, t in texts.items():
                        if "期末未审" in t or "本期未审" in t:
                            close_col = col
                break
        if header is None or close_col is None:
            continue
        for r in range(header + 1, min(ws.max_row or 60, 80) + 1):
            col, label = _disc_label(ws, r)
            if not label:
                v = ws.cell(row=r, column=1).value
                m = re.match(r"=A(\d+)$", str(v or ""))
                if m:
                    label = str(ws.cell(row=int(m.group(1)), column=1).value or "")
            if not label or any(k in label for k in
                                ("核对", "错报", "审计结论", "调整分录")):
                if "核对" in label:
                    break
                continue
            key = _norm_name(label)
            if not key:
                continue
            entry = {"close": _disc_ref(ws.title, close_col, r)}
            if open_col:
                entry["open"] = _disc_ref(ws.title, open_col, r)
            out.setdefault(key, entry)
    return out


def _detail_sources(wb):
    """明细表固定项目行 -> {open/inc/dec/close: 公式引用}。"""
    out = {}
    for ws in wb.worksheets:
        if "明细表" not in ws.title or "披露" in ws.title:
            continue
        layout = detect_layout(ws)
        if layout is None:
            continue
        cols = dict(layout["cols"])
        for r in range(max(1, layout["header_row"] - 1),
                       layout["header_row"] + 2):
            for c in ws[r]:
                if not isinstance(c.value, str):
                    continue
                t = re.sub(r"\s+", "", c.value)
                if ("期末审定" in t or "本期审定" in t) and "close" not in cols:
                    cols["close"] = c.column
                elif ("年初审定" in t or "期初审定" in t) and "open_aud" not in cols:
                    cols["open_aud"] = c.column
        if "open_aud" in cols:
            cols["open"] = cols["open_aud"]
        for r in range(layout["data_start"], layout["data_end"] + 1):
            v = ws.cell(row=r, column=cols["name"]).value
            if not isinstance(v, str) or not v.strip() or v.startswith("="):
                continue
            key = _norm_name(v)
            if not key or key in out:
                continue
            entry = {}
            for k in ("open", "inc", "dec", "close"):
                if k in cols:
                    entry[k] = _disc_ref(ws.title, cols[k], r)
            if entry:
                out[key] = entry
    return out


def _balance_sources(balance, cfg):
    """余额表名称 -> 定向金额 dict（值）。"""
    out = {}
    pnl = cfg["type"].startswith("pnl") or cfg["prefix"] in ("SX11", "SC2", "CZ20", "ZJ4", "ZJ5", "ZJ6", "ZJ7")
    for code in cfg["codes"] + cfg.get("extra_codes", []):
        for n, c in balance.top_names.items():
            if c == code and code in balance.top:
                out[_norm_name(n)] = _directed(balance.top[code],
                                                cfg["dir"], pnl)
    try:
        for name, a in balance.aggregate_sub(cfg["codes"], leaves_only=False):
            out.setdefault(_norm_name(name),
                           _directed(a, cfg["dir"], pnl))
    except Exception:
        pass
    if cfg["codes"]:
        total = _directed(balance.top_amounts(
            cfg["codes"] + cfg.get("extra_codes", [])), cfg["dir"], pnl)
        out.setdefault("合计", total)
        out.setdefault("总计", total)
    return out


def _disc_match(label, sources):
    key = _norm_name(label)
    if key in sources:
        return sources[key]
    alias = _DISC_ALIASES.get(key)
    if alias and _norm_name(alias) in sources:
        return sources[_norm_name(alias)]
    cands = [k for k in sources if k and len(k) >= 2
             and (k in key or key in k)]
    if cands:
        return sources[max(cands, key=len)]
    return None


def fill_disclosure(wb, balance, cfg):
    """披露表自动填写：公式引用审定/明细优先，余额表值兜底；
    不覆盖模板公式，账龄/关联方/担保等手工项留空。"""
    if "披露表" not in wb.sheetnames:
        return {"disclosure": "无披露表"}
    ws = wb["披露表"]
    prefix = cfg["prefix"]
    pnl = cfg["type"].startswith("pnl") or prefix in ("SX11", "SC2", "CZ20", "ZJ4", "ZJ5", "ZJ6", "ZJ7")
    audit = _audit_sources(wb)
    detail = _detail_sources(wb)
    bal = _balance_sources(balance, cfg)
    filled = {}          # (r,c) -> True
    manual = []

    def put(r, c, value):
        if value is None or (r, c) in filled:
            return False
        if _safe_set(ws, r, c, value):
            filled[(r, c)] = True
            return True
        return False

    def src_value(label, kind):
        """kind: close/open/inc/dec/current。返回公式或数值或 None。"""
        if kind == "current":
            kind = "close"
        for sources, is_ref in ((audit, True), (detail, True), (bal, False)):
            entry = _disc_match(label, sources)
            if entry and kind in entry:
                v = entry[kind]
                return v if is_ref else round(v, 2)
        return None

    # ---- 特殊结构 ----
    if prefix in ("SX11", "SC2"):
        # 明细表 B/G 收入/成本账面，行8主营/行9其他
        det = next((w for w in wb.worksheets if "明细表" in w.title
                    and "其他业务" not in w.title), None)
        if det is not None and prefix == "SX11":
            put(6, 3, _disc_ref(det.title, 6, 8))    # C6 主营收入审定
            put(6, 4, _disc_ref(det.title, 11, 8))   # D6 主营成本审定
            put(7, 3, _disc_ref(det.title, 6, 9))
            put(7, 4, _disc_ref(det.title, 11, 9))
            put(12, 3, "=C8")                        # 营业收入金额
        elif det is not None:  # SC2: 行5主营/行6其他, B收入 C成本
            put(5, 2, _disc_ref(det.title, 6, 8))
            put(5, 3, _disc_ref(det.title, 11, 8))
            put(6, 2, _disc_ref(det.title, 6, 9))
            put(6, 3, _disc_ref(det.title, 11, 9))
            put(11, 2, "=B7")
    if prefix in ("SX2", "ZJ2"):
        # 坏账准备行 + 按组合计提行（组合1行承接总额，拆分手工）
        gross_c = src_value("账面余额", "close")
        prov_c = src_value("坏账准备", "close")
        gross_o = src_value("账面余额", "open")
        prov_o = src_value("坏账准备", "open")
        for r in range(1, (ws.max_row or 80) + 1):
            _, label = _disc_label(ws, r)
            norm = _norm_name(label)
            if norm == "减坏账准备" or norm == "坏账准备":
                # 账龄段坏账行：期末/期初列为紧随标签的金额列
                for c in range(2, 6):
                    hdr = ""
                    for hr in range(max(1, r - 12), r):
                        v = ws.cell(row=hr, column=c).value
                        if isinstance(v, str) and ("期末" in v or "期初" in v):
                            hdr = v
                    if "期末" in hdr:
                        put(r, c, prov_c)
                    elif "期初" in hdr:
                        put(r, c, prov_o)
            if "组合1" in label:
                # 期末组合段 / 期初组合段按上方表头判断
                is_open = False
                for hr in range(max(1, r - 8), r):
                    for c in range(1, 9):
                        v = ws.cell(row=hr, column=c).value
                        if isinstance(v, str) and v.strip() == "期初余额":
                            is_open = True
                gross, prov = (gross_o, prov_o) if is_open else (gross_c, prov_c)
                # 金额列：找表头“金额”列
                amt_cols = []
                for hr in range(max(1, r - 8), r):
                    for c in range(2, 10):
                        v = ws.cell(row=hr, column=c).value
                        if isinstance(v, str) and v.strip() == "金额":
                            amt_cols.append(c)
                if len(amt_cols) >= 2:
                    put(r, amt_cols[0], gross)
                    put(r, amt_cols[1], prov)
                    from openpyxl.utils import get_column_letter
                    gl, pl = (get_column_letter(amt_cols[0]),
                              get_column_letter(amt_cols[1]))
                    put(r, amt_cols[1] + 2, f"={gl}{r}-{pl}{r}")  # 账面价值
                    put(r, amt_cols[0] + 1,
                        f"=IF({gl}{r}=0,0,100)")                   # 比例
                    put(r, amt_cols[1] + 1,
                        f"=IF({gl}{r}=0,0,{pl}{r}/{gl}{r}*100)")  # 计提比例
    if prefix in ("GZ4", "GZ9", "GZ3", "GZ6", "GZ7", "GZ8", "SC1-00", "GZ5"):
        _disc_matrix(ws, balance, cfg, put, src_value)
    if prefix == "CZ12":
        for r in range(1, 15):
            _, label = _disc_label(ws, r)
            if "股份总数" in label or "实收资本" in label:
                put(r, 2, src_value("实收资本", "open"))
                put(r, 8, src_value("实收资本", "close"))
    if prefix == "CZ19":
        for r in range(1, 20):
            _, label = _disc_label(ws, r)
            if "调整前上期末" in label or "调整后期初" in label:
                put(r, 2, src_value("未分配利润", "open"))
            elif "期末未分配利润" in label:
                put(r, 2, src_value("未分配利润", "close"))
            elif "净利润" in label:
                put(r, 2, src_value("本年利润", "close"))
    if prefix in ("SX13", "ZJ4"):
        # 披露项目行空白：填审定表项目名+本期审定公式（容量内）
        audit_ws = next((w for w in wb.worksheets if "审定表" in w.title), None)
        if audit_ws is not None:
            items = []
            for r in range(6, 30):
                v = audit_ws.cell(row=r, column=1).value
                if isinstance(v, str) and v.strip() and "合计" not in v \
                        and "核对" not in v:
                    items.append((v.strip(), r))
            # 披露数据行：合计行上方空白标签行
            total_r = None
            for r in range(3, 20):
                _, label = _disc_label(ws, r)
                if _norm_name(label) == "合计":
                    total_r = r
                    break
            if total_r:
                slots = [r for r in range(4, total_r)
                         if not _disc_label(ws, r)[1]]
                for (name, ar), r in zip(items, slots):
                    put(r, 1, name)
                    put(r, 2, _disc_ref(audit_ws.title, 5, ar))

    # 分类拆分未知时总额填默认行（拆分手工）
    _default_row = {"CZ11": "政府补助", "CZ17": "其他", "CZ3": "其他",
                    "TZ1": "分类以公允价值计量", "TZ2": "其他",
                    "CZ2": "其他"}
    if prefix in _default_row:
        for r in range(1, 20):
            _, label = _disc_label(ws, r)
            if _default_row[prefix] in label:
                for c in range(2, 7):
                    hdr = ""
                    for hr in range(max(1, r - 3), r):
                        v = ws.cell(row=hr, column=c).value
                        if isinstance(v, str):
                            hdr += v
                    kind = ("open" if "期初" in hdr else
                            "inc" if "增加" in hdr else
                            "dec" if "减少" in hdr else
                            "close" if "期末" in hdr else None)
                    if kind:
                        put(r, c, src_value("合计", kind))
                break
    # ---- 通用分段填写 ----
    max_row = ws.max_row or 80
    r = 1
    while r <= max_row:
        header = _disc_header(ws, r)
        if header is None:
            r += 1
            continue
        label_col, cols, hdr_rows = header
        r += hdr_rows
        while r <= max_row:
            if _disc_header(ws, r) is not None:
                break
            col, label = _disc_label(ws, r)
            if label and re.match(r"^(\d+\.|（\d+）|【)", label) \
                    and col == 1 and label_col != 1:
                break
            if label and col == 1 and re.match(r"^(\d+\.|（\d+）)", label) \
                    and not any(ws.cell(row=r, column=c).value
                                not in (None, "") for c in cols.values()):
                # 章节标题行（无金额）结束本段
                if r > 3:
                    break
            if label:
                _disc_fill_row(ws, r, label, cols, src_value, put,
                               pnl, manual)
            elif not filled:
                # 分类行标签空白（如合同负债分类）：首行填科目名+总额
                top_name = next((n for n, c in balance.top_names.items()
                                 if c in cfg["codes"]), None)
                if top_name and put(r, label_col, top_name):
                    _disc_fill_row(ws, r, top_name, cols, src_value, put,
                                   pnl, manual)
            r += 1
    existing = sum(1 for row in ws.iter_rows() for c in row
                   if _is_formula(c) and ("审定表" in c.value
                                          or "明细表" in c.value))
    total_filled = len(filled) + existing
    status = "full" if total_filled and not manual else (
        "partial" if total_filled else "manual")
    return {"disclosure": status, "disclosure_cells": len(filled),
            "disclosure_existing_linked": existing,
            "disclosure_manual": manual[:8]}


def _disc_header(ws, r):
    """披露分段表头识别。返回 (label_col, {kind: col}, header_rows) 或 None。"""
    texts = {}
    for c in ws[r]:
        if isinstance(c.value, str) and c.value.strip():
            texts[c.column] = re.sub(r"\s+", "", c.value)
    joined = " ".join(texts.values())
    if not any(k in joined for k in
               ("期末余额", "期初余额", "本期发生额", "上期发生额",
                "本期账面发生额", "上期账面发生额", "本期金额", "上期金额",
                "本期增加", "期末账面余额", "本年度")):
        return None
    if any(k in joined for k in ("被审计单位", "编制人", "复核人")):
        return None
    label_col = 1
    for col, t in texts.items():
        if col <= 3 and any(k in t for k in
                            ("项目", "类别", "账龄", "明细项目", "借款条件",
                             "款项性质", "名称")):
            label_col = col
            break
    # 子表头行
    sub = {}
    if r + 1 <= (ws.max_row or r):
        for c in ws[r + 1]:
            if isinstance(c.value, str) and c.value.strip():
                sub[c.column] = re.sub(r"\s+", "", c.value)
    hdr_rows = 1
    if any(k in " ".join(sub.values()) for k in
           ("账面余额", "坏账准备", "跌价准备", "账面价值", "金额",
            "比例", "收入", "成本", "借方", "贷方")) \
            and not any(k in " ".join(sub.values()) for k in
                        ("期末余额", "期初余额")):
        hdr_rows = 2
        if any(k in " ".join(sub.values()) for k in ("金额", "比例")):
            # 三行表头（类别/账面余额/金额）
            sub2 = {}
            for c in ws[r + 2]:
                if isinstance(c.value, str) and c.value.strip():
                    sub2[c.column] = re.sub(r"\s+", "", c.value)
            if any("金额" in t for t in sub2.values()):
                hdr_rows = 3
                for col, t in sub2.items():
                    sub.setdefault(col, t)
    cols = {}
    # 展开合并表头：期末余额覆盖其下账面余额/坏账/价值列
    period = None
    for col in range(label_col + 1, (ws.max_column or 10) + 1):
        t = texts.get(col, "")
        s = sub.get(col, "")
        if "期末" in t:
            period = "close"
        elif "期初" in t:
            period = "open"
        elif "本期" in t or "本年度" in t:
            period = "current"
        elif "上期" in t or "上年度" in t:
            period = "prior"
        combo = t + s
        if "比例" in combo:
            if period:
                cols.setdefault(period + "_ratio", col)
            continue
        if "本期增加" in combo or combo == "计提":
            cols.setdefault("inc", col)
        elif "本期减少" in combo:
            cols.setdefault("dec", col)
        elif period and any(k in combo for k in
                            ("账面余额", "金额", "期末余额", "期初余额",
                             "本期发生额", "上期发生额", "账面发生额",
                             "本期金额", "上期金额", "期末账面余额")):
            kind = period
            if "坏账" in s or "跌价" in s or "减值准备" in s:
                kind = period + "_prov"
            elif "账面价值" in s:
                kind = period + "_net"
            elif s and "金额" in s and period in ("close", "open"):
                kind = period + "_gross"
            cols.setdefault(kind, col)
        elif period and s in ("收入", "成本"):
            cols.setdefault(period + "_" + s, col)
    if not cols:
        return None
    return label_col, cols, hdr_rows


def _disc_fill_row(ws, r, label, cols, src_value, put, pnl, manual):
    norm = _norm_name(label)
    if not norm or norm in ("其中", "……", "…", "项目", "类别") \
            or label.startswith("【") or "调整期初" in label \
            or "合计数" in label:
        return
    if any(k in label for k in _DISC_SKIP):
        if any(ws.cell(row=r, column=c).value in (None, "")
               for c in cols.values()):
            manual.append(label[:20])
        return
    is_total = norm in ("合计", "总计", "小计")
    filled_any = False
    for kind, col in cols.items():
        if kind.endswith("_ratio") or kind in ("prior", "prior_gross",
                                               "prior_prov", "prior_net"):
            continue  # 上期损益/比例手工或公式既有
        base = kind.replace("_gross", "").replace("_prov", "") \
                   .replace("_net", "")
        if kind.endswith("_prov"):
            v = src_value("坏账准备", base) or src_value("跌价准备", base)
        elif kind.endswith("_gross"):
            v = src_value("账面余额", base) or src_value(label, base)
        elif kind.endswith("_net"):
            v = src_value("账面价值", base) or src_value(label, base)
        elif kind in ("inc", "dec"):
            v = src_value(label, kind)
        else:
            v = src_value(label, base)
        if v is not None and put(r, col, v):
            filled_any = True
    if not filled_any and not is_total:
        # 合计行已有公式时不算手工
        if not any(_is_formula(ws.cell(row=r, column=c))
                   for c in cols.values()):
            manual.append(label[:20])


def _disc_matrix(ws, balance, cfg, put, src_value):
    """长期资产/存货矩阵披露：合计列填原值/折旧摊销/减值/账面价值。"""
    prefix = cfg["prefix"]
    # 代码组: (原值, 累计折旧摊销, 减值)
    groups = {
        "GZ4": (["1601"], ["1602"], ["1603"]),
        "GZ9": (["1701"], ["1702"], ["1703"]),
        "GZ3": (["1521"], ["1522"], ["1523"]),
        "GZ6": (["1621"], ["1622"], ["1623"]),
        "GZ7": (["1631"], ["1632"], ["1633"]),
        "GZ8": (["1625"], ["1626"], ["1627"]),
        "GZ5": (["1604", "1605"], [], []),
    }
    if prefix == "SC1-00":
        cats = [("原材料", ["1401", "1402", "1403"]),
                ("周转材料", ["1411", "1412"]),
                ("委托加工", ["1410"]),
                ("自制半成品", ["5001", "5051", "1408"]),
                ("产成品", ["1404", "1407"]),
                ("合同履约成本", ["5401", "5451"]),
                ("其他", ["1406"])]
        for r in range(1, 15):
            _, label = _disc_label(ws, r)
            for name, codes in cats:
                if name in label:
                    a = balance.top_amounts(codes)
                    d = _directed(a, "debit")
                    put(r, 2, round(d["close"], 2))   # 期末账面余额
                    put(r, 4, f"=B{r}-C{r}")          # 账面价值
                    put(r, 5, round(d["open"], 2))    # 期初账面余额
                    put(r, 7, f"=E{r}-F{r}")
        # 跌价准备合计行
        prov = balance.top.get("1471", {})
        for r in range(1, 15):
            _, label = _disc_label(ws, r)
            if _norm_name(label) == "合计":
                put(r, 3, round(prov.get("close_c", 0.0), 2))
                put(r, 6, round(prov.get("open_c", 0.0), 2))
                put(r, 2, f"=SUM(B4:B10)")
                put(r, 5, f"=SUM(E4:E10)")
                put(r, 4, f"=B{r}-C{r}")
                put(r, 7, f"=E{r}-F{r}")
        return
    gross_codes, depr_codes, prov_codes = groups.get(prefix, ([], [], []))
    if not gross_codes:
        return
    # 合计列：表头行含“合计”的列
    total_col = None
    for r in range(1, 15):
        for c in ws[r]:
            if isinstance(c.value, str) and _norm_name(c.value) == "合计" \
                    and c.column > 2:
                total_col = c.column
    if total_col is None:
        return
    seg = None
    for r in range(1, (ws.max_row or 60) + 1):
        _, label = _disc_label(ws, r)
        if not label:
            continue
        if "账面原值" in label or "账面原价" in label:
            seg = ("gross", gross_codes, "debit")
        elif "累计折旧" in label or "累计摊销" in label:
            seg = ("depr", depr_codes, "credit")
        elif "减值准备" in label and "账面价值" not in label:
            seg = ("prov", prov_codes, "credit")
        elif "账面价值" in label:
            seg = ("net", None, None)
        if seg is None:
            continue
        kind, codes, direction = seg
        if kind == "net":
            g = _directed(balance.top_amounts(gross_codes), "debit")
            dp = _directed(balance.top_amounts(depr_codes), "credit") \
                if depr_codes else {"close": 0, "open": 0}
            pv = _directed(balance.top_amounts(prov_codes), "credit") \
                if prov_codes else {"close": 0, "open": 0}
            if "期末账面价值" in label:
                put(r, total_col,
                    round(g["close"] - dp["close"] - pv["close"], 2))
            elif "期初账面价值" in label:
                put(r, total_col,
                    round(g["open"] - dp["open"] - pv["open"], 2))
            continue
        if not codes:
            continue
        d = _directed(balance.top_amounts(codes), direction)
        if "期初余额" in label:
            put(r, total_col, round(d["open"], 2))
        elif "本期增加" in label:
            put(r, total_col, round(d["inc"], 2))
        elif "本期减少" in label:
            put(r, total_col, round(d["dec"], 2))
        elif "期末余额" in label:
            put(r, total_col, round(d["close"], 2))
    # 首段类别行（固定资产/无形资产等）期末/期初账面价值
    for r in range(1, 10):
        _, label = _disc_label(ws, r)
        if label and _norm_name(label) in ("固定资产", "无形资产",
                                           "投资性房地产", "使用权资产",
                                           "在建工程"):
            put(r, 2, src_value(label, "close"))
            put(r, 3, src_value(label, "open"))


def find_template_file(template_dir, prefix):
    """按前缀找模板，排除IPO特殊考虑/附件一；前缀后须非数字（SX1不匹配SX10）。"""
    hits = []
    for p in sorted(Path(template_dir).rglob("*.xlsx")):
        if "IPO" in str(p) or "附件一" in p.name or "特殊考虑" in p.name:
            continue
        if p.name.startswith(prefix):
            rest = p.name[len(prefix):]
            if rest and rest[0].isdigit():
                continue
            hits.append(p)
    return hits[0] if hits else None

def _looks_like_journal(path):
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        ws.reset_dimensions()
        head = []
        for row in ws.iter_rows(min_row=1, max_row=15, values_only=True):
            head += [str(c) for c in row if isinstance(c, str)]
        wb.close()
    except Exception:
        return False
    text = " ".join(head)
    return ("凭证号" in text or "记账日期" in text) and "年初余额" not in text



def _write_confirmation_list(path, rows, company, cutoff):
    """汇总函证清单：各往来科目函证对象，地址/联系人/回函情况手工。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "函证清单"
    ws["A1"] = "函证清单（自动生成，地址/联系人/回函情况手工填写）"
    ws["A2"] = f"被审计单位：{company}    截止日：{cutoff}"
    headers = ["序号", "底稿", "被函证单位", "年初余额", "期末余额",
               "占该科目期末比例", "账龄1年以上金额", "函证方式",
               "收件地址", "联系人", "电话", "电子邮箱", "发函日期",
               "回函日期", "回函结果", "备注"]
    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = border
    for i, r in enumerate(rows, 1):
        vals = [i, r["prefix"], r["unit"], r["open"], r["close"],
                r["share"], r["aging_over_1y"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=3 + i, column=j, value=v)
            c.border = border
            if j in (4, 5, 7):
                c.number_format = '#,##0.00'
            if j == 6:
                c.number_format = '0.00%'
        for j in range(8, len(headers) + 1):
            ws.cell(row=3 + i, column=j).border = border
    widths = [6, 8, 36, 16, 16, 14, 16, 12, 30, 12, 14, 20, 12, 12, 12, 16]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{3 + len(rows)}"
    wb.save(path)


def _detect_company_files(files):
    """子文件夹内自动识别余额表/序时账。返回 (balance, journal)。"""
    files = [f for f in files if f.suffix.lower() == ".xlsx"
             and not f.name.startswith("~$")]
    journal = balance = None
    for f in files:
        if "序时" in f.name or "日记" in f.name:
            journal = f
        elif "余额" in f.name:
            balance = f
    rest = [f for f in files if f not in (journal, balance)]
    for f in rest:
        if _looks_like_journal(f):
            journal = journal or f
        else:
            balance = balance or f
    return balance, journal


def _parse_cutoff_suffix(name):
    """文件夹名 '公司名_2026-09-30' / '公司名-20260930' 后缀取截止日。"""
    m = re.search(r"(\d{4})[-.]?(\d{2})[-.]?(\d{2})\s*$", name)
    if not m:
        return None, name
    company = name[:m.start()].rstrip("_- ")
    return f"{m.group(1)}-{m.group(2)}-{m.group(3)}", company


def _load_batch_config(batch_dir):
    """batch 目录下 companies.json / companies.csv 可选配置。
    JSON: [{company, cutoff, balance, journal}] 或
    {公司名: {cutoff, balance, journal}}；CSV 列: company,cutoff,balance,journal。
    文件名可为相对 batch 目录的路径。"""
    cfg_path = batch_dir / "companies.json"
    if cfg_path.exists():
        data = json.loads(cfg_path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return [{"company": k, **(v or {})} for k, v in data.items()]
        return data
    csv_path = batch_dir / "companies.csv"
    if csv_path.exists():
        import csv
        with open(csv_path, encoding="utf-8-sig", newline="") as f:
            return [dict(r) for r in csv.DictReader(f)]
    return None


def run_company(balance_path, journal_path, templates_dir, out_dir,
                cutoff, company, credit_scale=1.0, only=None,
                progress=False):
    """填一家公司的全部底稿。返回 (summary, error)。
    一家失败不影响其他家, 由批量层捕获。"""
    balance_path, journal_path = Path(balance_path), (Path(journal_path)
                                                     if journal_path else None)
    if journal_path and _looks_like_journal(balance_path) \
            and not _looks_like_journal(journal_path):
        balance_path, journal_path = journal_path, balance_path
    balance = Balance(balance_path, credit_scale=credit_scale)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    summary = {"company": company, "cutoff": cutoff,
               "balance": balance_path.name,
               "journal": journal_path.name if journal_path else None,
               "filled": {}, "skipped": {}}
    all_confirmations = []
    journal = None
    if journal_path:
        journal = Journal(journal_path)
        summary["journal_debit_minus_credit"] = round(
            journal.total_d - journal.total_c, 2)
    only_set = set(only.split(",")) if isinstance(only, str) else only
    pilots = {"SX2": fill_sx2, "CG3": fill_cg3, "ZJ1": fill_zj1}
    cfgs = [c for c in CONFIG
            if not only_set or c["prefix"] in only_set]
    for i, cfg in enumerate(cfgs, 1):
        prefix = cfg["prefix"]
        if progress:
            print(f"  [{i}/{len(cfgs)}] {prefix} ...", flush=True)
        template = find_template_file(templates_dir, prefix)
        if template is None:
            summary["skipped"][prefix] = "模板目录未找到"
            continue
        if cfg["type"] == "skip":
            summary["skipped"][prefix] = cfg.get("note", "手工")
            continue
        if not balance.has_data(cfg["codes"] + cfg.get("extra_codes", [])):
            summary["skipped"][prefix] = "余额表无此科目数据"
            continue
        if cfg.get("name_filter") and not _rows_for(balance, cfg):
            summary["skipped"][prefix] = (
                "明细名称未匹配" + "/".join(cfg["name_filter"])
                + "，为避免重复填写已跳过（见CONFIG note）")
            continue
        out_path = out_dir / f"{template.stem}.xlsx"
        if out_path.exists():
            try:
                with open(out_path, "ab"):
                    pass
            except OSError:
                import time
                out_path = out_dir / (
                    f"{template.stem}-"
                    f"{time.strftime('%H%M%S')}.xlsx")
        try:
            if cfg["type"] == "pilot":
                result = pilots[prefix](balance, template, out_path,
                                        company, cutoff, journal=journal)
            elif cfg["type"] == "special":
                result = fill_special(balance, cfg, template, out_path,
                                      company, cutoff, journal=journal)
            else:
                result = fill_generic(balance, cfg, template, out_path,
                                      company, cutoff, journal=journal)
            all_confirmations.extend(result.pop("_confirmations", []))
            result["codes"] = cfg["codes"]
            summary["filled"][prefix] = result
        except Exception as e:
            summary["skipped"][prefix] = f"填写失败: {e}"
    if all_confirmations:
        _write_confirmation_list(out_dir / "函证清单.xlsx",
                                 all_confirmations, company, cutoff)
        summary["confirmation_list"] = (
            f"函证清单.xlsx 共{len(all_confirmations)}户"
            "（期末余额前20或占比>1%或负余额，地址/联系人手工）")
    (out_dir / "填写汇总.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary, None


def run_batch(batch_dir, templates_dir, out_root, default_cutoff,
              credit_scale=1.0, only=None):
    """批量: batch_dir 下每家公司一个子文件夹, 或 companies.json/csv 配置。
    每家输出到 out_root/<公司名>/。一家失败不中断其他家。"""
    batch_dir, out_root = Path(batch_dir), Path(out_root)
    out_root.mkdir(parents=True, exist_ok=True)
    jobs = []
    cfg = _load_batch_config(batch_dir)
    if cfg:
        for row in cfg:
            company = row.get("company") or row.get("公司")
            if not company:
                continue
            base = batch_dir / str(company)
            bal = row.get("balance") or row.get("余额表")
            jou = row.get("journal") or row.get("序时账")
            bal = (batch_dir / bal) if bal and not Path(bal).is_absolute() \
                else (base / bal if bal else None)
            jou = (batch_dir / jou) if jou and not Path(jou).is_absolute() \
                else (base / jou if jou else None)
            if bal is None or jou is None:
                b2, j2 = _detect_company_files(
                    sorted(base.glob("*.xlsx")) if base.exists() else [])
                bal, jou = bal or b2, jou or j2
            jobs.append({"company": company,
                         "cutoff": row.get("cutoff") or row.get("截止日")
                         or default_cutoff,
                         "balance": bal, "journal": jou})
    else:
        for sub in sorted(d for d in batch_dir.iterdir() if d.is_dir()):
            cutoff, company = _parse_cutoff_suffix(sub.name)
            bal, jou = _detect_company_files(sorted(sub.glob("*.xlsx")))
            jobs.append({"company": company, "cutoff": cutoff or default_cutoff,
                         "balance": bal, "journal": jou})
    aggregate = {"companies": {}, "failed": {}}
    for job in jobs:
        print(f"\n=== {job['company']}（截止日 {job['cutoff']}）===", flush=True)
        if not job["balance"]:
            msg = "子文件夹内未找到余额表 xlsx"
            print(f"  跳过: {msg}", flush=True)
            aggregate["failed"][job["company"]] = msg
            continue
        try:
            summary, _ = run_company(
                job["balance"], job["journal"], templates_dir,
                out_root / job["company"], job["cutoff"], job["company"],
                credit_scale=credit_scale, only=only, progress=True)
            aggregate["companies"][job["company"]] = {
                "cutoff": job["cutoff"],
                "filled": len(summary["filled"]),
                "skipped": len(summary["skipped"]),
                "journal_debit_minus_credit":
                    summary.get("journal_debit_minus_credit"),
                "out": f"output/{job['company']}/"}
            print(f"  完成: 填好 {len(summary['filled'])} 个，"
                  f"跳过 {len(summary['skipped'])} 个", flush=True)
        except Exception as e:
            aggregate["failed"][job["company"]] = str(e)
            print(f"  失败: {e}", flush=True)
    (out_root / "填写汇总-全部公司.json").write_text(
        json.dumps(aggregate, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\n批量完成: {len(aggregate['companies'])} 家成功，"
          f"{len(aggregate['failed'])} 家失败，见 填写汇总-全部公司.json",
          flush=True)
    return aggregate


def main():
    ap = argparse.ArgumentParser(
        description="审计底稿自动填写（全部科目）")
    ap.add_argument("--balance", help="科目余额表 xlsx（含核算项目明细）")
    ap.add_argument("--journal", help="序时账 xlsx（可选，填月度分析表）")
    ap.add_argument("--batch", help="批量模式: 每家公司一个子文件夹的目录")
    ap.add_argument("--templates", required=True, help="底稿模板目录")
    ap.add_argument("--out", required=True, help="输出目录")
    ap.add_argument("--cutoff", default="2026-09-30", help="会计报表截止日")
    ap.add_argument("--company", default="（示例）", help="被审计单位名称")
    ap.add_argument("--credit-scale", type=float, default=1.0,
                    help="仅脱敏样例用：余额表贷方列缩放系数，真实数据勿用")
    ap.add_argument("--only", help="只填指定前缀，逗号分隔，如 SX2,CG3")
    args = ap.parse_args()

    if args.batch:
        run_batch(args.batch, args.templates, args.out, args.cutoff,
                  credit_scale=args.credit_scale, only=args.only)
        return
    if not args.balance:
        ap.error("--balance 必填（或用 --batch 批量模式）")
    summary, _ = run_company(args.balance, args.journal, args.templates,
                             args.out, args.cutoff, args.company,
                             credit_scale=args.credit_scale, only=args.only,
                             progress=True)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    print(f"\n完成: 填好 {len(summary['filled'])} 个底稿，"
          f"跳过 {len(summary['skipped'])} 个（见上方 skipped 原因）。")


if __name__ == "__main__":
    main()
