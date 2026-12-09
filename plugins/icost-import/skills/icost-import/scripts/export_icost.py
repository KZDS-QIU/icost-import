"""Write and verify an iCost workbook from an agreed transaction list."""

import argparse
from collections import Counter, defaultdict
from copy import copy
from datetime import datetime
from decimal import Decimal, localcontext
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


TEMPLATE_HASH = "9b71bf5d04d55ac1fe53453273784c6087ea21fa524b064956d937ec5ed5d817"
SHEET = "xl/worksheets/sheet1.xml"
STRINGS = "xl/sharedStrings.xml"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
HEADERS = ("日期", "类型", "金额", "一级分类", "二级分类", "账户1", "账户2", "备注", "货币", "标签")
COLUMNS = "ABCDEFGHIJ"
DIRECTIONS = {"收入", "支出", "转账"}
STATUS = {"confirmed", "deferred", "excluded", "manual"}
KINDS = {"single", "split_payment", "transfer_with_fee"}
AMOUNT = re.compile(r"[0-9]+(?:\.[0-9]+)?")
DATE = re.compile(r"\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2}(?::\d{2})?)?")
SHEET_DATA = re.compile(rb"<sheetData>(.*?)</sheetData>", re.DOTALL)
DIMENSION = re.compile(rb'<dimension ref="A1:J\d+"\s*/>')


def q(tag):
    return f"{{{NS}}}{tag}"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def object_fields(value, required, optional, label):
    require(isinstance(value, dict), f"{label} 应为对象")
    require(required <= value.keys(), f"{label} 缺字段 {', '.join(sorted(required - value.keys()))}")
    require(value.keys() <= required | optional, f"{label} 有未知字段 {', '.join(sorted(value.keys() - required - optional))}")


def distinct_fields(pairs):
    result = {}
    for key, value in pairs:
        require(key not in result, f"清单重复字段 {key}")
        result[key] = value
    return result


def text_value(value, label):
    require(isinstance(value, str) and value.strip(), f"{label} 需要非空文本")
    require(len(value.encode("utf-16-le")) <= 65534, f"{label} 超出 Excel 文本长度")
    require(not re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", value), f"{label} 含不可写入的字符")
    return value


def positive_amount(value, label):
    require(isinstance(value, str) and len(value) <= 325 and AMOUNT.fullmatch(value), f"{label} 需要十进制金额字符串")
    digits = value.replace(".", "").strip("0")
    amount = Decimal(value)
    require(amount > 0 and len(digits) <= 15 and -307 <= amount.adjusted() <= 307, f"{label} 超出 Excel 正数精度")
    return amount


def read_row(value, label):
    object_fields(value, {"date", "type", "amount", "account1", "currency"},
                  {"category", "subcategory", "account2", "note", "tags"}, label)
    date = text_value(value["date"], f"{label} 日期")
    date = date.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
    require(DATE.fullmatch(date), f"{label} 日期格式错误")
    datetime.fromisoformat(date)
    kind = text_value(value["type"], f"{label} 类型")
    require(kind in DIRECTIONS, f"{label} 类型只能是收入、支出或转账")
    amount = positive_amount(value["amount"], f"{label} 金额")
    account1 = text_value(value["account1"], f"{label} 账户1")
    currency = text_value(value["currency"], f"{label} 货币")
    require(re.fullmatch(r"[A-Z]{3}", currency), f"{label} 请填写已确认的大写币种代码")
    category, subcategory, account2, note = [
        text_value(value[key], f"{label} {key}") if key in value else None
        for key in ("category", "subcategory", "account2", "note")
    ]
    require(not subcategory or category, f"{label} 二级分类须有对应的一级分类")
    if kind == "转账":
        require(account2 and account1 != account2, f"{label} 转账需要两个不同账户")
    else:
        require(category and not account2, f"{label} 收支需要一级分类和一个资金账户")
    tags = value.get("tags", [])
    require(isinstance(tags, list), f"{label} 标签应为列表")
    tags = [text_value(tag, f"{label} 标签") for tag in tags]
    require(all("#" not in tag for tag in tags) and len(tags) == len(set(tags)), f"{label} 标签含分隔符或重复")
    encoded_tags = "".join(f"#{tag}" for tag in tags)
    return (date, kind, amount, category, subcategory, account1, account2, note, currency,
            text_value(encoded_tags, f"{label} 标签合计") if tags else None)


def confirmed_rows(record, label):
    kind = record.get("kind")
    require(isinstance(kind, str) and kind in KINDS, f"{label} 缺有效的交易组类型")
    source_amount = positive_amount(record.get("source_amount"), f"{label} 来源金额")
    data = record.get("rows")
    require(isinstance(data, list) and data, f"{label} 已确认但没有任何出表行")
    rows = [read_row(row, f"{label} 第 {i} 行") for i, row in enumerate(data, 1)]
    require(len({row[8] for row in rows}) == 1, f"{label} 交易组内不能混算币种")
    require(sum((row[2] for row in rows), Decimal(0)) == source_amount, f"{label} 出表金额与来源金额不符")
    if kind == "single":
        require(len(rows) == 1, f"{label} 单笔交易只能生成一行")
    elif kind == "split_payment":
        require(len(rows) > 1 and all(row[1] == "支出" for row in rows), f"{label} 组合支付需要多行支出")
        require(len({row[5] for row in rows}) == len(rows), f"{label} 组合支付应按实际账户拆分")
    else:
        require(Counter(row[1] for row in rows) == {"转账": 1, "支出": 1}, f"{label} 转账和手续费必须一同出表")
    return rows


def load_confirmation(path):
    plan = json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=distinct_fields)
    object_fields(plan, {"source_count", "allow_partial", "records"}, set(), "确认清单")
    records = plan["records"]
    require(type(plan["source_count"]) is int and isinstance(records, list)
            and plan["source_count"] == len(records), "确认清单的源明细数与实际记录数不同")
    require(type(plan["allow_partial"]) is bool, "allow_partial 应为布尔值")
    seen = set()
    rows = []
    dispositions = []
    for i, record in enumerate(records, 1):
        label = f"第 {i} 条确认记录"
        object_fields(record, {"source", "status"}, {"reason", "kind", "source_amount", "rows"}, label)
        source = text_value(record["source"], f"{label} 来源")
        require(source not in seen, f"{label} 来源定位重复")
        seen.add(source)
        status = text_value(record["status"], f"{label} 去向")
        require(status in STATUS, f"{label} 去向无效")
        if status == "confirmed":
            group = confirmed_rows(record, label)
            start = len(rows) + 2
            rows.extend(group)
            dispositions.append({"source": source, "status": status, "excel_rows": list(range(start, start + len(group)))})
        else:
            require(not ({"kind", "rows", "source_amount"} & record.keys()), f"{label} 非写入状态含出表字段")
            reason = text_value(record.get("reason"), f"{label} 原因")
            dispositions.append({"source": source, "status": status, "reason": reason})
    counts = Counter(item["status"] for item in dispositions)
    require(not (rows and counts["deferred"] and not plan["allow_partial"]), "仍有暂缓事项，清单未确认部分交付")
    return rows, dispositions, counts


def data_row(number, values):
    row = ET.Element("row", r=str(number), spans="1:10")
    for column, value in zip(COLUMNS, values, strict=True):
        if value is None:
            continue
        cell = ET.SubElement(row, "c", r=f"{column}{number}")
        if isinstance(value, Decimal):
            ET.SubElement(cell, "v").text = format(value, "f")
        else:
            cell.set("t", "inlineStr")
            string = ET.SubElement(ET.SubElement(cell, "is"), "t")
            string.text = value
            if value != value.strip():
                string.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return ET.tostring(row, encoding="utf-8")


def output_parts(original, rows):
    sheet = original.read(SHEET)
    match = SHEET_DATA.search(sheet)
    require(match is not None, "官方模板缺少工作表数据区")
    header, end, _ = match.group(1).partition(b"</row>")
    require(end and header.startswith(b'<row r="1"'), "官方模板缺少第 1 行表头")
    body = b"".join(data_row(i, row) for i, row in enumerate(rows, 2))
    replacement = b"<sheetData>" + header + end + body + b"</sheetData>"
    sheet = SHEET_DATA.sub(lambda _: replacement, sheet, count=1)
    sheet, changed = DIMENSION.subn(f'<dimension ref="A1:J{len(rows) + 1}"/>'.encode(), sheet)
    require(changed == 1, "官方模板数据范围无法核对")
    strings = ET.fromstring(original.read(STRINGS))
    for item in list(strings)[10:]:
        strings.remove(item)
    strings.set("count", "10")
    strings.set("uniqueCount", "10")
    return {SHEET: sheet, STRINGS: ET.tostring(strings, encoding="utf-8", xml_declaration=True)}


def sheet_structure(data):
    return DIMENSION.sub(b"", SHEET_DATA.sub(b"", data))


def read_output_rows(archive):
    tree = ET.fromstring(archive.read(SHEET))
    require(tree.find(f".//{q('f')}") is None, "复开校验发现公式")
    strings = ["".join(part.itertext()) for part in ET.fromstring(archive.read(STRINGS))]
    require(tuple(strings) == HEADERS, "复开校验发现无效表头或旧样例文本")
    result = []
    for number, row in enumerate(tree.find(q("sheetData")), 1):
        require(row.get("r") == str(number), "复开校验发现跳行")
        values = {}
        for cell in row:
            coordinate = cell.get("r", "")
            require(coordinate[:1] in COLUMNS and coordinate[1:] == str(number)
                    and coordinate[0] not in values, "复开校验发现额外或重复单元格")
            kind = cell.get("t", "n")
            if kind == "s" and number == 1:
                value = strings[int(cell.findtext(q("v")))]
            elif kind == "n" and number > 1 and coordinate[0] == "C":
                value = Decimal(cell.findtext(q("v")))
            else:
                require(kind == "inlineStr" and number > 1 and coordinate[0] != "C", "复开校验发现错误的单元格类型")
                value = cell.findtext(f"{q('is')}/{q('t')}")
            values[coordinate[0]] = value
        result.append(tuple(values.get(column) for column in COLUMNS))
    return result


def verify_output(path, original, rows):
    with ZipFile(path) as written:
        require(written.testzip() is None and written.namelist() == original.namelist(), "成品工作簿部件不全")
        for name in written.namelist():
            if name not in {SHEET, STRINGS}:
                require(written.read(name) == original.read(name), f"成品改变了官方模板部件 {name}")
        require(sheet_structure(written.read(SHEET)) == sheet_structure(original.read(SHEET)), "成品改变了工作表设置")
        require(read_output_rows(written) == [HEADERS, *rows], "复开数据与确认清单不同")


def write_workbook(template, output, rows):
    require(template is not None and output is not None, "有可写入账单时需要官方模板路径和输出路径")
    require(output.suffix.lower() == ".xlsx", "输出扩展名必须为 .xlsx")
    require(not output.exists(), "输出文件已存在，请指定新文件名")
    source = template.read_bytes()
    require(sha256(source).hexdigest() == TEMPLATE_HASH, "模板与已核验的官方模板版本不同，请复核底本")
    with ZipFile(BytesIO(source)) as original, TemporaryDirectory(dir=output.parent) as temp:
        parts = output_parts(original, rows)
        staged = Path(temp) / "verified.xlsx"
        with ZipFile(staged, "w") as written:
            for entry in original.infolist():
                name = entry.filename
                data = parts[name] if name in parts else original.read(name)
                written.writestr(copy(entry), data)
        verify_output(staged, original, rows)
        os.link(staged, output)


def report_totals(rows):
    totals = defaultdict(Decimal)
    for _, kind, amount, _, _, account1, account2, _, currency, _ in rows:
        if kind == "转账":
            totals[currency, account1, "转出"] += amount
            totals[currency, account2, "转入"] += amount
        else:
            totals[currency, account1, kind] += amount
    return [{"currency": currency, "account": account, "type": kind, "amount": format(amount, "f")}
            for (currency, account, kind), amount in sorted(totals.items())]


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="由已确认清单生成并复验 iCost Excel")
    parser.add_argument("confirmation", type=Path)
    parser.add_argument("--template", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    try:
        with localcontext() as context:
            context.prec = 650
            rows, dispositions, counts = load_confirmation(args.confirmation)
            totals = report_totals(rows)
            if rows:
                write_workbook(args.template, args.output, rows)
        report = {"output": str(args.output) if rows else None, "source_count": len(dispositions),
                  "excel_row_count": len(rows), "counts": dict(counts),
                  "partial": bool(rows and counts["deferred"]),
                  "account_totals": totals, "dispositions": dispositions}
        print(json.dumps(report, ensure_ascii=False, indent=2))
    except (OSError, ValueError, ET.ParseError, BadZipFile) as error:
        print(f"出表未完成：{error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
