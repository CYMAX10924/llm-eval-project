# -*- coding: utf-8 -*-
"""
批量调用大模型 API —— 评测项目专用（零依赖版）
功能：读取填好的 Excel 评测集 -> 逐条调用模型 -> 输出 JSONL 和 CSV
用法：填好下面的 API_KEY，然后运行  python batch_call.py
说明：只用 Python 自带模块，不需要 pip install 任何东西。
"""
import json
import time
import csv
import zipfile
import urllib.request
import urllib.error
import xml.etree.ElementTree as ET

# 密钥从环境变量读取，切勿写死在代码中
import os as _os
def _key(name):
    v = _os.environ.get(name, "")
    if not v:
        raise SystemExit("缺少环境变量 %s，请先设置后再运行（不要把密钥写进代码）" % name)
    return v

# ==================== 配置区：只需要改这里 ====================
API_KEY = _key("DEEPSEEK_API_KEY")      # 你已填好的 API Key
API_URL = "https://api.deepseek.com/chat/completions"
MODEL = "deepseek-flash"           # 当前官方模型名
INPUT_XLSX = os.path.join("..", "data", "模型评测项目（DSH GLM）.xlsx")
OUTPUT_JSONL = os.path.join("..", "data", "result_deepseek.jsonl")  # 输出的答案文件（JSONL）
OUTPUT_CSV = os.path.join("..", "data", "评测集_含回答.csv")       # 带答案列的表格，Excel 可直接打开
TEST_LIMIT = 0                     # 0 = 跑全部 100 条
RETRY = 2                          # 失败重试次数
SLEEP = 0.5                        # 每条间隔秒数；实测太快会触发 429 限流
# ============================================================

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _cell_value(c, shared):
    """解析一个单元格的值，兼容 shared string / inline string / 数字"""
    t = c.get("t")
    if t == "inlineStr":
        node = c.find(NS + "is")
        return "".join(x.text or "" for x in node.iter(NS + "t")) if node is not None else ""
    v = c.find(NS + "v")
    if v is None or v.text is None:
        return ""
    if t == "s":
        idx = int(v.text)
        return shared[idx] if idx < len(shared) else ""
    return v.text


def _col_letters(ref):
    return "".join(ch for ch in ref if ch.isalpha())


# 踩坑记录：初版用 openpyxl 读表，本机 cmd 里报错 ModuleNotFoundError，
# 改用 Python 自带的 zipfile + xml 解析 xlsx（xlsx 本质是 zip 包），从此零依赖。
# 还有个坑：rels 里的 Target 已带 xl/ 前缀，别重复拼接，否则找不到 sheet。
def read_evalset(path):
    """零依赖读取 xlsx 的『评测集』工作表（A/B/C/D 列，第 3-102 行）"""
    z = zipfile.ZipFile(path)

    # 1. 共享字符串表
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall(NS + "si"):
            shared.append("".join(t.text or "" for t in si.iter(NS + "t")))

    # 2. 找到『评测集』工作表对应的 xml 路径
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sheet_id = None
    for s in wb.iter(NS + "sheet"):
        if s.get("name") == "评测集":
            sheet_id = s.get(REL_NS + "id")
            break
    if sheet_id is None:
        raise RuntimeError("找不到名为『评测集』的工作表")

    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = None
    for rel in rels:
        if rel.get("Id") == sheet_id:
            target = rel.get("Target")
            break
    if target is None:
        raise RuntimeError("无法定位『评测集』工作表文件")
    target = target.lstrip("/")
    if target.startswith("xl/"):
        sheet_path = target
    elif target.startswith("worksheets/"):
        sheet_path = "xl/" + target
    else:
        sheet_path = "xl/" + target

    # 3. 解析单元格
    root = ET.fromstring(z.read(sheet_path))
    rows = {}
    for c in root.iter(NS + "c"):
        ref = c.get("r", "")
        col = _col_letters(ref)
        digits = "".join(ch for ch in ref if ch.isdigit())
        if not digits:
            continue
        r = int(digits)
        rows.setdefault(r, {})[col] = _cell_value(c, shared)

    items = []
    for r in range(3, 103):
        row = rows.get(r, {})
        qid = row.get("A", "")
        cat = row.get("B", "")
        q = row.get("C", "")
        ref = row.get("D", "")
        if q:
            items.append({"id": qid, "category": cat,
                          "question": q, "reference": ref, "row": r})
    return items


def call_model(question):
    """调用一次 API，返回模型回答文本"""
    payload = {
        "model": MODEL,
        "messages": [
            {"role": "system", "content": "你是一个客服助手，请准确、简洁地回答用户问题。"},
            {"role": "user", "content": question},
        ],
        "stream": False,
    }
    req = urllib.request.Request(
        API_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer " + API_KEY,
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    return data["choices"][0]["message"]["content"]


def main():
    if not API_KEY.strip() or "在这里填" in API_KEY:
        print("错误：请先在配置区填入 API_KEY")
        return

    items = read_evalset(INPUT_XLSX)
    if not items:
        print("错误：评测集里没有读到问题，请确认已填写 C 列（问题）")
        return

    if TEST_LIMIT > 0:
        items = items[:TEST_LIMIT]
    print(f"共 {len(items)} 条问题待调用，模型：{MODEL}")

    results = []
    ok = 0
    for i, item in enumerate(items, 1):
        answer = None
        for attempt in range(RETRY + 1):
            try:
                answer = call_model(item["question"])
                break
            except urllib.error.HTTPError as e:
                body = e.read().decode("utf-8", "ignore")
                print(f"  HTTP {e.code}（第 {attempt+1} 次）：{body[:120]}")
                if e.code in (401, 402, 403):
                    break
                time.sleep(2)
            except Exception as e:
                print(f"  出错（第 {attempt+1} 次）：{str(e)[:120]}")
                time.sleep(2)

        if answer is None:
            answer = "[调用失败]"
        else:
            ok += 1

        print(f"[{i}/{len(items)}] {item['id']} {'完成' if answer != '[调用失败]' else '失败'}")
        results.append({
            "id": item["id"], "category": item["category"],
            "question": item["question"], "reference": item["reference"],
            "answer": answer,
        })
        time.sleep(SLEEP)

    # 保存 JSONL
    with open(OUTPUT_JSONL, "w", encoding="utf-8") as f:
        for r in results:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")

    # 保存 CSV（utf-8-sig 让 Excel 正确显示中文）
    with open(OUTPUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["id", "类别", "问题", "参考要点", "模型回答"])
        for r in results:
            w.writerow([r["id"], r["category"], r["question"],
                        r["reference"], r["answer"]])

    print(f"\n完成：成功 {ok}/{len(results)} 条")
    print(f"已保存：{OUTPUT_JSONL} 和 {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
