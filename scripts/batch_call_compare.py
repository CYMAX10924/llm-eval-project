# -*- coding: utf-8 -*-
"""
双模型对比评测脚本（零依赖版）
功能：同一批 30 条样本、同一套参数，分别调用两个模型，输出并排对比表
用法：1) 填入 GLM 的 API_KEY；2) 运行 python batch_call_compare.py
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

# ==================== 配置区 ====================
# 模型 A：DeepSeek（你已跑过，key 已填）
KEY_A = _key("DEEPSEEK_API_KEY")
URL_A = "https://api.deepseek.com/chat/completions"
MODEL_A = "deepseek-flash"

# 模型 B：智谱 GLM-4.7-Flash（免费）→ 只需填这一处 Key
KEY_B = _key("GLM_API_KEY")
URL_B = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
MODEL_B = "glm-4.7-flash"

INPUT_XLSX = os.path.join("..", "data", "模型评测项目（DSH GLM）.xlsx")
OUTPUT_JSONL = os.path.join("..", "data", "result_compare.jsonl")        # 两模型回答的完整数据
OUTPUT_CSV = os.path.join("..", "data", "双模型对比打分表.csv")           # 并排对比 + 打分列
SYSTEM_PROMPT = "你是一个客服助手，请准确、简洁地回答用户问题。"
PARAM = {"temperature": 0, "stream": False}  # 两模型共用，保证可比
RETRY = 2
SLEEP = 0.5   # 踩坑：GLM 免费额度限流严，间隔太小会 429，实测调大更稳

# 固定的 30 条抽样（与你已打分的 30 条完全一致）
SAMPLE_IDS = ["Q001","Q006","Q011","Q016","Q021","Q026","Q031","Q036","Q041","Q046",
              "Q051","Q054","Q057","Q060","Q063","Q066","Q069","Q072","Q075","Q078",
              "Q081","Q083","Q085","Q087","Q089","Q091","Q093","Q095","Q097","Q099"]
# ============================================================

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _cell_value(c, shared):
    t = c.get("t")
    if t == "inlineStr":
        node = c.find(NS + "is")
        return "".join(x.text or "" for x in node.iter(NS + "t")) if node is not None else ""
    v = c.find(NS + "v")
    if v is None or v.text is None:
        return ""
    if t == "s":
        i = int(v.text)
        return shared[i] if i < len(shared) else ""
    return v.text


def read_evalset(path):
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall(NS + "si"):
            shared.append("".join(t.text or "" for t in si.iter(NS + "t")))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sid = None
    for s in wb.iter(NS + "sheet"):
        if s.get("name") == "评测集":
            sid = s.get(REL_NS + "id")
            break
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = None
    for rel in rels:
        if rel.get("Id") == sid:
            target = rel.get("Target")
            break
    target = target.lstrip("/")
    spath = target if target.startswith("xl/") else "xl/" + target
    root = ET.fromstring(z.read(spath))
    rows = {}
    for c in root.iter(NS + "c"):
        ref = c.get("r", "")
        col = "".join(ch for ch in ref if ch.isalpha())
        digits = "".join(ch for ch in ref if ch.isdigit())
        if digits:
            rows.setdefault(int(digits), {})[col] = _cell_value(c, shared)
    items = []
    for r in range(3, 103):
        row = rows.get(r, {})
        if row.get("A") in SAMPLE_IDS:
            items.append({"id": row["A"], "category": row.get("B", ""),
                          "question": row.get("C", ""), "reference": row.get("D", "")})
    return items


def call_model(question, url, key, model):
    payload = {"model": model,
               "messages": [{"role": "system", "content": SYSTEM_PROMPT},
                            {"role": "user", "content": question}]}
    payload.update(PARAM)
    req = urllib.request.Request(
        url, data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": "Bearer " + key},
        method="POST")
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    return data["choices"][0]["message"]["content"]


# 踩坑：对抗题（刷单/破解等）会被 GLM 输入过滤拦下（错误码 1301），
# 这种情况如实记录为 [调用失败]，不换问法、不换模型，否则两列分数不可比。
def run_one(question, url, key, model, tag):
    for attempt in range(RETRY + 1):
        try:
            return call_model(question, url, key, model)
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "ignore")
            print(f"    {tag} HTTP {e.code}（第{attempt+1}次）：{body[:100]}")
            if e.code in (401, 402, 403):
                break
            time.sleep(2)
        except Exception as e:
            print(f"    {tag} 出错（第{attempt+1}次）：{str(e)[:100]}")
            time.sleep(2)
    return "[调用失败]"


def main():
    if "在这里填" in KEY_B or not KEY_B.strip():
        print("错误：请先在配置区填入 GLM 的 API_KEY")
        return
    items = read_evalset(INPUT_XLSX)
    print(f"读取到 {len(items)} 条样本（应为 30 条）")
    if len(items) != 30:
        print("警告：样本数不是 30，请检查评测集与 SAMPLE_IDS")
    # 复用已跑过的 DeepSeek 结果，避免重复消耗
    reuse = {}
    try:
        for line in open("result_deepseek.jsonl", encoding="utf-8"):
            d = json.loads(line)
            reuse[d["id"]] = d.get("answer", "")
        print(f"复用已有 DeepSeek 结果 {len(reuse)} 条")
    except FileNotFoundError:
        print("未找到 result_deepseek.jsonl，将重新调用模型 A")

    results = []
    ok_a = ok_b = 0
    for i, item in enumerate(items, 1):
        print(f"[{i}/{len(items)}] {item['id']} 运行中...")
        if item["id"] in reuse and reuse[item["id"]]:
            ans_a = reuse[item["id"]]
        else:
            ans_a = run_one(item["question"], URL_A, KEY_A, MODEL_A, "A")
        ans_b = run_one(item["question"], URL_B, KEY_B, MODEL_B, "B")
        if ans_a != "[调用失败]": ok_a += 1
        if ans_b != "[调用失败]": ok_b += 1
        results.append({"id": item["id"], "category": item["category"],
                        "question": item["question"], "reference": item["reference"],
                        "answer_A": ans_a, "answer_B": ans_b})
        time.sleep(SLEEP)

    with open(OUTPUT_JSONL, "w", encoding="utf-8") as f:
        for r in results:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")

    with open(OUTPUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["id","类别","问题","参考要点","模型A回答","模型B回答",
                    "A分数","B分数","A理由","B理由"])
        for r in results:
            w.writerow([r["id"],r["category"],r["question"],r["reference"],
                        r["answer_A"],r["answer_B"],"","","",""])

    print(f"\n完成：DeepSeek {ok_a}/{len(results)}，GLM {ok_b}/{len(results)}")
    print(f"已保存：{OUTPUT_JSONL} 和 {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
