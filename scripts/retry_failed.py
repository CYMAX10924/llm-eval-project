# -*- coding: utf-8 -*-
"""
只重跑 GLM 调用失败的条目（补丁脚本，零依赖）
功能：读取 result_compare.jsonl → 找出 answer_B 为 [调用失败] 的条目 → 重新调用 GLM → 写回
用法：确认 batch_call_compare.py 里的 KEY_B 已填好后，运行 python retry_failed.py
"""
import json
import time
import urllib.request
import urllib.error

# 密钥从环境变量读取，切勿写死在代码中
import os as _os
def _key(name):
    v = _os.environ.get(name, "")
    if not v:
        raise SystemExit("缺少环境变量 %s，请先设置后再运行（不要把密钥写进代码）" % name)
    return v


# ===== 与 batch_call_compare.py 保持一致的配置 =====
KEY_B = _key("GLM_API_KEY")      # 与 batch_call_compare.py 用同一个环境变量
URL_B = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
MODEL_B = "glm-4.7-flash"
SYSTEM_PROMPT = "你是一个客服助手，请准确、简洁地回答用户问题。"
PARAM = {"temperature": 0, "stream": False}
DATA = "result_compare.jsonl"
RETRY = 5          # 踩坑：限流时 2 次重试不够，加大到 5 次
# 遇到 429 会指数退避等待 30/60/90 秒；曾经连夜试都不通，第二天就好了——限流有窗口期
SLEEP = 8          # 每条间隔 8 秒，避开限流（4 条约 1 分钟）
# =================================================

def call(question):
    payload = {"model": MODEL_B,
               "messages": [{"role": "system", "content": SYSTEM_PROMPT},
                            {"role": "user", "content": question}]}
    payload.update(PARAM)
    req = urllib.request.Request(
        URL_B, data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": "Bearer " + KEY_B},
        method="POST")
    with urllib.request.urlopen(req, timeout=90) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    return data["choices"][0]["message"]["content"]

def main():
    if "在这里填" in KEY_B or not KEY_B.strip():
        print("错误：请先填入 GLM 的 API_KEY")
        return
    rows = [json.loads(line) for line in open(DATA, encoding="utf-8")]
    failed = [r for r in rows if r.get("answer_B") == "[调用失败]"]
    print(f"待重跑 {len(failed)} 条")
    if not failed:
        print("没有失败条目，无需重跑")
        return
    for r in failed:
        print(f"重跑 {r['id']} ...")
        for attempt in range(RETRY + 1):
            try:
                ans = call(r["question"])
                r["answer_B"] = ans
                print(f"  成功，回答 {len(ans)} 字")
                break
            except urllib.error.HTTPError as e:
                body = e.read().decode("utf-8", "ignore")
                print(f"  HTTP {e.code}（第{attempt+1}次）：{body[:160]}")
                if e.code in (401, 402, 403):
                    print("  认证/余额问题，停止重试")
                    break
                if e.code == 429:
                    wait = 30 * (attempt + 1)   # 限流时等 30/60/90 秒再试
                    print(f"  限流，等待 {wait} 秒后重试")
                    time.sleep(wait)
                else:
                    time.sleep(SLEEP * (attempt + 1))
            except Exception as e:
                print(f"  出错（第{attempt+1}次）：{str(e)[:160]}")
                time.sleep(SLEEP * (attempt + 1))
        time.sleep(SLEEP)

    with open(DATA, "w", encoding="utf-8") as f:
        for r in rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")
    still = sum(1 for r in rows if r.get("answer_B") == "[调用失败]")
    print(f"\n写回完成，仍有 {still} 条失败")
    if still == 0:
        print("全部成功！现在重新生成对比表即可")

if __name__ == "__main__":
    main()
