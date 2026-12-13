#!/usr/bin/env python3
"""微信聊天记录分析：导出文件 -> metrics.json（供可视化 HTML 使用）

支持输入：
  - Alpha / weflow / CipherTalk 导出的 JSON（多种字段名自动适配）
  - Excel 导出的 CSV（需含时间、发送者、内容列，列名自动识别）
  - 纯文本 TXT（每行含时间戳与发送者的常见格式，尽力解析）

用法：python3 analyze.py <导出文件> [我的标识] [她的标识]
输出：同目录 metrics.json
只用标准库，本地运行，不联网。
"""
import csv, json, re, sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

NICKNAMES = ["宝宝", "宝贝", "老婆", "老公", "亲爱的", "学长", "学妹", "媳妇", "对象"]
STOP = set("的了是我你他她它我们你们他们这那有没不也都就还很到在和与及或但如果因为所以然后"
           "一个什么怎么为什么可以没有就是这样那样知道觉得真的现在时候今天明天昨天啊呀呢吧吗"
           "嗯哦哈嘿喂啦嘛么之于被把让给对从向往上下里外中前后左右大小多少好坏对错行不行"
           "哈哈哈哈哈".split())
# 上面的哈哈单独统计，不进词频
TYPE_MAP = {1: "text", 3: "image", 34: "voice", 43: "video", 47: "sticker",
            49: "link", 10000: "system", 42: "card", 48: "location"}

def parse_time(v):
    if v is None: return None
    if isinstance(v, (int, float)):
        ts = v / 1000 if v > 1e12 else v
        try: return datetime.fromtimestamp(ts)
        except Exception: return None
    s = str(v).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M",
                "%Y/%m/%d %H:%M", "%Y-%m-%dT%H:%M:%S"):
        try: return datetime.strptime(s[:19], fmt)
        except Exception: pass
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if m:
        y, mo, d, h, mi, sec = m.groups()
        return datetime(int(y), int(mo), int(d), int(h), int(mi), int(sec or 0))
    return None

def pick(d, keys):
    for k in keys:
        if k in d and d[k] not in (None, ""): return d[k]
    return None

def load_json(path):
    raw = json.loads(Path(path).read_text(encoding="utf-8", errors="ignore"))
    items = raw if isinstance(raw, list) else \
        pick(raw, ["messages", "data", "records", "list", "chatRecords"]) or []
    out = []
    for it in items:
        if not isinstance(it, dict): continue
        t = parse_time(pick(it, ["time", "timestamp", "createTime", "CreateTime",
                                 "datetime", "date", "msgTime", "sendTime"]))
        sender = pick(it, ["sender", "from", "talker", "isSend", "is_sender",
                           "senderName", "fromUser", "role", "direction"])
        content = pick(it, ["content", "text", "message", "msg", "body", "strContent"]) or ""
        mtype = pick(it, ["type", "msgType", "messageType", "Type"])
        if isinstance(mtype, (int, float)):
            mtype = TYPE_MAP.get(int(mtype), "other")
        elif mtype:
            mtype = str(mtype).lower()
            mtype = {"文本": "text", "图片": "image", "语音": "voice", "视频": "video",
                     "表情": "sticker", "链接": "link"}.get(mtype, mtype)
        else:
            mtype = "text" if content else "other"
        if t: out.append({"time": t, "sender": str(sender), "content": str(content),
                          "type": mtype})
    return out

def load_csv(path):
    out = []
    with open(path, encoding="utf-8-sig", errors="ignore", newline="") as f:
        rows = list(csv.DictReader(f))
    if not rows: return out
    cols = rows[0].keys()
    def find(cands):
        for c in cols:
            if any(k in c for k in cands): return c
    ct = find(["时间", "time", "date", "日期"])
    cs = find(["发送", "sender", "from", "talker", "昵称", "name"])
    cc = find(["内容", "content", "text", "message", "消息"])
    cty = find(["类型", "type"])
    for r in rows:
        t = parse_time(r.get(ct)) if ct else None
        if t:
            out.append({"time": t, "sender": str(r.get(cs, "")),
                        "content": str(r.get(cc, "") or ""),
                        "type": str(r.get(cty, "text") or "text")})
    return out

def load_txt(path):
    out, pat = [], re.compile(
        r"(\d{4}[-/]\d{1,2}[-/]\d{1,2}[ T]\d{1,2}:\d{2}(?::\d{2})?)\s*[-—:：]?\s*([^:：]{1,30})[:：]\s*(.*)")
    for line in Path(path).read_text(encoding="utf-8", errors="ignore").splitlines():
        m = pat.match(line.strip())
        if m:
            t = parse_time(m.group(1))
            if t: out.append({"time": t, "sender": m.group(2).strip(),
                              "content": m.group(3), "type": "text"})
    return out

def main():
    if len(sys.argv) < 2:
        print(__doc__); return
    path = sys.argv[1]
    ext = Path(path).suffix.lower()
    msgs = load_json(path) if ext == ".json" else \
           load_csv(path) if ext == ".csv" else load_txt(path)
    msgs = [m for m in msgs if m["type"] != "system"]
    msgs.sort(key=lambda m: m["time"])
    if not msgs:
        print("没解析出消息，请确认导出格式（JSON/CSV/TXT）"); return

    senders = Counter(m["sender"] for m in msgs)
    top = [s for s, _ in senders.most_common(2)]
    me = sys.argv[2] if len(sys.argv) > 2 else None
    her = sys.argv[3] if len(sys.argv) > 3 else None
    # isSend 类标识：1/true 是我，0/false 是她
    if me is None and set(top) <= {"1", "0", "True", "False", "true", "false"}:
        me = next((s for s in top if s in ("1", "True", "true")), top[0])
        her = next((s for s in top if s != me), top[-1])
    me = me or top[0]; her = her or (top[1] if len(top) > 1 else top[0])
    for m in msgs:
        m["who"] = "me" if m["sender"] == me else "her"

    daily = Counter(m["time"].strftime("%Y-%m-%d") for m in msgs)
    days_sorted = sorted(daily)
    longest = cur = 1
    for a, b in zip(days_sorted, days_sorted[1:]):
        if (datetime.fromisoformat(b) - datetime.fromisoformat(a)).days == 1:
            cur += 1; longest = max(longest, cur)
        else: cur = 1
    hourly = {"me": [0]*24, "her": [0]*24}
    weekly = {"me": [0]*7, "her": [0]*7}
    types = Counter(); first_open = Counter(); replies = {"me": [], "her": []}
    prev = None
    for m in msgs:
        hourly[m["who"]][m["time"].hour] += 1
        weekly[m["who"]][m["time"].weekday()] += 1
        types[m["type"]] += 1
        if prev is None or (m["time"] - prev["time"]) > timedelta(hours=6):
            first_open[m["who"]] += 1
        elif m["who"] != prev["who"]:
            gap = (m["time"] - prev["time"]).total_seconds() / 60
            if gap < 360: replies[m["who"]].append(gap)
        prev = m
    def med(xs):
        xs = sorted(xs); return round(xs[len(xs)//2], 1) if xs else None

    texts = [m["content"] for m in msgs if m["type"] == "text" and m["content"]]
    words = Counter()
    for t in texts:
        t = re.sub(r"\[.*?\]", "", t)
        for n in (2, 3):
            for i in range(len(t) - n + 1):
                w = t[i:i+n]
                if re.fullmatch(r"[\u4e00-\u9fff]+", w) and w not in STOP \
                   and not all(c in "哈嗯哦啊呀" for c in w):
                    words[w] += 1
    # 去掉被更长词完全覆盖的短词（粗略）
    top_words = [(w, c) for w, c in words.most_common(300) if c >= 5][:60]

    start = msgs[0]["time"].date()
    nick = {}
    for name in NICKNAMES:
        total = sum(1 for t in texts if name in t)
        if total == 0: continue
        weeks = defaultdict(int)
        for m in msgs:
            if m["type"] == "text" and name in m["content"]:
                weeks[(m["time"].date() - start).days // 7] += 1
        n_weeks = (msgs[-1]["time"].date() - start).days // 7 + 1
        nick[name] = {"total": total,
                      "weekly": [weeks.get(i, 0) for i in range(n_weeks)]}

    metrics = {
        "me": me, "her": her,
        "start": msgs[0]["time"].strftime("%Y-%m-%d"),
        "end": msgs[-1]["time"].strftime("%Y-%m-%d"),
        "total": len(msgs),
        "by_who": dict(Counter(m["who"] for m in msgs)),
        "active_days": len(daily), "longest_streak": longest,
        "daily": dict(sorted(daily.items())),
        "hourly": hourly, "weekly": weekly,
        "types": dict(types),
        "first_open": dict(first_open),
        "reply_median_min": {k: med(v) for k, v in replies.items()},
        "goodnight": sum(1 for t in texts if "晚安" in t),
        "goodmorning": sum(1 for t in texts if "早安" in t),
        "top_words": top_words,
        "nicknames": nick,
        "busiest_day": max(daily.items(), key=lambda kv: kv[1]),
    }
    out = Path(path).with_name("metrics.json")
    out.write_text(json.dumps(metrics, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"共 {len(msgs)} 条，{metrics['start']} ~ {metrics['end']}，"
          f"活跃 {len(daily)} 天，最长连续 {longest} 天")
    print(f"发送者分布：{dict(senders.most_common(4))}（me={me}, her={her}）")
    print(f"已写入 {out}")

if __name__ == "__main__":
    main()
