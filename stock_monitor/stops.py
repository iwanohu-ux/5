#!/usr/bin/env python3
"""保有銘柄の逆指値を3段階で出す(売りを段階的に狙うため)。

各段階の値段 = 買った後の最高終値 - N x ATR(22日)。一度上がったら下げない(ラチェット)。
  通常の銘柄: ① 2×ATR(浅い) ② 3×ATR(ルールの売りライン) ③ 4×ATR(深い)
  コア銘柄(atr_mult 4.0): ① 3×ATR ② 4×ATR(ルール) ③ 5×ATR
株数は3つに分ける(8株 → 3・3・2)。2株なら①②に1株ずつ、1株なら②だけ。
ルールの売りライン(②)がすでに終値より上(ルール上は売り)の銘柄は、3段階とも基準を置き換える。
終値より上の逆指値は置いた瞬間に売れるため:
  まず「直近22日の最高終値 - N x ATR」(※)、それでも②が終値より上なら「終値 - N x ATR」(※※)。
置き換えた値段は毎日上下する目安で、引き上げ(⬆️)の印は付けない。

使い方:
  python3 stops.py --mode morning   # 毎朝: 前日の終値で計算し、上がった段階に印
  python3 stops.py --mode evening   # 夜: 取引開始前の確認用(同じ値段)
  python3 stops.py --mode auto      # 日本時間の正午前なら朝、正午以降なら夜。取引のない日は SKIP とだけ出す
出力は毎回出す(通知用)。注文は出さない。
通知する銘柄は config.json の "stop_alerts"(銘柄の一覧)で選ぶ。書いていなければ保有銘柄すべて。
"""
import argparse
import datetime as dt
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import monitor as M  # noqa: E402


def split_shares(n):
    """株数を3段階に分ける。戻り値は [①, ②, ③] の株数(0は置かない)。"""
    if n <= 0:
        return [0, 0, 0]
    if n == 1:
        return [0, 1, 0]
    if n == 2:
        return [1, 1, 0]
    base, extra = divmod(n, 3)
    return [base + (1 if i < extra else 0) for i in range(3)]


def recent_level(rows, atr, m, back=0):
    """直近22日の最高終値 - m x ATR(back日前の時点)。"""
    i = len(rows) - 1 - back
    if i < 21 or atr[i] is None:
        return None
    return max(r["close"] for r in rows[i - 21:i + 1]) - m * atr[i]


def stages(h, rows, cfg):
    """3段階それぞれの (倍率, 今日の値段, 前日の値段, 基準) を返す。
    基準は1銘柄で1つ: '買後'(買った後の最高値) / '直近'(直近22日の最高値) / '終値'(今の終値)。"""
    core = h.get("atr_mult", cfg["atr_mult"])
    mults = (core - 1, core, core + 1)
    atr = M.atr_series(rows, cfg["atr_period"])
    close = rows[-1]["close"]
    after = []
    for m in mults:
        hist = M.analyze_holding(dict(h, atr_mult=m), rows, cfg)
        after.append((hist[-1][3], hist[-2][3] if len(hist) >= 2 else None) if hist else (None, None))
    if after[1][0] is None:
        return [(m, None, None, None) for m in mults]
    if after[1][0] < close:  # ルールの売りラインの上にいる: 買った後の基準のまま
        return [(m, t, p, "買後") for m, (t, p) in zip(mults, after)]
    recent = [recent_level(rows, atr, m) for m in mults]
    if recent[1] is not None and recent[1] < close:
        return [(m, t, None, "直近") for m, t in zip(mults, recent)]
    return [(m, close - m * atr[-1], None, "終値") for m in mults]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--mode", choices=["morning", "evening", "auto"], default="morning")
    ap.add_argument("--config", default=os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json"))
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding="utf-8"))
    if a.mode == "auto":
        jst = dt.datetime.now(dt.timezone(dt.timedelta(hours=9)))
        holidays = set(cfg.get("market_holidays", []))
        if jst.hour < 12:
            a.mode = "morning"
            us_day = jst.date() - dt.timedelta(days=1)  # 日本の朝 = 米国の前日の引け後
        else:
            a.mode = "evening"
            us_day = jst.date()  # 日本の夜 = 米国の同じ日の取引開始前
        if us_day.weekday() >= 5 or us_day.isoformat() in holidays:
            print(f"SKIP: 米国市場は {us_day.isoformat()} は取引なし")
            return
    today = dt.date.today()
    end = today.isoformat()

    lines, changed, broken_any, errors = [], [], [], []
    asof = None
    pick = cfg.get("stop_alerts")
    targets = [h for h in cfg["holdings"] if pick is None or h["symbol"] in pick]
    for h in targets:
        sym = h["symbol"]
        start = (dt.date.fromisoformat(h["entry"]) - dt.timedelta(days=60)).isoformat()
        try:
            rows = M.fetch(sym, start, end)
        except Exception as e:  # noqa: BLE001
            errors.append(f"{sym}: データ取得失敗 ({e})")
            continue
        st = stages(h, rows, cfg)
        if all(x[1] is None for x in st):
            lines.append(f"{sym}: 購入日({h['entry']})の終値待ち")
            continue
        close, date = rows[-1]["close"], rows[-1]["date"]
        asof = max(asof or date, date)
        qty = split_shares(int(h["shares"]))
        parts, up, broken = [], False, []
        rule_broken = False
        for i, ((m, t, p, basis), q) in enumerate(zip(st, qty)):
            if i == 1 and basis != "買後":
                rule_broken = True
            if q == 0 or t is None:
                continue
            mark = "①②③"[i]
            raised = p is not None and t > p + 0.005 and t < close
            up = up or raised
            tag = "(ルール)" if i == 1 and basis == "買後" else ""
            note = {"直近": "※", "終値": "※※"}.get(basis, "")
            arrow = f" ⬆️前日${p:.2f}" if raised else ""
            if close < t:
                broken.append(mark)
            parts.append(f"{mark}{q}株 ${t:.2f}{note} [{m:g}×ATR{tag}, 終値の{(t / close - 1) * 100:+.1f}%]{arrow}")
        head = f"{sym} {int(h['shares'])}株 終値${close:.2f}({date})"
        if rule_broken:
            head += " 🔴ルール上は売り(買った後の売りラインを割っている)。段階は" + ("直近22日の最高値" if st[1][3] == "直近" else "今の終値") + "からの目安"
            broken_any.append(sym)
        if broken:
            head += f" ⚠️{''.join(broken)}は終値より上(置くとすぐ売れる)"
        if up:
            changed.append(sym)
        lines.append(head + "\n    " + "\n    ".join(parts))

    title = "【逆指値の値段 朝】" if a.mode == "morning" else "【逆指値の確認 夜・取引開始前】"
    if not targets:
        print("SKIP: 通知する銘柄がない(stop_alerts が空)")
        return
    summary = [f"{title}{asof or ''}の終値で計算",
               "引き上げあり: " + (", ".join(changed) if changed else "なし") + " → SBIの逆指値を新しい値段に",
               "ルール上は売り(売りライン割れ): " + (", ".join(broken_any) if broken_any else "なし")]
    if a.mode == "evening":
        summary.append("値段は前日の終値で計算したもの。今夜の取引中に変わることはない")
    print("\n".join(summary))
    print("\n".join(lines))
    if errors:
        print("⚠️仕組みの異常:", *errors, sep="\n")


if __name__ == "__main__":
    main()
