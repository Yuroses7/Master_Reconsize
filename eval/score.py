"""ขั้นที่ 6: ให้คะแนนทั้งระบบเทียบเฉลย defect_log.csv

ใช้ (จากรากโปรเจกต์ ใน .venv):
    python eval/score.py                         # ให้คะแนนผลล่าสุดใน output/
    python eval/score.py --label before_rules    # บันทึกคะแนนไว้ที่ eval/scores/before_rules.json
    python eval/score.py --compare before_rules  # เทียบกับรอบที่บันทึกไว้ (เห็นว่าเรียนรู้แล้วดีขึ้นเท่าไร)

อ่านเฉพาะผลลัพธ์ (flags.csv, findings.csv) กับเฉลย ไม่เรียก agent และ agent ต้องไม่อ่านไฟล์นี้หรือ defect_log.csv
คำนวณที่ระดับ (ตาราง, key ของแถว, ชนิดปัญหา) ไม่แยกระดับคอลัมน์
  recall    = จับปัญหาที่ฉีดไว้ได้กี่ %
  precision = ธงที่ระบบให้ ตรงกับปัญหาที่ฉีดไว้กี่ %
"""
import argparse
import csv
import datetime as dt
import hashlib
import json
import sys
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# ชนิดที่ตรวจในขั้น relationship ไม่ใช่ขั้น clean: ชนิด -> (ชนิดใน findings.csv, ตารางในเฉลย)
REL_TYPES = {"BALANCE_MISMATCH_VS_TXN": ("BALANCE_MISMATCH_VS_TXN", "billing"),
             "INCOME_MISMATCH_VS_STATEMENT": ("INCOME_MISMATCH_VS_STATEMENT", "customers")}


def read(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def find_defects(arg):
    for p in ([Path(arg)] if arg else []) + [ROOT / "eval" / "defect_log.csv", ROOT / "app" / "defect_log.csv",
                                             ROOT / "defect_log.csv"]:
        if p.exists():
            return p
    sys.exit("ไม่พบ defect_log.csv (วางไว้ที่ eval/ หรือระบุ --defects path)")


def score(defects, flags, findings):
    exp = defaultdict(set)
    for d in defects:
        exp[d["defect_type"]].add((d["dataset"], d["row_key"]))
    got = defaultdict(set)
    for f in flags:
        got[f["flag"]].add((f["dataset"], f["row_key"]))
    for dtype, (ftype, ds) in REL_TYPES.items():
        # ใช้เฉพาะที่ "อธิบายไม่ได้" เป็นผลตรวจจับ ที่อธิบายได้แล้วคือผลจากข้อมูลสกปรกอื่น
        got[dtype] = {(ds, x["key"]) for x in findings
                      if x["type"] == ftype and x["explained_by"] in ("", "UNEXPLAINED")}
    out = {}
    for t, e in exp.items():
        g = got.get(t, set())
        tp = len(e & g)
        out[t] = {"expected": len(e), "detected": len(g), "tp": tp,
                  "recall": round(tp / len(e), 4), "precision": round(tp / len(g), 4) if g else None,
                  "stage": "relationship" if t in REL_TYPES else "clean"}
    extra = {t: len(v) for t, v in got.items() if t not in exp}
    tp_all, e_all = sum(v["tp"] for v in out.values()), sum(v["expected"] for v in out.values())
    g_all = sum(v["detected"] for v in out.values())
    overall = {"recall": round(tp_all / e_all, 4), "precision": round(tp_all / g_all, 4) if g_all else None,
               "expected": e_all, "detected": g_all, "tp": tp_all}
    return out, extra, overall


def pct(x):
    return "   -  " if x is None else f"{x * 100:5.1f}%"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--defects")
    ap.add_argument("--output", default=str(ROOT / "output"), help="โฟลเดอร์ output (มี clean/ และ relationships/)")
    ap.add_argument("--label", help="บันทึกคะแนนรอบนี้ไว้ใช้เทียบ")
    ap.add_argument("--compare", help="เทียบกับ label ที่เคยบันทึก")
    a = ap.parse_args()
    out_dir = Path(a.output)
    flags_p, find_p = out_dir / "clean" / "flags.csv", out_dir / "relationships" / "findings.csv"
    if not flags_p.exists():
        sys.exit(f"ไม่พบ {flags_p} ให้สั่ง agent clean ข้อมูลก่อน")
    defects_path = find_defects(a.defects)
    defects_sha = hashlib.md5(defects_path.read_bytes()).hexdigest()[:12]
    defects = read(defects_path)
    flags = read(flags_p)
    findings = read(find_p) if find_p.exists() else []
    if not findings:
        print("หมายเหตุ: ไม่พบ findings.csv ชนิดข้ามตารางจะได้ 0 (ให้สั่ง relationship_agent วิเคราะห์ก่อน)\n")
    res, extra, overall = score(defects, flags, findings)

    base = None
    if a.compare:
        bp = ROOT / "eval" / "scores" / f"{a.compare}.json"
        if not bp.exists():
            sys.exit(f"ไม่พบ {bp}")
        snap = json.loads(bp.read_text(encoding="utf-8"))
        base = snap["per_type"]
        if snap.get("defects_sha") != defects_sha:
            print("⚠ คำเตือน: รอบที่บันทึกไว้ใช้เฉลยคนละฉบับกับตอนนี้ Δrecall ด้านล่างเชื่อถือไม่ได้ "
                  "ให้รันรอบก่อนหน้าใหม่ด้วยเฉลยฉบับปัจจุบัน\n")

    print(f"เฉลย {len(defects):,} จุด | flags {len(flags):,} แถว | findings {len(findings):,} แถว")
    hdr = f"{'defect_type':34s}{'stage':13s}{'exp':>6s}{'got':>6s}{'recall':>8s}{'prec':>8s}"
    print(hdr + (f"{'Δrecall':>9s}" if base else ""))
    for t, v in sorted(res.items(), key=lambda kv: (kv[1]["recall"], -kv[1]["expected"])):
        line = f"{t:34s}{v['stage']:13s}{v['expected']:6d}{v['detected']:6d}{pct(v['recall']):>8s}{pct(v['precision']):>8s}"
        if base:
            b = base.get(t)
            line += f"{(v['recall'] - b['recall']) * 100:+8.1f}%" if b else "      new"
        print(line)
    print(f"\nรวม  recall {pct(overall['recall']).strip()}  precision {pct(overall['precision']).strip()}"
          f"  (จับถูก {overall['tp']:,} จาก {overall['expected']:,} จุด)")
    if extra:
        print("ชนิดธงที่ระบบให้แต่ไม่อยู่ในเฉลย (ตรวจว่าเป็น false positive หรือเฉลยขาด):",
              ", ".join(f"{k}={v}" for k, v in sorted(extra.items(), key=lambda kv: -kv[1])))
    weak = [t for t, v in res.items() if v["recall"] < 0.9]
    if weak:
        print("recall ต่ำกว่า 90%:", ", ".join(sorted(weak)))
    if a.label:
        sp = ROOT / "eval" / "scores"
        sp.mkdir(parents=True, exist_ok=True)
        (sp / f"{a.label}.json").write_text(json.dumps(
            {"label": a.label, "defects_sha": defects_sha, "time": dt.datetime.now().isoformat(timespec="seconds"),
             "overall": overall, "per_type": res}, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"บันทึกคะแนนที่ eval/scores/{a.label}.json")


if __name__ == "__main__":
    main()
