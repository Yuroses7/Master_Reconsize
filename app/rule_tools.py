"""ขั้นที่ 4: เรียนรู้กฎใหม่แบบมีคนอนุมัติ

ลำดับงาน
  cleaner -> unknown_values.json -> rule_learner เรียก propose_rule -> pending_rules.json
  -> คนตรวจ -> approve_rules (เขียน rules.json) -> รัน clean_dataset ใหม่ กฎมีผล

ความปลอดภัย
  - propose_rule ตรวจว่า source ต้องมาจาก unknown_values จริง และ target ต้องอยู่ในรายการมาตรฐาน
  - เฉพาะ approve_rules เท่านั้นที่เขียน rules.json และต้องเรียกเมื่อผู้ใช้สั่งชัดเจนเท่านั้น
  - ใช้ผ่านบรรทัดคำสั่งได้ด้วย (คนเป็นผู้อนุมัติโดยไม่ผ่าน LLM):
      python -m app.rule_tools list
      python -m app.rule_tools approve P0001 P0002
      python -m app.rule_tools approve-all
      python -m app.rule_tools reject P0003
"""
import datetime as dt
import json
import sys
from pathlib import Path
import difflib

try:
    from . import cleaner
    from . import knowledge_tools as kt
except ImportError:  # รันแบบสคริปต์ธรรมดา
    import cleaner
    import knowledge_tools as kt

PENDING_FILE = kt.KNOWLEDGE_DIR / "pending_rules.json"
UNKNOWN_FILE = cleaner.OUT_DIR / "unknown_values.json"

KIND_TABLE = {"merchant": "merchant_alias", "province": "province_alias",
              "status": "status_alias", "employer": "employer_alias"}
CONFIDENCE = ("low", "medium", "high")


# ---------------- helpers ----------------
def _read_json(path, default):
    path = Path(path)
    if not path.exists():
        return default
    text = path.read_text(encoding="utf-8").strip()
    return json.loads(text) if text else default


def _write_json(path, data):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)


def _valid_targets(kind):
    if kind == "merchant":
        return sorted(cleaner.MERCHANT_MASTER)
    if kind == "province":
        return list(cleaner.PROVINCES)
    if kind == "status":
        return list(cleaner.STATUS_CANON)
    if kind == "employer":
        p = Path(UNKNOWN_FILE).parent / "clean_customers.csv"
        if not p.exists():
            return []
        import csv
        with open(p, newline="", encoding="utf-8-sig") as f:
            return sorted({r["employer_name"] for r in csv.DictReader(f) if r["employer_name"]})
    return []


def _covered(kind):
    """source (casefold) ที่มีกฎอยู่แล้ว หรือรออนุมัติ/ถูกปฏิเสธไปแล้ว (ไม่เสนอซ้ำ)"""
    table = KIND_TABLE[kind]
    done = {k.casefold() for k in _read_json(kt.RULES_FILE, {}).get(table, {})}
    pend = {p["source"].casefold() for p in _read_json(PENDING_FILE, [])
            if p["kind"] == kind and p["status"] in ("pending", "rejected")}
    return done, pend


# ---------------- tools สำหรับ rule_learner ----------------
def get_unknown_values(kind: str = "", limit: int = 20) -> dict:
    """อ่านค่าที่ cleaner ยังไม่รู้จัก (ยังไม่มีกฎ) จาก unknown_values.json เรียงตามจำนวนที่พบ

    ตัดค่าที่มีกฎแล้วหรือรออนุมัติอยู่ออกให้ ต้องรัน clean_dataset อย่างน้อยหนึ่งครั้งก่อน
    ชนิด employer จะมี candidates (ชื่อมาตรฐานที่ใกล้เคียง) แนบมาให้ ไม่ต้องเรียก get_valid_targets

    Args:
        kind: merchant | province | status | employer (ว่าง = ทุกชนิด)
        limit: จำนวนสูงสุดต่อชนิด (ไม่เกิน 40)
    """
    if not Path(UNKNOWN_FILE).exists():
        return {"status": "error", "message": "ยังไม่มี unknown_values.json ให้เรียก clean_dataset ก่อน"}
    limit = max(1, min(int(limit), 40))
    data = _read_json(UNKNOWN_FILE, {})
    valid_emp = _valid_targets("employer") if kind in ("", "employer") else []
    out = {}
    for k, items in data.items():
        if kind and k != kind or k not in KIND_TABLE:
            continue
        done, pend = _covered(k)
        todo = [i for i in items if i["value"].casefold() not in done | pend]
        shown = todo[:limit]
        if k == "employer":
            shown = [{**i, "candidates": difflib.get_close_matches(i["value"], valid_emp, n=3, cutoff=0.5)}
                     for i in shown]
        out[k] = {"remaining": len(todo), "items": shown}
    return {"status": "success", "unknown": out}

def get_valid_targets(kind: str) -> dict:
    """คืนรายการค่ามาตรฐานที่อนุญาตให้ใช้เป็น target ของกฎ (เช่น merchant master, รายชื่อจังหวัด)

    Args:
        kind: merchant | province | status | employer
    """
    targets = _valid_targets(kind)
    if kind == "employer" and len(targets) > 30:
        return {"status": "success", "kind": kind, "total": len(targets), "valid_targets": targets[:30],
                "note": "รายการยาว แสดงเฉพาะ 30 รายการแรก ให้ใช้ candidates จาก get_unknown_values"}
    return {"status": "success", "kind": kind, "valid_targets": targets}


def propose_rule(kind: str, source: str, target: str, evidence: str = "", confidence: str = "medium") -> dict:
    """เสนอกฎ alias ใหม่ลง pending_rules.json (ยังไม่มีผลจนกว่าคนจะอนุมัติ)

    ข้อบังคับ: source ต้องเป็นค่าจริงจาก get_unknown_values และ target ต้องอยู่ใน get_valid_targets
    เสนอเฉพาะกรณีมั่นใจ ถ้ากำกวมให้ข้าม ห้ามเดา

    Args:
        kind: merchant | province | status | employer
        source: ค่าที่ไม่รู้จักตามที่เห็นในข้อมูล (ตรงตัวอักษร)
        target: ค่ามาตรฐานที่ควรแปลงเป็น
        evidence: เหตุผลสั้น ๆ และ sample_keys ที่ดูประกอบ
        confidence: low | medium | high
    """
    kind, source, target = (kind or "").strip(), (source or "").strip(), (target or "").strip()
    if kind not in KIND_TABLE:
        return {"status": "error", "message": f"kind ต้องเป็นหนึ่งใน {list(KIND_TABLE)}"}
    if confidence not in CONFIDENCE:
        return {"status": "error", "message": f"confidence ต้องเป็นหนึ่งใน {list(CONFIDENCE)}"}
    valid = _valid_targets(kind)
    if target not in valid:
        return {"status": "error", "message": f"target '{target}' ไม่อยู่ในรายการมาตรฐาน", "valid_targets": valid}
    unknown = _read_json(UNKNOWN_FILE, {})
    if source not in {i["value"] for i in unknown.get(kind, [])}:
        return {"status": "error", "message": f"source '{source}' ไม่อยู่ใน unknown_values ของ {kind} (ห้ามเสนอค่าที่ไม่ได้เจอจริง)"}
    done, pend = _covered(kind)
    if source.casefold() in done:
        return {"status": "error", "message": "มีกฎนี้ที่อนุมัติแล้ว"}
    if source.casefold() in pend:
        return {"status": "error", "message": "มีข้อเสนอนี้รออนุมัติอยู่แล้ว หรือถูกปฏิเสธไปแล้ว"}
    pending = _read_json(PENDING_FILE, [])
    rid = f"P{len(pending) + 1:04d}"
    pending.append({"id": rid, "kind": kind, "source": source, "target": target, "evidence": evidence,
                    "confidence": confidence, "status": "pending",
                    "proposed_at": dt.datetime.now().isoformat(timespec="seconds")})
    _write_json(PENDING_FILE, pending)
    return {"status": "success", "id": rid, "kind": kind, "source": source, "target": target}


def list_pending_rules(limit: int = 30) -> dict:
    """แสดงข้อเสนอกฎที่รออนุมัติ (id, kind, source -> target, confidence, evidence) เริ่มจากรายการแรก

    Args:
        limit: จำนวนสูงสุดที่แสดง (count คือจำนวนรออนุมัติทั้งหมด)
    """
    pending = [p for p in _read_json(PENDING_FILE, []) if p["status"] == "pending"]
    return {"status": "success", "count": len(pending), "shown": min(len(pending), limit),
            "pending": pending[:limit]}


# ---------------- tools สำหรับการอนุมัติ (เรียกเมื่อผู้ใช้สั่งชัดเจนเท่านั้น) ----------------
def approve_rules(rule_ids: list[str]) -> dict:
    """อนุมัติข้อเสนอกฎตาม id แล้วเขียนเข้า knowledge/rules.json

    เรียกเฉพาะเมื่อผู้ใช้สั่งอนุมัติอย่างชัดเจนแล้วเท่านั้น (ห้ามอนุมัติเอง)
    หลังอนุมัติให้แนะนำให้รัน clean_dataset ใหม่เพื่อให้กฎมีผล

    Args:
        rule_ids: รายการ id เช่น ["P0001", "P0002"]
    """
    pending = _read_json(PENDING_FILE, [])
    rules = _read_json(kt.RULES_FILE, {})
    approved, skipped = [], []
    by_id = {p["id"]: p for p in pending}
    for rid in rule_ids:
        p = by_id.get(rid)
        if p is None or p["status"] != "pending":
            skipped.append({"id": rid, "reason": "ไม่พบ หรือไม่ได้อยู่สถานะ pending"})
            continue
        table = rules.setdefault(KIND_TABLE[p["kind"]], {})
        clash = next((k for k, v in table.items() if k.casefold() == p["source"].casefold() and v != p["target"]), None)
        if clash:
            skipped.append({"id": rid, "reason": f"ขัดแย้งกับกฎเดิม {clash} -> {table[clash]}"})
            continue
        table[p["source"]] = p["target"]
        p["status"] = "approved"
        p["approved_at"] = dt.datetime.now().isoformat(timespec="seconds")
        approved.append(rid)
    _write_json(kt.RULES_FILE, rules)
    _write_json(PENDING_FILE, pending)
    return {"status": "success", "approved": approved, "skipped": skipped,
            "next_step": "รัน clean_dataset ใหม่เพื่อให้กฎมีผล"}


def reject_rules(rule_ids: list[str], reason: str = "") -> dict:
    """ปฏิเสธข้อเสนอกฎตาม id (เก็บประวัติไว้ ไม่ลบ)

    Args:
        rule_ids: รายการ id ที่ต้องการปฏิเสธ
        reason: เหตุผล (ถ้ามี)
    """
    pending = _read_json(PENDING_FILE, [])
    rejected, skipped = [], []
    by_id = {p["id"]: p for p in pending}
    for rid in rule_ids:
        p = by_id.get(rid)
        if p is None or p["status"] != "pending":
            skipped.append({"id": rid, "reason": "ไม่พบ หรือไม่ได้อยู่สถานะ pending"})
            continue
        p["status"], p["reject_reason"] = "rejected", reason
        rejected.append(rid)
    _write_json(PENDING_FILE, pending)
    return {"status": "success", "rejected": rejected, "skipped": skipped}


# ---------------- CLI: คนเป็นผู้อนุมัติ ----------------
def _cli(argv):
    cmd = argv[0] if argv else "list"
    if cmd == "list":
        r = list_pending_rules()
        for p in r["pending"]:
            print(f"{p['id']}  [{p['kind']}] {p['source']!r} -> {p['target']!r}  ({p['confidence']})  {p['evidence']}")
        print(f"รออนุมัติ {r['count']} รายการ")
    elif cmd == "approve":
        print(approve_rules(argv[1:]))
    elif cmd == "approve-all":
        ids = [p["id"] for p in list_pending_rules()["pending"]]
        print(approve_rules(ids))
    elif cmd == "reject":
        print(reject_rules(argv[1:]))
    else:
        print(__doc__)


if __name__ == "__main__":
    _cli(sys.argv[1:])
