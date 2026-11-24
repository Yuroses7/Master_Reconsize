"""ตัวช่วยคุมจำนวน token ที่ส่งให้โมเดล (ใช้กับ before_model_callback / after_tool_callback)"""
import json
import time

MAX_TOOL_CHARS = 20000  # ผลลัพธ์ของ tool ที่ยาวกว่านี้จะถูกตัดก่อนส่งให้โมเดล
_recent = []  # (เวลา, จำนวนตัวอักษรของคำขอ) ในช่วง 60 วินาทีล่าสุด


def _chars(value):
    return len(str(value)) if value else 0


def log_request_size(callback_context, llm_request):
    """พิมพ์ขนาดโดยประมาณของคำขอที่กำลังส่งให้โมเดล และจำนวนคำขอในช่วง 60 วินาทีล่าสุด"""
    try:
        history = 0
        for content in llm_request.contents or []:
            for p in content.parts or []:
                history += len(getattr(p, "text", None) or "")
                fr = getattr(p, "function_response", None)
                if fr:
                    history += _chars(fr.response)
                fc = getattr(p, "function_call", None)
                if fc:
                    history += _chars(fc.args)
                inline = getattr(p, "inline_data", None)
                if inline and inline.data:
                    history += len(inline.data)
        cfg = getattr(llm_request, "config", None)
        instruction = _chars(getattr(cfg, "system_instruction", None))
        tools = _chars(getattr(cfg, "tools", None))
        total = history + instruction + tools
        now = time.time()
        _recent.append((now, total))
        _recent[:] = [r for r in _recent if now - r[0] < 60]
        print(f"[size] agent={callback_context.agent_name} history≈{history:,} instruction≈{instruction:,} "
              f"tools≈{tools:,} total≈{total:,} chars | last60s: {len(_recent)} calls, "
              f"{sum(r[1] for r in _recent):,} chars", flush=True)
    except Exception as e:  # ห้ามให้ตัวช่วยนี้ทำ agent พัง
        print("[size] error:", e, flush=True)
    return None


def limit_tool_output(tool, args, tool_context, tool_response):
    """ตัดผลลัพธ์ tool ที่ยาวเกินไปก่อนส่งให้โมเดล เพื่อไม่ให้เกินโควตา token ต่อนาที"""
    try:
        text = json.dumps(tool_response, ensure_ascii=False, default=str)
    except Exception:
        return None
    if len(text) <= MAX_TOOL_CHARS:
        return None
    print(f"[limit] {tool.name}: {len(text):,} chars -> truncated", flush=True)
    return {
        "status": "truncated",
        "original_chars": len(text),
        "preview": text[:MAX_TOOL_CHARS],
        "note": "ผลลัพธ์ยาวเกินไป ถูกตัดเพื่อประหยัดโควตา อย่าสรุปว่านี่คือข้อมูลครบถ้วน "
                "ให้แจ้งผู้ใช้ว่าข้อมูลถูกตัด และเสนอให้ส่งออกเป็นไฟล์รายงานแทน",
    }