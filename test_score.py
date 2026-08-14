import re

def norm(s):
  if not s:
    return ""
  s = str(s).lower()
  return re.sub(r'[^a-zA-Z0-9가-힣]', '', s)

files = ["MFE60_D_시험셋업.jpg", "MFE60_시험품.jpg", "MFE60_제어기.jpg"]
target_cap = "시험 셋업 (DUT)"
sec_header = "10.9.2 시험 사진"
cond_header = ""

cap_norm = norm(target_cap)
temp_ctx = cap_norm + norm(sec_header) + norm(cond_header)

print(f"cap_norm: {cap_norm}")
print(f"temp_ctx: {temp_ctx}")

for fn_raw in files:
    fn_raw = fn_raw.replace(".jpg", "")
    fn_norm = norm(fn_raw)
    fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
    
    score = len(fn_norm)
    
    has_dut_explicit = "dut" in fn_norm or bool(re.search(r'(^|[^a-z])d([^a-z]|$)', fn_clean))
    has_har_explicit = "har" in fn_norm or bool(re.search(r'(^|[^a-z])h([^a-z]|$)', fn_clean))
    has_dut_generic = "시험품" in fn_norm and not has_dut_explicit
    has_har_generic = "하네스" in fn_norm and not has_har_explicit
    
    ctx_has_dut_explicit = "dut" in temp_ctx
    ctx_has_dut_generic = "시험품" in temp_ctx
    ctx_has_har_explicit = "harness" in temp_ctx or "har" in temp_ctx
    ctx_has_har_generic = "하네스" in temp_ctx
    
    print(f"\n--- {fn_raw} ---")
    print(f"fn_clean: {fn_clean}")
    print(f"has_dut_explicit: {has_dut_explicit}")
    
    if ctx_has_dut_explicit:
        if has_dut_explicit: score += 500
        else: score -= 500
    elif ctx_has_dut_generic:
        if has_dut_generic: score += 200
        elif has_dut_explicit: score -= 500
        
    print(f"score: {score}")
