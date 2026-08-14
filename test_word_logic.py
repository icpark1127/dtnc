import os, re

def norm(text):
    if not text: return ""
    return str(text).lower().replace(" ", "").replace("_", "").replace("-", "")

def test_word_matching(fpath, cap_text, sec_header, cond_header, target_dir):
    print(f"\n--- Testing {fpath} for {cap_text} ---")
    used_images = set()
    fn_raw = os.path.splitext(os.path.basename(fpath))[0]
    fn_norm = norm(fn_raw)
    fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
    cap_norm = norm(cap_text)
    
    # Loop 3 Part B
    best_match = None
    best_score = -1
    
    score = 0
    is_match = False
    
    # 1872: cap_norm modifier
    cap_norm_mod = cap_norm
    if "시험품" in cap_norm_mod or "dut" in cap_norm_mod:
        cap_norm_mod += "dut시험품"
        cap_norm_mod = cap_norm_mod.replace("셋업", "").replace("setup", "")
        
    print(f"cap_norm_mod: {cap_norm_mod}, fn_clean: {fn_clean}")
    
    if (fn_clean and fn_clean in cap_norm_mod) or (cap_norm_mod and fn_norm in cap_norm_mod):
        is_match = True
        
    if not is_match:
        synonyms = [["셋업", "setup"], ["시험품", "dut"]]
        for syn_list in synonyms:
            if any(k in cap_norm_mod for k in syn_list) and any(k in fn_clean for k in syn_list):
                is_match = True
                break
                
    if is_match:
        score = len(fn_norm)
        
    print(f"Part B init - is_match: {is_match}, score: {score}")
    
    # MFE logic
    if "mfi" in (target_dir.lower() if target_dir else fn_norm): pass
    if "bci" in (target_dir.lower() if target_dir else fn_norm): pass
    
    if score > best_score:
        best_score = score
        best_match = fpath
        
    print(f"Part B best_score: {best_score}")

test_word_matching("BCI_시험품.jpg", "BCI 시험품 셋업", "BCI 시험", "", "BCI")
test_word_matching("BCI_시험셋업.jpg", "BCI 시험셋업", "BCI 시험", "", "BCI")
