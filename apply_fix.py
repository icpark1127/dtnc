import os
filepath = "automation.py"
with open(filepath, "r", encoding="utf-8") as f:
    content = f.read()

# Replace block 1 (around 2239)
content = content.replace(
    'is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업"])\n                      if is_data_space and not is_setup_space:\n                        if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                          continue',
    'is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업", "시험품", "dut", "lisn", "harness", "하네스", "충전기", "배터리", "battery", "can", "캔", "photo", "사진"])\n                      if not is_setup_space:\n                        if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                          score -= 1000\n                      if is_data_space and not is_setup_space:'
)

# Replace block 2 (around 2494)
content = content.replace(
    'is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업"])\n                      if is_data_space and not is_setup_space:\n                        if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                          continue',
    'is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업", "시험품", "dut", "lisn", "harness", "하네스", "충전기", "배터리", "battery", "can", "캔", "photo", "사진"])\n                      if not is_setup_space:\n                        if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                          score -= 1000\n                      if is_data_space and not is_setup_space:'
)

# Replace block 3 (around 2761)
content = content.replace(
    'is_setup_space = any(kw in temp_ctx for kw in ["setup", "셋업"])\n                  if is_data_space and not is_setup_space:\n                    if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                      continue',
    'is_setup_space = any(kw in temp_ctx for kw in ["setup", "셋업", "시험품", "dut", "lisn", "harness", "하네스", "충전기", "배터리", "battery", "can", "캔", "photo", "사진"])\n                  if not is_setup_space:\n                    if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:\n                      score -= 1000\n                  if is_data_space and not is_setup_space:'
)

with open(filepath, "w", encoding="utf-8") as f:
    f.write(content)
print("Replaced!")
