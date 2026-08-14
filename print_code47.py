lines = open("automation.py", encoding="utf-8").readlines()
print("2300-2330")
for i in range(2300, 2331): print(f"{i}: {lines[i].strip()}")
