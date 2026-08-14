lines = open("automation.py", encoding="utf-8").readlines()
print("1938-1970")
for i in range(1938, 1971): print(f"{i}: {lines[i].strip()}")
