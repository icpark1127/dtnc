lines = open("automation.py", encoding="utf-8").readlines()
print("2550-2565")
for i in range(2550, 2566): print(f"{i}: {lines[i].strip()}")
