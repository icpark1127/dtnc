lines = open("automation.py", encoding="utf-8").readlines()
print("2535-2550")
for i in range(2535, 2551): print(f"{i}: {lines[i].rstrip()}")
