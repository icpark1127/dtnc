# -*- coding: utf-8 -*-
import os
import configparser
from functools import partial

import customtkinter as ctk
from CTkListbox import CTkListbox
from tkinter import filedialog

from automation import *

VERSION = "1.2"
CONFIG_PATH = "config.ini"

WIN_TITLE = "Dt&C 이미지 자동화 v" + VERSION + " by. 박과장"


#################### FUNC ####################

def load_config():
  config = configparser.ConfigParser()
  if not os.path.exists(CONFIG_PATH):
    with open(CONFIG_PATH, 'w') as f:
      pass
    return
  config.read(CONFIG_PATH, encoding="utf-8")

  x = config.getint("Window", "x", fallback=100)
  y = config.getint("Window", "y", fallback=100)
  root.geometry(f"+{x}+{y}")

  # doc_path = config.get("File", "doc_path", fallback="")
  # doc_file_entry.configure(state="normal")
  # doc_file_entry.delete(0, ctk.END)
  # doc_file_entry.insert(0, doc_path)
  # doc_file_entry.configure(state="readonly")

  # img_path = config.get("File", "img_path", fallback="")
  # xls_file_entry.configure(state="normal")
  # xls_file_entry.delete(0, ctk.END)
  # xls_file_entry.insert(0, img_path)
  # xls_file_entry.configure(state="readonly")

  padding = config.get("File", "padding", fallback="0.1")
  if padding == "":
    padding = "0.1"
  padding_entry.delete(0, ctk.END)
  padding_entry.insert(0, padding)

  checkbox_value = config.getboolean("Options", "open_folder_after", fallback=True)
  if checkbox_value:
    UI["checkbox"].select()
  else:
    UI["checkbox"].deselect()

def save_config():
  config = configparser.ConfigParser()

  x = root.winfo_x()
  y = root.winfo_y()
  config["Window"] = {"x": str(x), "y": str(y)}

  # doc_path = doc_file_entry.get()
  # img_path = xls_file_entry.get()
  padding = padding_entry.get()
  config["File"] = {"padding": padding}

  checkbox_value = UI["checkbox"].get()
  config["Options"] = {"open_folder_after": str(checkbox_value)}

  with open(CONFIG_PATH, "w", encoding="utf-8") as f:
    config.write(f)



#################### UI HANDLERS ####################

def on_close():
  save_config()
  root.destroy()


def function_selected(choice):
  # "Excel → 이미지 추출", "Excel → Word 이미지 삽입", "Excel → PPT 이미지 삽입", "Word 이미지 삽입", "PPT 이미지 삽입"
  print(f"옵션메뉴 선택: {choice}")

  if choice == OPTTIONS[0]: 
    guide_text="엑셀 파일에서 이미지를 추출해 지정한 경로에 저장합니다.\n- 엑셀 파일 다수 선택 가능\n- 이미지 번호 중복 주의"
    UI["label_input"].configure(text="엑셀 파일 (이미지)", text_color="#4CAF50")
    frame_right_list.pack_forget()
    frame_right_single.pack(fill="both", expand=True)

  elif choice == OPTTIONS[1]:
    guide_text="지정한 폴더들을 분석해 워드 파일에 자동으로 알맞게 삽입합니다.\n- 최상위 폴더를 여러 개 추가하세요\n- 워드 파일 다수 선택가능"
    UI["label_input"].configure(text="이미지 최상위 폴더", text_color="#FFC107")
    UI["label_output"].configure(text="워드 파일 (대상)", text_color="#2196F3")
    frame_right_list.pack(fill="both", expand=True)
    frame_right_single.pack_forget()

  elif choice == OPTTIONS[2]:
    guide_text="지정한 폴더들을 분석해 파워포인트 파일에 자동으로 알맞게 삽입합니다.\n- 최상위 폴더를 여러 개 추가하세요\n- 파워포인트 파일 다수 선택가능"
    UI["label_input"].configure(text="이미지 최상위 폴더", text_color="#FFC107")
    UI["label_output"].configure(text="파워포인트 파일 (대상)", text_color="#F44336")
    frame_right_list.pack(fill="both", expand=True)
    frame_right_single.pack_forget()

  UI["label_guide"].configure(text=guide_text)
#def end

def del_left_selected():
  selected = UI["list_input"].curselection()
  if selected is not None:
    UI["list_input"].delete(selected)

def del_left_all():
  while UI["list_input"].size() > 0:
    UI["list_input"].delete(0)
    
def del_right_selected():
  selected = UI["list_output"].curselection()
  if selected is not None:
    UI["list_output"].delete(selected)

def del_right_all():
  while UI["list_output"].size() > 0:
    UI["list_output"].delete(0)

def add_left():
  choice = UI["option_menu"].get()
  file_paths = None
  if choice == OPTTIONS[0]:
    file_paths = filedialog.askopenfilenames(filetypes=[("xlsx 파일", "*.xlsx"), ("모든 파일", "*.*")])
  elif choice == OPTTIONS[1] or choice == OPTTIONS[2]:
    file_paths = filedialog.askdirectory()
    if file_paths: file_paths = [file_paths]
  
  if file_paths:
    for file_path in file_paths:
      UI["list_input"].insert("END", file_path.replace('/', '\\'))
#def end

def add_right():
  choice = UI["option_menu"].get()
  file_paths = None
  if choice == OPTTIONS[0]:
    file_paths = filedialog.askopenfilenames(filetypes=[("xlsx 파일", "*.xlsx"), ("모든 파일", "*.*")])
  elif choice == OPTTIONS[1]:
    file_paths = filedialog.askopenfilenames(filetypes=[("docx 파일", "*.docx"), ("모든 파일", "*.*")])
  elif choice == OPTTIONS[2]:
    file_paths = filedialog.askopenfilenames(filetypes=[("pptx 파일", "*.pptx"), ("모든 파일", "*.*")])
  
  if file_paths:
    for file_path in file_paths:
      UI["list_output"].insert("END", file_path.replace('/', '\\'))
#def end

def select_folder(entry):
  folder_path = filedialog.askdirectory()
  if folder_path:
    entry.configure(state="normal")
    entry.delete(0, ctk.END)
    entry.insert(0, folder_path.replace('/', '\\'))
    entry.configure(state="readonly")


#################### INIT ####################

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

root = ctk.CTk()
root.geometry("600x415")
root.resizable(False, False)
root.title(WIN_TITLE)

root.grid_rowconfigure(0, weight=0)
root.grid_rowconfigure(1, weight=1)
root.grid_columnconfigure((0, 1), weight=1, uniform="root_col")
# root.grid_columnconfigure(1, weight=8)


######## Top Frame ########

frame_top = ctk.CTkFrame(master=root, fg_color="transparent")
frame_top.grid_columnconfigure((0, 1), weight=1, uniform="frame_top_col")
frame_top.grid(row=0, column=0, padx=5, pady=5, sticky="new", columnspan=2)

# 탑 왼쪽 프레임
frame_top_left = ctk.CTkFrame(master=frame_top, fg_color="transparent")
frame_top_left.grid(row=0, column=0, padx=0, pady=0, sticky="nwe")

# 기능 선택
option_menu = ctk.CTkOptionMenu(frame_top_left, values=OPTTIONS, command=function_selected, font=(UI_FONT, 11))
option_menu.pack(fill="x", padx=5, pady=5)
UI["option_menu"] = option_menu

# 기능 설명 라벨
label_guide = ctk.CTkLabel(frame_top_left, text="...", font=(UI_FONT, 11, "bold"), anchor="w", wraplength=280, justify="left")
label_guide.pack(padx=7, pady=(5, 0), fill="x")
UI["label_guide"] = label_guide

# 탑 오른쪽 프레임
frame_top_right = ctk.CTkFrame(master=frame_top, fg_color="transparent")
frame_top_right.grid(row=0, column=1, padx=0, pady=0, sticky="nwe")

# 시작 버튼
process_button = ctk.CTkButton(frame_top_right, text="작업 시작", command=partial(start_process, root, UI), height=50, font=(UI_FONT, 13))
process_button.pack(fill="x", padx=5, pady=5)

# 폴더 열기 체크박스
frame = ctk.CTkFrame(frame_top_right, fg_color="transparent")
frame.pack(padx=5, pady=(5, 0), fill="x")

# 체크박스1
checkbox = ctk.CTkCheckBox(frame, text="작업 완료 후 폴더 열기", font=(UI_FONT, 11), checkbox_height=14, checkbox_width=14, border_width=2, corner_radius=4)
checkbox.pack(anchor="w")
checkbox.select()
UI["checkbox"] = checkbox

######## Left Frame ########

# Input File UI
frame_left = ctk.CTkFrame(master=root, fg_color="transparent")
frame_left.grid(row=1, column=0, padx=0, pady=5, sticky="news")

# frame = ctk.CTkFrame(frame_left, fg_color="transparent")
# frame.pack(pady=(0, 5), fill="x")

label_input = ctk.CTkLabel(frame_left, text="소스 파일", font=(UI_FONT, 11, "bold"), anchor="w")
label_input.pack(padx=10, pady=(3, 0), fill="x")
UI["label_input"] = label_input

list_input = CTkListbox(frame_left, font=(UI_FONT, 11), multiple_selection=False, border_width=1, height=200)
# list_input.insert(0, "abc1.docx")
# list_input.insert(1, "abc2.docx")
# list_input.insert(2, "abc3.docx")
# list_input.insert(3, "abc4.docx")
list_input.pack(fill="both", padx=10, pady=0)
UI["list_input"] = list_input

frame = ctk.CTkFrame(frame_left, fg_color="transparent")
frame.pack(padx=10, pady=(5, 0), fill="x")

btn_add = ctk.CTkButton(frame, text="추가", font=(UI_FONT, 11), width=60, command=add_left)
btn_add.pack(side="left", padx=0)
btn_clear = ctk.CTkButton(frame, text="전체삭제", font=(UI_FONT, 11), width=60, command=del_left_all, fg_color="#144870", hover_color="#580E0E")
btn_clear.pack(side="right", padx=0)
btn_del = ctk.CTkButton(frame, text="삭제", font=(UI_FONT, 11), width=60, command=del_left_selected, fg_color="#144870", hover_color="#580E0E")
btn_del.pack(side="right", padx=5)

######## Right Frame ########

# Output File UI
frame_right = ctk.CTkFrame(master=root, fg_color="transparent")
frame_right.grid_rowconfigure(0, weight=1)
frame_right.grid_rowconfigure(1, weight=0)
frame_right.grid_columnconfigure(0, weight=1)
frame_right.grid(row=1, column=1, padx=0, pady=5, sticky="news")

# 리스트 프레임
frame_right_list = ctk.CTkFrame(master=frame_right, fg_color="transparent")
frame_right_list.pack(fill="both", expand=True)

label_output = ctk.CTkLabel(frame_right_list, text="타겟 파일", font=(UI_FONT, 11, "bold"), anchor="w")
label_output.pack(padx=10, pady=(3, 0), fill="x")
UI["label_output"] = label_output

list_output = CTkListbox(frame_right_list, font=(UI_FONT, 11), multiple_selection=False, border_width=1, height=200)
# list_output.insert(0, "abc.docx")
# list_output.insert(1, "abc.docx")
# list_output.insert(2, "abc.docx")
# list_output.insert(3, "abc.docx")

list_output.pack(fill="both", padx=10, pady=0)
UI["list_output"] = list_output

frame = ctk.CTkFrame(frame_right_list, fg_color="transparent")
frame.pack(padx=10, pady=(5, 0), fill="x")

btn_add = ctk.CTkButton(frame, text="추가", font=(UI_FONT, 11), width=60, command=add_right)
btn_add.pack(side="left", padx=0)

padding_entry = ctk.CTkEntry(frame, font=(UI_FONT, 12), width=60)
padding_entry.pack(side="left", padx=(5, 0))
padding_entry.insert(0, "0.1")
UI["padding_entry"] = padding_entry

btn_clear = ctk.CTkButton(frame, text="전체삭제", font=(UI_FONT, 11), width=60, command=del_right_all, fg_color="#144870", hover_color="#580E0E")
btn_clear.pack(side="right", padx=0)
btn_del = ctk.CTkButton(frame, text="삭제", font=(UI_FONT, 11), width=60, command=del_right_selected, fg_color="#144870", hover_color="#580E0E")
btn_del.pack(side="right", padx=5)

# 단일 폴더 선택 프레임
frame_right_single = ctk.CTkFrame(master=frame_right, fg_color="transparent")
frame_right_single.pack(fill="both", expand=True)

label = ctk.CTkLabel(frame_right_single, text="이미지 저장 경로", font=(UI_FONT, 11, "bold"), anchor="w", text_color="#FFC107")
label.pack(padx=10, pady=(3, 0), fill="x")

frame = ctk.CTkFrame(frame_right_single, fg_color="transparent")
frame.pack(padx=10, pady=(0, 5), fill="x")

entry_save_path = ctk.CTkEntry(frame, placeholder_text=". . .", font=(UI_FONT, 12), state="readonly")
entry_save_path.pack(side="left", padx=(0, 5), fill="x", expand=True)
UI["entry_save_path"] = entry_save_path

file_button = ctk.CTkButton(frame, text="경로 선택", command=partial(select_folder, entry_save_path), width=80, font=(UI_FONT, 12))
file_button.pack(side="right")




#################### LOAD CONFIG & START UI LOOP ####################

UI["option_menu"].set(OPTTIONS[0])
function_selected(OPTTIONS[0])

load_config()
root.protocol("WM_DELETE_WINDOW", on_close)

root.mainloop()