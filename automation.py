# -*- coding: utf-8 -*-
import os
import shutil
import time
import threading
import datetime
import subprocess
import traceback
import re
import glob
from copy import deepcopy
from io import BytesIO
from typing import IO
from PIL import Image, ImageOps
import io

import customtkinter as ctk
from tkinter import messagebox

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import _Cell
from docx.image.exceptions import UnexpectedEndOfFileError

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.shapes import PROG_ID
from pptx.util import Cm as ppt_Cm

import openpyxl
# 기존 win10toast 대신 파이썬 기본 알림창을 띄우는 가짜(Dummy) 클래스
class DummyToast:
    def show_toast(self, title, msg, *args, **kwargs):
        if "실패" in title or "오류" in msg:
            messagebox.showerror(title, msg)
        else:
            messagebox.showinfo(title, msg)

class win10toast:
    ToastNotifier = DummyToast
from PIL import Image, ImageOps

UI_FONT = "맑은 고딕"
LOG_FONT = "돋움체"
CONFIG_PATH = "config.ini"

OPTTIONS = [
  "Excel → 이미지 추출", 
  "Word 스마트 자동 이미지 삽입 (시험명 폴더/시료 매칭)",
  "PPT 스마트 자동 이미지 삽입 (시험명 폴더/시료 매칭)"
]

TEST_ALIAS_MAP = {
  "bulk current injection": ["bci"],
  "alse": ["ri", "ri1", "ri3"],
  "portable transmitters": ["pt"],
  "radiated emission": ["re"],
  "conducted emission voltage": ["ce v", "cev", "ce p", "cep"],
  "conducted emission current": ["ce s", "ces"],
  "magnetic field immunity": ["mfi"],
  "13.3 cm": ["mfe13", "mfe"],
  "60 cm": ["mfe60", "mfe"],
  "icnirp": ["icnirp"],
  "transient immunity supply": ["tis", "ti", "cti"],
  "transient immunity signal": ["tisig", "cti"],
  "capacitive coupling clamp": ["ccc"],
  "inductive coupling clamp": ["icc"],
  "transient emission": ["vte", "te"],
  "electrostatic discharge": ["esd", "esdd", "esdh", "esdi", "esdp", "esdu"],
  "unpowered": ["esdh", "esdu"],
  "powered": ["esdd", "esdp"],
  "field coupling": ["esdi"]
}

def norm_with_space(s):
  if not s:
    return ""
  return re.sub(r'[^a-zA-Z0-9가-힣\s]', ' ', str(s)).lower().strip()

def find_matching_folder(search_raw_text, folder_map):
  if not search_raw_text or not folder_map:
    return None
  
  search_clean = norm_with_space(search_raw_text)
  search_no_space = search_clean.replace(" ", "")
  
  # 1. TEST_ALIAS_MAP 약어 검사 (긴 이름 우선 매칭)
  for kw, alias_list in TEST_ALIAS_MAP.items():
    kw_no_space = re.sub(r'[^a-zA-Z0-9가-힣]', '', kw).lower()
    
    if kw_no_space in search_no_space:
      for alias in alias_list:
        alias_with_space = norm_with_space(alias)
        alias_no_space = alias_with_space.replace(" ", "")
        
        if alias_with_space in folder_map:
          return folder_map[alias_with_space]
        
        for f_key, f_path in folder_map.items():
          if alias_no_space and alias_no_space == f_key.replace(" ", ""):
            return f_path

  # 2. 단어 경계(Word Boundary)를 이용한 직접 포함 검사 (예: "ce p" 가 "face paint"에 안 걸리게)
  for f_key, f_path in folder_map.items():
    if not f_key: continue
    pattern = r'\b' + re.escape(f_key) + r'\b'
    if re.search(pattern, search_clean):
      return f_path
      
  return None

UI = {}

# ==================================================================================================
# ★ 새로 추가된 기능: 엑셀 그래프 자동 추출 (win32com)
# ==================================================================================================
def extract_excel_charts(excel_path, output_dir):
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        return []

    pythoncom.CoInitialize()
    extracted = []
    excel = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        wb = excel.Workbooks.Open(excel_path)
        base_name = os.path.splitext(os.path.basename(excel_path))[0]
        
        # 1. 워크시트 내장 차트
        for ws in wb.Worksheets:
            for i, ch_obj in enumerate(ws.ChartObjects()):
                chart = ch_obj.Chart
                ch_title = ""
                try:
                    if chart.HasTitle:
                        ch_title = chart.ChartTitle.Text
                except:
                    pass
                
                # 1. HOR/VER 찾기 (차트 상단 10줄 이내, 차트 너비 범위 내에서 탐색)
                col_header = ""
                try:
                    tl = ch_obj.TopLeftCell
                    br = ch_obj.BottomRightCell
                    r = tl.Row
                    c_start = max(1, tl.Column - 3)
                    c_end = br.Column + 3
                    
                    for nr in range(r, max(0, r-10), -1):
                        for nc in range(c_start, c_end):
                            val = str(ws.Cells(nr, nc).Value or "").strip().upper()
                            val_clean = val.replace(" ", "")
                            if val_clean in ("HOR", "VER", "HORIZONTAL", "VERTICAL", "(+)", "(-)", "+", "-") or "(+)" in val_clean or "(-)" in val_clean:
                                col_header = val
                                break
                        if col_header: break
                except:
                    pass
                
                # 2. Section Header (RE1, RE2 등) 찾기 (차트 위쪽으로 거슬러 올라가며 처음 만나는 일반 텍스트)
                sec_header = ""
                try:
                    for nr in range(r, 0, -1):
                        row_texts = []
                        for nc in range(1, 40):
                            val = str(ws.Cells(nr, nc).Value or "").strip()
                            val_clean = val.replace(" ", "").upper()
                            if val and val_clean not in ("HOR", "VER", "HORIZONTAL", "VERTICAL", "(+)", "(-)", "+", "-") and "(+)" not in val_clean and "(-)" not in val_clean:
                                row_texts.append(val)
                        if row_texts:
                            sec_header = "_".join(row_texts)
                            break
                except:
                    pass
                    
                safe_ws = re.sub(r'[\\/:*?"<>|]', '', ws.Name)
                safe_title = re.sub(r'[\\/:*?"<>|]', '', ch_title)
                safe_ctx = re.sub(r'[\\/:*?"<>|]', '', f"{sec_header}_{col_header}")
                
                if safe_title:
                    fname = f"{base_name}_{safe_ws}_{safe_title}_{safe_ctx}_{i+1}.png"
                else:
                    fname = f"{base_name}_{safe_ws}_{safe_ctx}_{i+1}.png"
                
                out_path = os.path.join(output_dir, fname)
                chart.Export(out_path)
                extracted.append(out_path)
                
        # 2. 독립 차트 시트
        for chart_sheet in wb.Charts:
            safe_ws = re.sub(r'[\\/:*?"<>|]', '', chart_sheet.Name)
            ch_title = ""
            try:
                if chart_sheet.HasTitle:
                    ch_title = chart_sheet.ChartTitle.Text
            except:
                pass
            safe_title = re.sub(r'[\\/:*?"<>|]', '', ch_title)
            
            if safe_title:
                fname = f"{base_name}_{safe_ws}_{safe_title}.png"
            else:
                fname = f"{base_name}_{safe_ws}.png"
                
            out_path = os.path.join(output_dir, fname)
            chart_sheet.Export(out_path)
            extracted.append(out_path)
            
        wb.Close(SaveChanges=False)
    except Exception as e:
        import traceback
        print(f"엑셀 추출 오류: {traceback.format_exc()}")
    finally:
        if excel:
            excel.Quit()
        pythoncom.CoUninitialize()
        
    return extracted

# ==================================================================================================
# ★ 새로 추가된 기능: 워드 파일 용량 폭발 방지 및 화질 최적화 삽입 함수
# ==================================================================================================
def get_optimized_image_bytes(image_source, max_px_width=800, jpeg_quality=75):
    """
    이미지 크기와 품질을 극단적으로 최적화하여 바이트 스트림으로 반환합니다.
    """
    if isinstance(image_source, bytes):
        img = Image.open(BytesIO(image_source))
    else:
        img = Image.open(image_source)

    try:
        img = ImageOps.exif_transpose(img)
    except Exception:
        pass

    if img.mode in ("RGBA", "P", "LA") or img.format == 'MPO':
        img = img.convert("RGB")
    elif img.mode != "RGB":
        img = img.convert("RGB")

    if img.width > max_px_width:
        ratio = max_px_width / float(img.width)
        new_height = int(float(img.height) * ratio)
        img = img.resize((max_px_width, new_height), Image.Resampling.LANCZOS)

    buffer = BytesIO()
    img.save(buffer, format="JPEG", quality=jpeg_quality, optimize=True)
    buffer.seek(0)
    return buffer

def add_high_quality_picture(target_run, image_source, img_width, img_height, max_px_width=800, jpeg_quality=75):
    """
    워드 삽입 시 고용량 원본을 그대로 넣지 않고, 메모리상에서 고화질 JPEG로 압축 후 삽입합니다.
    """
    try:
        buffer = get_optimized_image_bytes(image_source, max_px_width, jpeg_quality)
        target_run.add_picture(buffer, width=img_width, height=img_height)
    except Exception as e:
        # 이미지 압축 중 예기치 못한 오류 발생 시 원본으로 폴백 삽입
        if isinstance(image_source, bytes):
            target_run.add_picture(BytesIO(image_source), width=img_width, height=img_height)
        else:
            target_run.add_picture(image_source, width=img_width, height=img_height)
# ==================================================================================================

def show_loading(root, message="Processing..."):
  loading_win = ctk.CTkToplevel(root)
  loading_win.geometry("200x100") 
  loading_win.title("")

  x = root.winfo_x() + (root.winfo_width() // 2) - 100
  y = root.winfo_y() + (root.winfo_height() // 2) - 50
  loading_win.geometry(f"+{x}+{y}")

  loading_win.resizable(False, False)
  loading_win.grab_set()

  label = ctk.CTkLabel(loading_win, text=message, font=(UI_FONT, 16))
  label.pack(pady=20)
  
  progress_bar = ctk.CTkProgressBar(loading_win, mode="indeterminate", width=170, height=30, corner_radius=10)
  progress_bar.pack(pady=10)
  progress_bar.start()

  return loading_win, progress_bar


def run_with_loading(root, func, *args, **kwargs):
  loading_win, progress_bar = show_loading(root)
  def task():
    try:
      func(*args, **kwargs)
    finally:
      progress_bar.stop()
      loading_win.destroy()
  threading.Thread(target=task).start()


def calculate_cell_position(table, row, col, cell=None):
  table_gf = table._graphic_frame
  x = table_gf._element.xfrm.off.x
  y = table_gf._element.xfrm.off.y

  cell_left = x
  cell_top = y

  for r in range(row):
    cell_top += table.rows[r].height

  for c in range(col):
    cell_left += table.columns[c].width
  
  grid_span = 1
  row_span = 1
  if cell is not None and hasattr(cell, '_tc'):
    try:
      grid_span = int(cell._tc.get('gridSpan', 1))
    except (ValueError, TypeError):
      grid_span = 1
    try:
      row_span = int(cell._tc.get('rowSpan', 1))
    except (ValueError, TypeError):
      row_span = 1

  cell_width = sum(table.columns[c].width for c in range(col, min(col + grid_span, len(table.columns))))
  cell_height = sum(table.rows[r].height for r in range(row, min(row + row_span, len(table.rows))))

  return cell_left, cell_top, cell_width, cell_height


def is_not_int_or_float(s):
  try:
    int(s)
    return False 
  except ValueError:
    try:
      float(s)
      return False 
    except ValueError:
      return True
    

def set_cell_margins(cell: _Cell, top=None, start=None, bottom=None, end=None):
  tc = cell._tc
  tcPr = tc.get_or_add_tcPr()
  tcMar = OxmlElement('w:tcMar')
  tcPr.append(tcMar)

  if top is not None:
    top_margin = OxmlElement('w:top')
    top_margin.set(qn('w:w'), str(top))
    top_margin.set(qn('w:type'), 'dxa')
    tcMar.append(top_margin)
  if start is not None:
    start_margin = OxmlElement('w:start')
    start_margin.set(qn('w:w'), str(start))
    start_margin.set(qn('w:type'), 'dxa')
    tcMar.append(start_margin)
  if bottom is not None:
    bottom_margin = OxmlElement('w:bottom')
    bottom_margin.set(qn('w:w'), str(bottom))
    bottom_margin.set(qn('w:type'), 'dxa')
    tcMar.append(bottom_margin)
  if end is not None:
    end_margin = OxmlElement('w:end')
    end_margin.set(qn('w:w'), str(end))
    end_margin.set(qn('w:type'), 'dxa')
    tcMar.append(end_margin)


def center_window(win, parent):
  parent.update_idletasks()

  w = win.winfo_width()
  h = win.winfo_height()
  x = parent.winfo_x() + (parent.winfo_width() // 2) - (w // 2) - 100
  y = parent.winfo_y() + (parent.winfo_height() // 2) - (h // 2) - 100

  win.geometry(f"+{x}+{y}")


sub = None
log_display = None
progressbar = None
close_when_done = None

def start_process(root, UI):
  global sub, log_display, progressbar, close_when_done
  
  sub = ctk.CTkToplevel(root)
  sub.title("작업중...")
  sub.geometry("400x300")
  sub.grab_set()
  sub.protocol("WM_DELETE_WINDOW", on_close_sub)

  sub.grid_columnconfigure(0, weight=1)
  sub.grid_rowconfigure(0, weight=1)

  log_display = ctk.CTkTextbox(sub, state="disabled", wrap="word", font=(LOG_FONT, 11), corner_radius=0)
  log_display.grid(row=0, column=0, padx=0, pady=0, sticky="nsew")

  progressbar = ctk.CTkProgressBar(sub)
  progressbar.grid(row=1, column=0, padx=10, pady=5, sticky="ew")
  progressbar.set(0)
  
  close_when_done = ctk.BooleanVar(value=False)
  checkbox = ctk.CTkCheckBox(sub, text="작업 완료 후 창 닫기", font=(UI_FONT, 11), checkbox_height=14, checkbox_width=14, border_width=2, corner_radius=4, variable=close_when_done, onvalue=True, offvalue=False)
  checkbox.grid(row=2, column=0, padx=10, pady=5, sticky="ew")
  checkbox.select()

  center_window(sub, root)
  
  log("기능 선택 확인중...")
  
  try:
    if "list_input" in UI:
      UI["_input_files"] = [UI["list_input"].get(i) for i in range(UI["list_input"].size())]
    if "list_output" in UI:
      UI["_output_files"] = [UI["list_output"].get(i) for i in range(UI["list_output"].size())]
    if "padding_entry" in UI:
      UI["_padding"] = UI["padding_entry"].get().strip()
    if "checkbox" in UI:
      UI["_checkbox"] = UI["checkbox"].get()
    if "checkbox2" in UI:
      UI["_checkbox2"] = UI["checkbox2"].get()
  except Exception as e:
    pass

  choice = UI["option_menu"].get()
  if choice == OPTTIONS[0]:
    threading.Thread(target=excel_export_img, args=(UI,), daemon=True).start()
  elif choice == OPTTIONS[1]:
    threading.Thread(target=smart_word_img_auto, args=(UI,), daemon=True).start()
  elif choice == OPTTIONS[2]:
    threading.Thread(target=smart_ppt_img_auto, args=(UI,), daemon=True).start()


def on_close_sub():
  global sub, close_when_done, log_display

  if log_display is not None:
    try:
      log_display.after_cancel(log_display._scrollbar_update_id) if hasattr(log_display, '_scrollbar_update_id') else None
    except:
      pass
  
  try:
    sub.destroy()
  except:
    pass


def test_run_progress():
  global is_running
  is_running = True
  time.sleep(1)
  for i in range(0, 101, 2):
    time.sleep(0.01)
    current_val = i / 100
    progress(current_val)
    log(f"진행률: {i}%")

def log(message, newline=False):
  global log_display, sub
  timestamp = datetime.datetime.now().strftime("%H:%M:%S")
  log_entry = f"[{timestamp}] {message}\n"
  if newline:
    log_entry = "\n" + log_entry

  def _update_log():
    try:
      log_display.configure(state="normal")
      log_display.insert("end", log_entry)
      log_display.see("end")
      log_display.configure(state="disabled")
    except:
      pass
  
  try:
    if sub and sub.winfo_exists():
      sub.after(0, _update_log)
    else:
      _update_log()
  except:
    pass

def progress(value):
  global progressbar, sub
  def _update_prog():
    try:
      progressbar.set(value)
    except:
      pass
  
  try:
    if sub and sub.winfo_exists():
      sub.after(0, _update_prog)
    else:
      _update_prog()
  except:
    pass

def jobs_done(open_path=None):
  global sub, close_when_done
  progress(1.0)
  log("작업 완료!", True)
  
  try:
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 완료", "작업이 완료되었습니다.", duration=5, threaded=True)
  except:
    pass

  if open_path is not None:
    log(f"폴더를 엽니다...")
    try:
      if os.path.isdir(open_path):
        os.startfile(open_path)
      else:
        file_path_windows_slashes = open_path.replace('/', '\\')
        subprocess.Popen(f'explorer /select,"{file_path_windows_slashes}"')
    except:
      pass

  def _check_and_close():
    try:
      if close_when_done and close_when_done.get():
        log("...3초 후 창을 닫습니다...", True)
        sub.after(1000, lambda: log("...2..."))
        sub.after(2000, lambda: log("...1..."))
        sub.after(3000, lambda: sub.destroy() if sub.winfo_exists() else None)
    except:
      pass
      
  try:
    if sub and sub.winfo_exists():
      sub.after(0, _check_and_close)
  except:
    pass


###########################################################################
# 엑셀 -> 이미지 추출
###########################################################################
def excel_export_img(UI):
  global sub, close_when_done
  log("엑셀 이미지 추출...")
  progress(0.1)
  
  file_cnt = UI["list_input"].size()
  if file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 엑셀 파일을 추가해주세요!")
    sub.destroy()
    return

  save_path = UI["entry_save_path"].get().strip()
  if os.path.isdir(save_path):
    shutil.rmtree(save_path)
  else:
    messagebox.showerror("오류", f"이미지 저장 경로를 선택해주세요!")
    sub.destroy()
    return

  if not os.path.isdir(save_path):
    os.mkdir(save_path)

  try:
    for i in range(file_cnt):
      file_path = UI["list_input"].get(i)
      log(f"[{i+1}/{file_cnt}]처리중...", True)
      log(f"--파일: {file_path}")

      ppf = 0.8 / file_cnt
      progress(0.1 + ppf * i)
      
      wb = openpyxl.load_workbook(file_path)
      sheet_cnt = len(wb.sheetnames)
      for sheet_i, sheet_name in enumerate(wb.sheetnames):
        log(f"--시트: {sheet_name}\n", True)
        progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i)

        sheet = wb[sheet_name]
        for img_i, img in enumerate(sheet._images):
          row = img.anchor._from.row +1
          col = img.anchor._from.col +1

          img_no = sheet.cell(row=row-1, column=col).value
          if img_no is not None:
            with open(os.path.join(save_path, f'{img_no}.png'), 'wb') as f:
              f.write(img._data())
            log(f' {img_no}.png')
          else:
            with open(os.path.join(save_path, f'{sheet_name}_{row}_{col}.png'), 'wb') as f:
              f.write(img._data())
            log(f' {sheet_name}_{row}_{col}.png')

          progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i + ( (ppf / sheet_cnt) / len(sheet._images) ) * (img_i +1) )

      wb.close()
  
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return
  
  if UI.get("_checkbox", False):
    jobs_done(save_path)
  else:
    jobs_done()


###########################################################################
# 엑셀 -> 워드 
###########################################################################
def excel_to_word(UI):
  global sub, close_when_done
  progress(0.1)
  
  input_file_cnt = UI["list_input"].size()
  if input_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 엑셀 파일을 추가해주세요!")
    sub.destroy()
    return
  
  target_file_cnt = UI["list_output"].size()
  if target_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 워드 파일을 추가해주세요!")
    sub.destroy()
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    messagebox.showerror("오류", "Cell 여백은 숫자만 입력 가능합니다.")
    sub.destroy()
    return
  padding = Cm(float(padding))

  log("이미지 저장 폴더 준비...")
  img_dir = os.path.join(os.path.dirname(UI["list_output"].get(0)), "imgs")
  if os.path.isdir(img_dir):
    shutil.rmtree(img_dir)
  if not os.path.isdir(img_dir):
    os.mkdir(img_dir)

  imgs = {}

  log("엑셀 파일 이미지 추출...", True)
  try:
    for i in range(input_file_cnt):
      file_path = UI["list_input"].get(i)
      log(f"[{i+1}/{input_file_cnt}]처리중...", True)
      log(f"--파일: {file_path}")

      ppf = 0.4 / input_file_cnt
      progress(0.1 + ppf * i)
      
      wb = openpyxl.load_workbook(file_path)
      sheet_cnt = len(wb.sheetnames)
      for sheet_i, sheet_name in enumerate(wb.sheetnames):
        log(f"--시트: {sheet_name}\n", True)
        progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i)

        sheet = wb[sheet_name]
        for img_i, img in enumerate(sheet._images):
          row = img.anchor._from.row +1
          col = img.anchor._from.col +1
          img_no = sheet.cell(row=row-1, column=col).value

          with open(os.path.join(img_dir, f'{img_no}.png'), 'wb') as f:
            f.write(img._data())
            
          imgs[ str(img_no) ] = os.path.join(img_dir, f'{img_no}.png')
          
          log(f' {img_no} : {row} / {col}')

          progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i + ( (ppf / sheet_cnt) / len(sheet._images) ) * (img_i +1) )

      wb.close()
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return

  log("워드 파일 이미지 삽입 (압축 적용)...", True)
  last_file_path = ""
  try:
    for i in range(target_file_cnt):
      file_path = UI["list_output"].get(i)
      doc = Document(file_path)
      log(f"[{i+1}/{target_file_cnt}]처리중...", True)
      log(f"--파일: {file_path}")

      tcnt = 0
      for table in doc.tables:
        for r_idx, row in enumerate(table.rows):
          for c_idx, cell in enumerate(row.cells):
            cell_text = cell.text.strip()
            if cell_text == "" or cell_text.startswith("##") == False:
              continue
            
            log(f" {cell_text} -> Table {tcnt} -> Cell[{r_idx},{c_idx}]")
            num = cell_text.replace("##", "")

            if num in imgs.keys():
              img_path = imgs[num]
              if not os.path.isfile(img_path):
                log(f" PASS: 이미지 파일을 찾을 수 없음")
                continue

              cell.paragraphs[0].clear()
              cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
              cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
              set_cell_margins(cell, top=0, start=0, bottom=0, end=0)

              cwidth = cell.width
              cheight = row.height
              if cheight is None:
                cheight = row.height_rule
                if row.height_rule is None:
                  cheight = 300000

              # ★ 수정: add_picture 대신 용량 최적화 함수 사용
              target_run = cell.paragraphs[0].add_run()
              add_high_quality_picture(target_run, img_path, img_width=cwidth - padding*2, img_height=cheight - padding*2)
            else:
              log(f" PASS: 해당 번호의 이미지가 없음")
        tcnt += 1

      result_file = UI["list_output"].get(i).replace(".docx", "_이미지삽입.docx")
      last_file_path = result_file
      log(f"--저장: {result_file}\n")

      doc.save(result_file)
      progress(0.5 + 0.5 * (i +1) / target_file_cnt)
  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 워드 파일이 이미 Word에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS Word에서 열려 있어 저장할 수 없습니다.\n\nWord 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return
  
  if UI.get("_checkbox2", False):
    shutil.rmtree(img_dir)
  
  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()


###########################################################################
# 엑셀 -> 파워포인트
###########################################################################
def excel_to_ppt(UI):
  global sub, close_when_done
  progress(0.1)
  
  input_file_cnt = UI["list_input"].size()
  if input_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 엑셀 파일을 추가해주세요!")
    sub.destroy()
    return
  
  target_file_cnt = UI["list_output"].size()
  if target_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 파워포인트 파일을 추가해주세요!")
    sub.destroy()
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    messagebox.showerror("오류", "Cell 여백은 숫자만 입력 가능합니다.")
    sub.destroy()
    return
  padding = ppt_Cm(float(padding))

  log("이미지 저장 폴더 준비...")
  img_dir = os.path.join(os.path.dirname(UI["list_output"].get(0)), "imgs")
  if os.path.isdir(img_dir):
    shutil.rmtree(img_dir)
  if not os.path.isdir(img_dir):
    os.mkdir(img_dir)

  imgs = {}

  log("엑셀 파일 이미지 추출...", True)
  try:
    for i in range(input_file_cnt):
      file_path = UI["list_input"].get(i)
      log(f"[{i+1}/{input_file_cnt}]처리중...", True)
      log(f"--파일: {file_path}")

      ppf = 0.4 / input_file_cnt
      progress(0.1 + ppf * i)
      
      wb = openpyxl.load_workbook(file_path)
      sheet_cnt = len(wb.sheetnames)
      for sheet_i, sheet_name in enumerate(wb.sheetnames):
        log(f"--시트: {sheet_name}\n", True)
        progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i)

        sheet = wb[sheet_name]
        for img_i, img in enumerate(sheet._images):
          row = img.anchor._from.row +1
          col = img.anchor._from.col +1
          img_no = sheet.cell(row=row-1, column=col).value
          
          if img_no is None:
            img_no = f"{sheet_name}_{row}_{col}"

          with open(os.path.join(img_dir, f'{img_no}.png'), 'wb') as f:
            f.write(img._data())
            
          imgs[ str(img_no) ] = os.path.join(img_dir, f'{img_no}.png')
          
          log(f' {img_no} : {row} / {col}')

          progress(0.1 + ppf * i + (ppf / sheet_cnt) * sheet_i + ( (ppf / sheet_cnt) / len(sheet._images) ) * (img_i +1) )

      wb.close()
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return

  log("파워포인트 파일 이미지 삽입...", True)
  last_file_path = ""
  try:
    for i in range(target_file_cnt):
      ppt_path = UI["list_output"].get(i)
      prs = Presentation(ppt_path)
      log(f"[{i+1}/{target_file_cnt}]처리중...", True)
      log(f"--파일: {ppt_path}")

      slides = prs.slides
      for s in range(len(slides)):
        for sh in  range(len(slides[s].shapes)):
          shape = slides[s].shapes[sh]

          # OLE 객체 처리
          if shape.shape_type == MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT:
            log(f"--OLE 객체 발견 : {shape.ole_format.prog_id}", True)
            if shape.ole_format.prog_id == "PowerPoint.Show.12":
              original_element = shape._element
              original_cNvPr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')
              original_cNvGraphicFramePr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvGraphicFramePr')
              original_spPr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
              
              embed_blob = shape.ole_format.blob
              toread = BytesIO()
              toread.write(embed_blob)
              toread.seek(0)
              
              ole_file = indepth_ppt_img_process(ppt_path, toread, imgs, padding)
              if ole_file is None:
                continue

              new_ole = slides[s].shapes.add_ole_object(
                ole_file, PROG_ID.PPTX, shape._element.xfrm.off.x, shape._element.xfrm.off.y, shape.width, shape.height
              )
              
              new_element = new_ole._element
              
              if original_spPr is not None:
                new_spPr = new_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
                if new_spPr is not None:
                  for child in original_spPr:
                    tag = child.tag.split('}')[-1] 
                    if tag != 'xfrm':
                      existing = new_spPr.find(child.tag)
                      if existing is not None:
                        new_spPr.remove(existing)
                      new_spPr.append(deepcopy(child))
              
              os.remove(ole_file)
              shape.element.getparent().remove(shape.element)
            continue

          # Table 객체 처리
          if shape.shape_type != MSO_SHAPE_TYPE.TABLE:
            continue

          table = shape.table
          for r_idx in range(len(table.rows)):
            row = table.rows[r_idx]
            for c_idx in range(len(row.cells)):
              cell = row.cells[c_idx]
              cell_text = cell.text.strip()
              if cell_text == "" or cell_text.startswith("##") == False:
                continue
              log(f" {cell_text} -> Slide {s}, Shape {sh} -> Cell[{r_idx},{c_idx}]")
              num = cell_text.replace("##", "")

              if num in imgs.keys():
                img_path = imgs[num]
                if not os.path.isfile(img_path):
                  log(f" PASS: 이미지 파일을 찾을 수 없음")
                  continue
                cleft, ctop, cwidth, cheight = calculate_cell_position(table, r_idx, c_idx, cell)
                try:
                  img_bytes = get_optimized_image_bytes(img_path)
                  slides[s].shapes.add_picture(img_bytes, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                except Exception as e:
                  slides[s].shapes.add_picture(img_path, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                
                cell.text = ""
              else:
                log(f" PASS: 해당 번호의 이미지가 없음")

      result_file = ppt_path.replace(".pptx", "_이미지삽입.pptx")
      last_file_path = result_file
      log(f"--저장: {result_file}\n")

      prs.save(result_file)
      progress(0.5 + 0.4 * (i +1) / target_file_cnt)

  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 파워포인트 파일이 이미 PowerPoint에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS PowerPoint에서 열려 있어 저장할 수 없습니다.\n\nPowerPoint 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return
  
  if UI.get("_checkbox2", False):
    shutil.rmtree(img_dir)
  
  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()


###########################################################################
# 이미지 폴더 -> 워드 
###########################################################################
def word_img(UI):
  global sub, close_when_done
  progress(0.1)
  
  input_file_cnt = UI["list_input"].size()
  if input_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 이미지 폴더를 추가해주세요!")
    sub.destroy()
    return
  
  target_file_cnt = UI["list_output"].size()
  if target_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 워드 파일을 추가해주세요!")
    sub.destroy()
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    messagebox.showerror("오류", "Cell 여백은 숫자만 입력 가능합니다.")
    sub.destroy()
    return
  padding = Cm(float(padding))

  imgs = {}

  try:
    log("이미지 파일 준비중...", True)
    for i in range(input_file_cnt):
      ppf = 0.4 / input_file_cnt
      progress(0.1 + ppf * i)

      img_dir = UI["list_input"].get(i)
      files = glob.glob(os.path.join(img_dir, "**", "*.*"), recursive=True)
      for index, f in enumerate(files):
        progress(0.1 + ppf * i + (ppf / len(files)) * index)
        if f.lower().endswith(".png") or f.lower().endswith(".jpg") or f.lower().endswith(".jpeg"):
          base = os.path.basename(f)
          num, ext = os.path.splitext(base)
          log(f"{num} -> {num}{ext}")
          if num in imgs.keys():
            log(f"중복된 이미지 번호가 존재합니다! -> {num}")
            messagebox.showerror("오류", f"중복된 이미지 번호가 존재합니다! -> {num}")
            sub.destroy()
            return
          imgs[str(num)] = f

    log("워드 파일 이미지 삽입 (압축 적용)...", True)
    last_file_path = ""
    for i in range(target_file_cnt):
      file_path = UI["list_output"].get(i)
      doc = Document(file_path)
      log(f"[{i+1}/{target_file_cnt}]처리중...", True)
      log(f"--파일: {file_path}")

      tcnt = 0
      for table in doc.tables:
        for r_idx, row in enumerate(table.rows):
          for c_idx, cell in enumerate(row.cells):
            cell_text = cell.text.strip()
            if cell_text == "" or cell_text.startswith("##") == False:
              continue
            
            log(f" {cell_text} -> Table {tcnt} -> Cell[{r_idx},{c_idx}]")
            num = cell_text.replace("##", "")

            if num in imgs.keys():
              img_path = imgs[num]
              if not os.path.isfile(img_path):
                log(f" PASS: 이미지 파일을 찾을 수 없음")
                continue

              cell.paragraphs[0].clear()
              cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
              cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
              set_cell_margins(cell, top=0, start=0, bottom=0, end=0)

              cwidth = cell.width
              cheight = row.height
              if cheight is None:
                cheight = row.height_rule
                if row.height_rule is None:
                  cheight = 300000

              try:
                # ★ 수정: add_picture 대신 용량 최적화 함수 사용
                target_run = cell.paragraphs[0].add_run()
                add_high_quality_picture(target_run, img_path, img_width=cwidth - padding*2, img_height=cheight - padding*2)
              except UnexpectedEndOfFileError as e:
                log(f"! 오류 파일 발견: {img_path}")
                log(f"! 파일을 재처리합니다...")
                data = _read_all_bytes(img_path)
                fixed_stream = reencode_image_bytes(data)
                
                # ★ 예외 발생 시 재처리된 스트림도 용량 최적화 함수로 삽입
                target_run = cell.paragraphs[0].add_run()
                add_high_quality_picture(target_run, fixed_stream.getvalue(), img_width=cwidth - padding*2, img_height=cheight - padding*2)

            else:
              log(f" PASS: 해당 번호의 이미지가 없음")
        tcnt += 1

      result_file = UI["list_output"].get(i).replace(".docx", "_이미지삽입.docx")
      last_file_path = result_file
      log(f"--저장: {result_file}\n")

      doc.save(result_file)
      progress(0.5 + 0.5 * (i +1) / target_file_cnt)
      
  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 워드 파일이 이미 Word에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS Word에서 열려 있어 저장할 수 없습니다.\n\nWord 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return
  
  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()

def _read_all_bytes(image_path_or_stream: str | IO[bytes]) -> bytes:
  if isinstance(image_path_or_stream, str):
    with open(image_path_or_stream, "rb") as f:
      return f.read()
  data = image_path_or_stream.read()
  try:
    image_path_or_stream.seek(0)
  except Exception:
    pass
  return data

def reencode_image_bytes(data: bytes) -> BytesIO:
  src = BytesIO(data)
  with Image.open(src) as img:
    try:
      img = ImageOps.exif_transpose(img)
    except Exception:
      pass
    fmt = (img.format or "PNG").upper()
    out = BytesIO()
    if fmt in ("JPEG", "JPG"):
      rgb = img.convert("RGB")
      rgb.save(out, format="JPEG", quality=90, optimize=True)
    elif fmt == "PNG":
      if img.mode in ("RGBA", "LA", "P"):
        img.save(out, format="PNG", optimize=True)
      else:
        img.save(out, format="PNG", optimize=True)
    else:
      rgb = img.convert("RGB")
      rgb.save(out, format="PNG", optimize=True)
    out.seek(0)
    return out

###########################################################################
# 이미지 폴더 -> 파워포인트 
###########################################################################
def ppt_img(UI):
  global sub, close_when_done
  progress(0.1)
  
  input_file_cnt = UI["list_input"].size()
  if input_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 엑셀 파일을 추가해주세요!")
    sub.destroy()
    return
  
  target_file_cnt = UI["list_output"].size()
  if target_file_cnt <= 0:
    messagebox.showerror("오류", f"처리할 파워포인트 파일을 추가해주세요!")
    sub.destroy()
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    messagebox.showerror("오류", "Cell 여백은 숫자만 입력 가능합니다.")
    sub.destroy()
    return
  padding = ppt_Cm(float(padding))

  imgs = {}

  try:
    log("이미지 파일 준비중...", True)
    for i in range(input_file_cnt):
      ppf = 0.4 / input_file_cnt
      progress(0.1 + ppf * i)

      img_dir = UI["list_input"].get(i)
      files = glob.glob(os.path.join(img_dir, "**", "*.*"), recursive=True)
      for index, f in enumerate(files):
        progress(0.1 + ppf * i + (ppf / len(files)) * index)
        if f.lower().endswith(".png") or f.lower().endswith(".jpg") or f.lower().endswith(".jpeg"):
          base = os.path.basename(f)
          num, ext = os.path.splitext(base)
          log(f"{num} -> {num}{ext}")
          if num in imgs.keys():
            log(f"중복된 이미지 번호가 존재합니다! -> {num}")
            messagebox.showerror("오류", f"중복된 이미지 번호가 존재합니다! -> {num}")
            sub.destroy()
            return
          imgs[str(num)] = f

    log("파워포인트 파일 이미지 삽입...", True)
    last_file_path = ""
    for i in range(target_file_cnt):
      ppt_path = UI["list_output"].get(i)
      prs = Presentation(ppt_path)
      log(f"[{i+1}/{target_file_cnt}]처리중...", True)
      log(f"--파일: {ppt_path}")

      slides = prs.slides
      for s in range(len(slides)):
        for sh in  range(len(slides[s].shapes)):
          shape = slides[s].shapes[sh]

          # OLE 객체 처리
          if shape.shape_type == MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT:
            log(f"--OLE 객체 발견 : {shape.ole_format.prog_id}", True)
            if shape.ole_format.prog_id == "PowerPoint.Show.12":
              original_element = shape._element
              original_cNvPr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')
              original_cNvGraphicFramePr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvGraphicFramePr')
              original_spPr = original_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
              
              embed_blob = shape.ole_format.blob
              toread = BytesIO()
              toread.write(embed_blob)
              toread.seek(0)
              
              ole_file = indepth_ppt_img_process(ppt_path, toread, imgs, padding)
              if ole_file is None:
                continue

              new_ole = slides[s].shapes.add_ole_object(
                ole_file, PROG_ID.PPTX, shape._element.xfrm.off.x, shape._element.xfrm.off.y, shape.width, shape.height
              )
              
              new_element = new_ole._element
              
              if original_spPr is not None:
                new_spPr = new_element.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}spPr')
                if new_spPr is not None:
                  for child in original_spPr:
                    tag = child.tag.split('}')[-1] 
                    if tag != 'xfrm':
                      existing = new_spPr.find(child.tag)
                      if existing is not None:
                        new_spPr.remove(existing)
                      new_spPr.append(deepcopy(child))
              
              os.remove(ole_file)
              shape.element.getparent().remove(shape.element)
            continue

          # Table 객체 처리
          if shape.shape_type != MSO_SHAPE_TYPE.TABLE:
            continue

          table = shape.table
          for r_idx in range(len(table.rows)):
            row = table.rows[r_idx]
            for c_idx in range(len(row.cells)):
              cell = row.cells[c_idx]
              cell_text = cell.text.strip()
              if cell_text == "" or cell_text.startswith("##") == False:
                continue
              log(f" {cell_text} -> Slide {s}, Shape {sh} -> Cell[{r_idx},{c_idx}]")
              num = cell_text.replace("##", "")

              if num in imgs.keys():
                img_path = imgs[num]
                if not os.path.isfile(img_path):
                  log(f" PASS: 이미지 파일을 찾을 수 없음")
                  continue
                cleft, ctop, cwidth, cheight = calculate_cell_position(table, r_idx, c_idx, cell)
                
                # ==========================================
                # [수정된 부분] MPO 특수 이미지 안전 변환 후 PPT 삽입
                # ==========================================
                try:
                  img_bytes = get_optimized_image_bytes(img_path)
                  slides[s].shapes.add_picture(img_bytes, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                except Exception as e:
                  slides[s].shapes.add_picture(img_path, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                # ==========================================
                
                cell.text = ""
              else:
                log(f" PASS: 해당 번호의 이미지가 없음")

      result_file = ppt_path.replace(".pptx", "_이미지삽입.pptx")
      last_file_path = result_file
      log(f"--저장: {result_file}\n")

      prs.save(result_file)
      progress(0.5 + 0.4 * (i +1) / target_file_cnt)

  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 파워포인트 파일이 이미 PowerPoint에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS PowerPoint에서 열려 있어 저장할 수 없습니다.\n\nPowerPoint 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return
  
  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()

def indepth_ppt_img_process(ppt_path, ppt_bytes, imgs, padding):
  prs = Presentation(ppt_bytes)

  cnt = 0

  slides = prs.slides
  for s in range(len(slides)):
    for sh in  range(len(slides[s].shapes)):
      shape = slides[s].shapes[sh]
      if shape.shape_type != MSO_SHAPE_TYPE.TABLE:
        continue
      table = shape.table
      for i in range(len(table.rows)):
        row = table.rows[i]
        for j in range(len(row.cells)):
          cell = row.cells[j]
          cell_text = cell.text.strip()
          if cell_text == "" or cell_text.startswith("##") == False:
            continue
          if not re.match(r'####.*', cell_text):
            pass
          cnt += 1
          log(f" {cell_text} -> Slide {s}, Shape {sh} -> Cell[{i},{j}]")
          num = cell_text.replace("##", "")
          
          if num in imgs.keys():
            img_path = imgs[num]
            if not os.path.isfile(img_path):
              log(f" PASS: 이미지 파일을 찾을 수 없음")
              continue
            cleft, ctop, cwidth, cheight = calculate_cell_position(table, i, j, cell)
            try:
              img_bytes = get_optimized_image_bytes(img_path)
              slides[s].shapes.add_picture(img_bytes, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
            except Exception as e:
              slides[s].shapes.add_picture(img_path, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
            
            cell.text = ""
          else:
            log(f" PASS: 해당 번호의 이미지가 없음")

  if cnt > 0:
    log(f"--OLE 객체 처리 완료\n")
    result_file = ppt_path.replace(".pptx", "_ole.pptx")
    prs.save(result_file)
    return result_file
  else:
    log(f"--PASS")
    return None

###########################################################################
# PPT 스마트 자동 이미지 삽입 (시험명 폴더/시료/조건 자동 매칭)
###########################################################################
def smart_ppt_img_auto(UI):
  global sub, close_when_done
  progress(0.1)
  
  def show_err_and_exit(msg):
    sub.after(0, lambda: messagebox.showerror("오류", msg))
    sub.after(0, sub.destroy)
  
  input_files = UI.get("_input_files", [])
  input_file_cnt = len(input_files)
  if input_file_cnt <= 0:
    show_err_and_exit("처리할 이미지 폴더를 추가해주세요!")
    return
  
  target_files = UI.get("_output_files", [])
  target_file_cnt = len(target_files)
  if target_file_cnt <= 0:
    show_err_and_exit("처리할 파워포인트 파일을 추가해주세요!")
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    show_err_and_exit("Cell 여백은 숫자만 입력 가능합니다.")
    return
  padding = ppt_Cm(float(padding))

  def norm(s):
    if not s:
      return ""
    s = str(s).lower()
    s = s.replace("(+)", "supplyline")
    s = s.replace("(-)", "returnline")
    s = s.replace("qpk", "qp").replace("qp", "qpk")
    s = re.sub(r'([xyz])\+', r'\1plus', s)
    s = re.sub(r'([xyz])\-', r'\1minus', s)
    ret = re.sub(r'[^a-zA-Z0-9가-힣]', '', s)
    if "시험품" in ret and "셋업" not in ret:
      ret = ret.replace("시험품", "시험품셋업")
    return ret

  try:
    log("스마트 이미지 자동 매칭 준비중...", True)
    root_dirs = input_files
    
    # 루트 폴더 및 하위 폴더 정보 수집
    folder_map = {}
    all_files_map = {}
    
    for rdir in root_dirs:
      if not os.path.isdir(rdir):
        continue
      folder_map[norm_with_space(os.path.basename(rdir))] = rdir
      for root, dirs, files in os.walk(rdir):
        for d in dirs:
          folder_map[norm_with_space(d)] = os.path.join(root, d)
        for f in files:
          if f.lower().endswith((".png", ".jpg", ".jpeg", ".bmp")):
            all_files_map[f] = os.path.join(root, f)

    log(f"감지된 시험 폴더 개수: {len(folder_map)}개")
    log("파워포인트 슬라이드/표 스마트 분석 및 삽입 시작...", True)
    
    last_file_path = ""
    for i in range(target_file_cnt):
      ppt_path = target_files[i]
      prs = Presentation(ppt_path)
      log(f"[{i+1}/{target_file_cnt}] 처리중: {os.path.basename(ppt_path)}")

      last_matched_dir = None
      slides = prs.slides
      for s_idx, slide in enumerate(slides):
        # 1. 슬라이드 제목/텍스트 추출로 시험명 구하기
        slide_text_combined = ""
        for shape in slide.shapes:
          if shape.has_text_frame:
            slide_text_combined += " " + shape.text_frame.text
        
        # 슬라이드와 가장 잘 맞는 하위 폴더 찾기 (약어 매핑 포함)
        target_dir = find_matching_folder(slide_text_combined, folder_map)
        if not target_dir and last_matched_dir:
          target_dir = last_matched_dir
        elif target_dir:
          last_matched_dir = target_dir
        
        # 파일 수집 (슬라이드 전용 폴더 또는 전체 이미지)
        if target_dir:
          log(f"   └ [폴더 매칭 성공]: {os.path.basename(target_dir)}")
          search_files = [f for f in all_files_map.values() if f.startswith(target_dir)]
          if "transientimmunity" in norm(sec_header):
              search_files.extend([f for f in all_files_map.values() if "cti" in f.lower() and f not in search_files])
        else:
          log(f"   └ [전체 폴더 검색 모드]")
          search_files = list(all_files_map.values())

        # 표 객체 탐색
        for sh_idx, shape in enumerate(slide.shapes):
          if shape.shape_type != MSO_SHAPE_TYPE.TABLE:
            continue
          
          table = shape.table
          num_rows = len(table.rows)
          num_cols = len(table.columns)

          table_self_text = " ".join([cell.text for row in table.rows for cell in row.cells if cell.text.strip()])
          skip_kws = ["개정번호", "발행일", "Revision History", "기기명", "Serial No.", "제조사", "모델명", "Equipment List"]
          if any(kw in table_self_text for kw in skip_kws):
            continue

          # 표의 현재 시료 번호(Sample No.) 추적
          current_sample = ""
          sample_slot_counter = 0

          for r_idx in range(num_rows):
            row = table.rows[r_idx]
            if len(row.cells) == 0:
              continue
            
            # 시료 번호 확인 (첫 번째 열 확인)
            c0_text = row.cells[0].text.strip()
            if c0_text and c0_text != "시료품 No." and ("#" in c0_text or c0_text.isdigit() or "시료" in c0_text):
              sample_match = re.search(r'#?(\d+)', c0_text)
              if sample_match:
                new_sample = sample_match.group(1)
                if new_sample != current_sample:
                  current_sample = new_sample
                  sample_slot_counter = 0

            for c_idx in range(len(row.cells)):
              cell = row.cells[c_idx]
              cell_text = cell.text.strip()

              # 헤더 셀인 경우 건너뜀 (사진, 이미지, 첨부 같은 예약어가 있으면 빈칸으로 간주)
              if cell_text and not cell_text.startswith("##") and not any(kw in cell_text for kw in ["사진", "이미지", "첨부"]):
                continue

              # 태그가 있거나 비어있는 셀 (이미지 삽입 대상 셀)
              sample_slot_counter += 1
              
              # 1) 헤더 컨텍스트 수집 (위쪽 행 탐색)
              sec_header = ""
              cond_header = ""
              
              # 바로 위쪽 행의 텍스트 (조건 예: 50 ms)
              if r_idx > 0:
                try:
                  cond_header = table.rows[r_idx - 1].cells[c_idx].text.strip()
                except IndexError:
                  pass
              
              # 2개 이상 위쪽 행 탐색 (구획 예: 시험 중 - 시험 1, 시험 전, 시험 후)
              for check_r in range(r_idx - 1, -1, -1):
                try:
                  t = table.rows[check_r].cells[c_idx].text.strip()
                  if "시험" in t or "전" in t or "후" in t or "Condition" in t:
                    sec_header = t
                    break
                except IndexError:
                  pass

              target_img_path = None
              
              # A. ## 태그 매칭 (기존 방식 지원)
              if cell_text.startswith("##"):
                num_tag = cell_text.replace("##", "")
                for fpath in search_files:
                  fname_no_ext = os.path.splitext(os.path.basename(fpath))[0]
                  if fname_no_ext == num_tag:
                    target_img_path = fpath
                    break

              # [NEW] VTE Data Specific Matching (PPT)
              if not target_img_path and current_sample:
                cap_lower = (sec_header + " " + cond_header).lower()
                if ("fast" in cap_lower or "slow" in cap_lower) and ("on to off" in cap_lower or "off to on" in cap_lower):
                  t_req = "f" if "fast" in cap_lower else "s"
                  sw_req = "nc" if "on to off" in cap_lower else "no"
                  
                  w_req = ""
                  if "1000" in cap_lower or "1 ms" in cap_lower or "1ms" in cap_lower: w_req = "1000"
                  elif "100" in cap_lower: w_req = "100"
                  elif "1" in cap_lower: w_req = "1"
                  
                  best_vte_match = None
                  best_vte_score = -1
                  
                  for fpath in all_files_map.values():
                    score = 0
                    fn_raw = os.path.splitext(os.path.basename(fpath))[0].lower()
                    parts = fn_raw.replace("#", "").split("_")
                    if len(parts) >= 4:
                      f_samp = parts[0]
                      f_t = parts[1]
                      f_line = parts[2]
                      f_w = parts[3]
                      f_sw = parts[4] if len(parts) >= 5 else ""
                      
                      if current_sample and current_sample != f_samp:
                        continue
                        
                      f_w_norm = ""
                      if "1000" in f_w or "1ms" in f_w: f_w_norm = "1000"
                      elif "100" in f_w: f_w_norm = "100"
                      elif "1" in f_w: f_w_norm = "1"
                      
                      if f_t == t_req and f_w_norm == w_req and f_sw == sw_req:
                        score = 100
                        if f_line in slide_text_combined.lower():
                          score += 50
                        
                        if score > best_vte_score:
                          best_vte_score = score
                          best_vte_match = fpath
                          
                  if best_vte_match:
                    target_img_path = best_vte_match

              # B. 키워드 매칭 (시료번호 + 시험항목 + 조건)
              if not target_img_path and current_sample:
                s_norm = norm(current_sample)
                sec_norm = norm(sec_header)
                cond_norm = norm(cond_header)

                best_match = None
                best_score = -1
                for fpath in search_files:
                  fn_raw = os.path.splitext(os.path.basename(fpath))[0]
                  fn_norm = norm(fn_raw)
                  fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
                  
                  score = 0
                  is_match = False
                  if s_norm in fn_norm or f"#{s_norm}" in fn_raw:
                    if (sec_norm and sec_norm in fn_norm) or (cond_norm and cond_norm in fn_norm) or (fn_clean and fn_clean in sec_norm):
                      is_match = True
                    elif ("시험전" in sec_norm and "시험전" in fn_norm) or ("시험후" in sec_norm and "시험후" in fn_norm):
                      is_match = True
                      
                  if is_match:
                    score = len(fn_norm)
                    dir_keys = ["xplus", "xminus", "yplus", "yminus", "zplus", "zminus", "ambient"]
                    if any(dk in sec_norm for dk in dir_keys) or any(dk in cond_norm for dk in dir_keys):
                      if any(dk in fn_norm for dk in dir_keys):
                        score += 100
                      elif "dut" in fn_norm or "시험품" in fn_norm:
                        score -= 50
                    if score > best_score:
                      best_score = score
                      best_match = fpath
                      
                if best_match:
                  target_img_path = best_match

              # C. 순서 번호 매칭 (예: 2_01.png, 2_02.png 또는 01.png, 02.png)
              if not target_img_path:
                seq_str1 = f"{current_sample}_{sample_slot_counter:02d}" if current_sample else ""
                seq_str2 = f"{current_sample}_{sample_slot_counter}" if current_sample else ""
                seq_str3 = f"{sample_slot_counter:02d}"
                seq_str4 = f"{sample_slot_counter}"

                for fpath in search_files:
                  fn = os.path.splitext(os.path.basename(fpath))[0]
                  if (seq_str1 and fn == seq_str1) or (seq_str2 and fn == seq_str2) or fn == seq_str3 or fn == seq_str4:
                    target_img_path = fpath
                    break

              # 이미지 발견 시 PPT 셀에 삽입
              if target_img_path and os.path.isfile(target_img_path):
                cleft, ctop, cwidth, cheight = calculate_cell_position(table, r_idx, c_idx, cell)
                log(f"   [삽입] 시료#{current_sample} Slot {sample_slot_counter} -> {os.path.basename(target_img_path)}")
                
                try:
                  img_bytes = get_optimized_image_bytes(target_img_path)
                  slides[s_idx].shapes.add_picture(img_bytes, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                except Exception:
                  slides[s_idx].shapes.add_picture(target_img_path, left=cleft+padding, top=ctop+padding, width=cwidth-padding*2, height=cheight-padding*2)
                
                cell.text = ""

      result_file = ppt_path.replace(".pptx", "_스마트이미지삽입.pptx")
      last_file_path = result_file
      prs.save(result_file)
      log(f"-- 저장 완료: {result_file}\n")
      progress(0.5 + 0.5 * (i + 1) / target_file_cnt)

  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 파워포인트 파일이 이미 PowerPoint에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS PowerPoint에서 열려 있어 저장할 수 없습니다.\n\nPowerPoint 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return

  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()

###########################################################################
# Word 스마트 자동 이미지 삽입 (시험명 폴더/시료/조건 자동 매칭)
###########################################################################
def smart_word_img_auto(UI):
  global sub, close_when_done
  progress(0.1)
  
  def show_err_and_exit(msg):
    sub.after(0, lambda: messagebox.showerror("오류", msg))
    sub.after(0, sub.destroy)
  
  input_files = UI.get("_input_files", [])
  input_file_cnt = len(input_files)
  if input_file_cnt <= 0:
    show_err_and_exit("처리할 이미지 폴더를 추가해주세요!")
    return
  
  target_files = UI.get("_output_files", [])
  target_file_cnt = len(target_files)
  if target_file_cnt <= 0:
    show_err_and_exit("처리할 워드 파일을 추가해주세요!")
    return
  
  padding = UI["padding_entry"].get().strip()

  if is_not_int_or_float(padding):
    show_err_and_exit("Cell 여백은 숫자만 입력 가능합니다.")
    return
  padding = Cm(float(padding))

  def norm(s):
    if not s:
      return ""
    s = str(s).lower()
    s = s.replace("(+)", "supplyline")
    s = s.replace("(-)", "returnline")
    s = s.replace("qpk", "qp").replace("qp", "qpk")
    s = re.sub(r'([xyz])\+', r'\1plus', s)
    s = re.sub(r'([xyz])\-', r'\1minus', s)
    ret = re.sub(r'[^a-zA-Z0-9가-힣]', '', s)
    if "시험품" in ret and "셋업" not in ret:
      ret = ret.replace("시험품", "시험품셋업")
    return ret

  try:
    log("Word 스마트 이미지 자동 매칭 준비중...", True)
    root_dirs = input_files
    
    folder_map = {}
    all_files_map = {}
    
    for rdir in root_dirs:
      if not os.path.isdir(rdir):
        continue
      folder_map[norm_with_space(os.path.basename(rdir))] = rdir
      for root, dirs, files in os.walk(rdir):
        for d in dirs:
          folder_map[norm_with_space(d)] = os.path.join(root, d)
        for f in files:
          if f.lower().endswith((".png", ".jpg", ".jpeg", ".bmp")):
            all_files_map[f] = os.path.join(root, f)

    # 엑셀 그래프 추출 및 추가
    excel_files = []
    for rdir in root_dirs:
      if os.path.isdir(rdir):
        for root, dirs, files in os.walk(rdir):
          for f in files:
            if f.lower().endswith((".xlsx", ".xls")):
              excel_files.append(os.path.join(root, f))
              
    if excel_files:
      import tempfile
      excel_out_dir = os.path.join(tempfile.gettempdir(), "dtnc_excel_charts")
      if not os.path.exists(excel_out_dir):
          os.makedirs(excel_out_dir)
      
      for ex in excel_files:
          log(f"엑셀 그래프 자동 추출 중: {os.path.basename(ex)}", True)
          extracted_imgs = extract_excel_charts(ex, excel_out_dir)
          for img in extracted_imgs:
              fname = os.path.basename(img)
              all_files_map[fname] = img

    log(f"감지된 시험 폴더 개수: {len(folder_map)}개")
    log("워드 문단/표 스마트 분석 및 삽입 시작...", True)
    def get_preceding_text(table, num_paras=50):
      text = ""
      curr = table._element.getprevious()
      count = 0
      while curr is not None and count < num_paras:
          if curr.tag.endswith('tbl'):
              break
          if curr.tag.endswith('p'):
              from docx.text.paragraph import Paragraph
              p = Paragraph(curr, table._parent)
              text = p.text + " " + text
              count += 1
          curr = curr.getprevious()
      return text

    last_file_path = ""
    for i in range(target_file_cnt):
      file_path = target_files[i]
      doc = Document(file_path)
      log(f"[{i+1}/{target_file_cnt}] 처리중: {os.path.basename(file_path)}")

      last_matched_dir = None
      is_data_chapter = False
      used_images = set()
      for t_idx, table in enumerate(doc.tables):
        num_rows = len(table.rows)
        num_cols = len(table.columns)

        table_context_text = get_preceding_text(table, 50)
        ctx_lower = table_context_text.lower()
        if "data" in ctx_lower or "데이터" in ctx_lower or "그래프" in ctx_lower or "graph" in ctx_lower:
            is_data_chapter = True
        elif "setup" in ctx_lower or "셋업" in ctx_lower or "사진" in ctx_lower or "photo" in ctx_lower:
            is_data_chapter = False
        table_self_text = " ".join([cell.text for row in table.rows for cell in row.cells if cell.text.strip()])
        combined_search_text = table_context_text + " " + table_self_text

        skip_kws = ["개정번호", "발행일", "Revision History", "기기명", "Serial No.", "제조사", "모델명", "Equipment List"]
        if any(kw in table_self_text for kw in skip_kws):
          log(f"   └ [표 건너뜀] 불필요한 표로 판단됨 (개정 이력/장비 목록 등)")
          continue

        # 폴더 매칭 (약어 매핑 포함)
        target_dir = find_matching_folder(combined_search_text, folder_map)
        if not target_dir and last_matched_dir:
          target_dir = last_matched_dir
        elif target_dir:
          last_matched_dir = target_dir

        if target_dir:
          log(f"   └ [폴더 매칭]: {os.path.basename(target_dir)}")
          search_files = [f for f in all_files_map.values() if f.startswith(target_dir)]
          if "transientimmunity" in norm(sec_header):
              search_files.extend([f for f in all_files_map.values() if "cti" in f.lower() and f not in search_files])
        else:
          log(f"   └ [전체 폴더 검색 모드]")
          search_files = list(all_files_map.values())

        current_sample = ""
        sample_slot_counter = 0

        samp_match = re.search(r'no\.?\s*\[\s*#?(\d+)\s*\]', table_context_text, re.IGNORECASE)
        if samp_match:
            current_sample = samp_match.group(1)

        for r_idx in range(num_rows):
          row = table.rows[r_idx]
          if len(row.cells) == 0:
            continue
          
          c0_text = row.cells[0].text.strip()
          if c0_text and c0_text != "시료품 No." and ("#" in c0_text or c0_text.isdigit() or "시료" in c0_text):
            sample_match = re.search(r'#?(\d+)', c0_text)
            if sample_match:
              new_sample = sample_match.group(1)
              if new_sample != current_sample:
                current_sample = new_sample
                sample_slot_counter = 0

          for c_idx in range(len(row.cells)):
            cell = row.cells[c_idx]
            cell_text = cell.text.strip()

            # 헤더 셀 제외 (사진, 이미지, 첨부 같은 예약어가 있으면 빈칸으로 간주)
            if cell_text and not cell_text.startswith("##") and not any(kw in cell_text for kw in ["사진", "이미지", "첨부"]):
              continue

            sample_slot_counter += 1

            # 1) 헤더 및 캡션 컨텍스트 수집 (위쪽 행 및 아래쪽 캡션 행 탐색)
            sec_header = ""
            cond_header = ""
            cap_text = ""
            cap_norm = ""
            
            # 아래쪽 행에 캡션이 있는 경우 (그림 양식: 이미지 셀 아래 캡션 셀)
            if r_idx < num_rows - 1:
              try:
                cap_candidate = table.rows[r_idx + 1].cells[c_idx].text.strip()
                if cap_candidate and not cap_candidate.startswith("##"):
                  cap_text = cap_candidate
                  cap_norm = norm(cap_text)
              except IndexError:
                pass
                
            # [ABSOLUTE RULE] Excel charts should NEVER be recognized as test photos
            search_files_for_cell = search_files
            is_setup_ctx = ("setup" in ctx_lower or "셋업" in ctx_lower or "사진" in ctx_lower or "photo" in ctx_lower or 
                            "setup" in cap_norm or "셋업" in cap_norm or "사진" in cap_norm or "photo" in cap_norm)
            
            if is_setup_ctx:
                search_files_for_cell = [f for f in search_files if "dtnc_excel_charts" not in f]
            else:
                # [ABSOLUTE RULE] CES 항목의 시험 결과(동작 모드 등 명시) 표에는 셋업 이미지가 들어가지 않도록 방어
                is_ces_item = target_dir and "ces" in target_dir.lower().replace(" ", "")
                if not is_ces_item and not target_dir and "ces" in ctx_lower.replace(" ", ""):
                    is_ces_item = True
                    
                if is_ces_item and ("동작 모드" in ctx_lower or "mode" in ctx_lower or "data" in ctx_lower or "그래프" in ctx_lower):
                    search_files_for_cell = [f for f in search_files_for_cell if "setup" not in os.path.basename(f).lower() and "셋업" not in os.path.basename(f).lower()]

            # 위쪽 행의 텍스트
            if r_idx > 0:
              try:
                cond_header = table.rows[r_idx - 1].cells[c_idx].text.strip()
              except IndexError:
                pass
            
            for check_r in range(r_idx - 1, -1, -1):
              try:
                t = table.rows[check_r].cells[c_idx].text.strip()
                if "시험" in t or "전" in t or "후" in t or "Condition" in t:
                  sec_header = t
                  break
              except IndexError:
                pass

            target_img_path = None

            # A. ## 태그 매칭
            if cell_text.startswith("##"):
              num_tag = cell_text.replace("##", "")
              for fpath in search_files_for_cell:
                fname_no_ext = os.path.splitext(os.path.basename(fpath))[0]
                if fname_no_ext == num_tag:
                  target_img_path = fpath
                  break

            # B. 아래쪽 캡션명 기반 파일 매칭 (예: "BCI_셋업.jpg", "BCI_LISN.jpg", "BCI_밧데리.jpg", "셋업.jpg")
            if cap_text:
              cap_norm = norm(cap_text)
              if "battery" in cap_norm or "밧데리" in cap_norm or "배터리" in cap_norm:
                cap_norm += "battery밧데리배터리"
              is_ti_item = False
              temp_ctx = norm(sec_header) + norm(cond_header) + (target_dir.lower().replace(" ", "") if target_dir else "")
              if any(kw in temp_ctx for kw in ["ti", "ccc", "icc", "transientimmunity", "cti"]):
                  is_ti_item = True
                  
              if "can" in cap_norm or "캔" in cap_norm or "caninterface" in cap_norm:
                if is_ti_item:
                  # CTI, CCC, ICC 항목에서만 'CAN', 'CAN INTERFACE'를 'CAN 통신 연결'로 확장 인식
                  cap_norm += "can캔통신연결caninterface"
                else:
                  cap_norm += "can캔caninterface"
              
              if "시험품" in cap_norm or "dut" in cap_norm:
                if "fast" in cap_norm: cap_norm += "tedutfastfdutdutfast"
                elif "slow" in cap_norm: cap_norm += "tedutslowsdutdutslow"
              
              if "시험셋업" in cap_norm or "setup" in cap_norm or "셋업" in cap_norm:
                if "fast" in cap_norm: cap_norm += "tesetupfastfast셋업fsetupsetupfast"
                elif "slow" in cap_norm: cap_norm += "tesetupslowslow셋업ssetupsetupslow"
                else: cap_norm += "setup셋업시험셋업"
                
                if "dut" in cap_norm or "시험품" in cap_norm:
                  cap_norm += "d시험셋업"
                
              if "contact" in cap_norm or "컨택" in cap_norm:
                cap_norm += "contact컨택discharge방전esdiesdiislandisland"
              if "discharge" in cap_norm or "방전" in cap_norm:
                cap_norm += "discharge방전"

              # [NEW] VTE Data Specific Matching
              if not target_img_path and cap_text:
                cap_lower = cap_text.lower()
                if ("fast" in cap_lower or "slow" in cap_lower) and ("on to off" in cap_lower or "off to on" in cap_lower):
                  t_req = "f" if "fast" in cap_lower else "s"
                  sw_req = "nc" if "on to off" in cap_lower else "no"
                  
                  w_req = ""
                  if "1000" in cap_lower or "1 ms" in cap_lower or "1ms" in cap_lower: w_req = "1000"
                  elif "100" in cap_lower: w_req = "100"
                  elif "1" in cap_lower: w_req = "1"
                  
                  best_vte_match = None
                  best_vte_score = -1
                  
                  for fpath in all_files_map.values():
                    if fpath in used_images: continue
                    score = 0
                    fn_raw = os.path.splitext(os.path.basename(fpath))[0].lower()
                    parts = fn_raw.replace("#", "").split("_")
                    if len(parts) >= 4:
                      f_samp = parts[0]
                      f_t = parts[1]
                      f_line = parts[2]
                      f_w = parts[3]
                      f_sw = parts[4] if len(parts) >= 5 else ""
                      
                      if current_sample and current_sample != f_samp:
                        continue
                        
                      f_w_norm = ""
                      if "1000" in f_w or "1ms" in f_w: f_w_norm = "1000"
                      elif "100" in f_w: f_w_norm = "100"
                      elif "1" in f_w: f_w_norm = "1"
                      
                      if f_t == t_req and f_w_norm == w_req and f_sw == sw_req:
                        score = 100
                        if f_line in table_context_text.lower():
                          score += 50
                        
                        if score > best_vte_score:
                          best_vte_score = score
                          best_vte_match = fpath
                          
                  if best_vte_match:
                    target_img_path = best_vte_match

              # [NEW] Product Photo Specific Matching
              if not target_img_path and cap_text:
                is_prod_photo_cap = any(k in cap_norm for k in ["전면", "후면", "측면", "상면", "하면", "외관", "제품"])
                if is_prod_photo_cap:
                  best_prod_match = None
                  best_prod_score = -1
                  for fpath in all_files_map.values():
                    if fpath in used_images: continue
                    fpath_clean = fpath.replace(" ", "")
                    if "제품사진" not in fpath_clean and "시험품사진" not in fpath_clean:
                      continue
                      
                    fn_raw = os.path.splitext(os.path.basename(fpath))[0]
                    fn_norm = norm(fn_raw)
                    
                    score = 0
                    
                    if current_sample:
                      if norm(current_sample) in fn_norm or f"#{current_sample}" in fn_raw:
                        score += 100
                      elif re.search(r'\d+', fn_raw): 
                        score -= 50
                    
                    if "전면" in cap_norm and "전면" in fn_norm: score += 50
                    if "후면" in cap_norm and "후면" in fn_norm: score += 50
                    if "측면" in cap_norm and "측면" in fn_norm: score += 50
                    if "상면" in cap_norm and "상면" in fn_norm: score += 50
                    if "하면" in cap_norm and "하면" in fn_norm: score += 50
                    if "외관" in cap_norm and "외관" in fn_norm: score += 10
                    if "제품" in cap_norm and "제품" in fn_norm: score += 10
                    
                    if score > 0 and score > best_prod_score:
                      best_prod_score = score
                      best_prod_match = fpath
                      
                  if best_prod_match:
                    target_img_path = best_prod_match

              # 1차: 아직 사용되지 않은 이미지 우선 탐색 (가장 정확한 매칭)
              if not target_img_path:
                best_match = None
                best_score = -1
                for fpath in search_files_for_cell:
                  if fpath in used_images:
                    continue
                  fn_raw = os.path.splitext(os.path.basename(fpath))[0]
                  fn_norm = norm(fn_raw)
                  fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
                  
                  score = 0
                  is_match = False
                  if (fn_clean and fn_clean in cap_norm) or (cap_norm and fn_norm in cap_norm):
                    is_match = True
                    
                  # 보조 키워드 매칭 추가 지원 (한영 혼용 지원)
                  if not is_match:
                    synonyms = [
                        ["셋업", "setup"], ["lisn"], ["밧데리", "배터리", "battery"], 
                        ["can", "canin", "can통신연결", "caninterface", "cancanoe", "canoe", "can통신"], ["canmonitoring", "can통신모니터링"], ["linmonitoring", "lin통신모니터링"], ["모니터링", "monitoring", "외부모니터링"], ["시뮬레이터", "simulator", "sim"], 
                        ["컨트롤룸", "controlroom", "shieldroom"], ["장비", "equipment"], ["모터", "motor"], 
                        ["contact", "컨택", "접촉"], ["discharge", "방전"], ["esdi", "esdiisland", "island", "아일랜드"], 
                        ["optic", "옵틱"], ["air", "기중"], ["pin", "핀"]
                    ]
                    for syn_group in synonyms:
                      if any(kw in fn_norm for kw in syn_group) and any(kw in cap_norm for kw in syn_group):
                        is_match = True
                        break
                        
                    if not is_match and ("dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm):
                      if "fast" in cap_norm and "f" in fn_norm: is_match = True
                      if "slow" in cap_norm and "s" in fn_norm: is_match = True
                      
                    if not is_match:
                      if "2080" in fn_clean and "20" in cap_norm and "80" in cap_norm: is_match = True
                      for freq in ["30", "50", "150", "200", "222", "450", "750", "1000", "2500", "3100", "5850", "5925", "6000"]:
                        if freq in fn_clean and freq in cap_norm: is_match = True
                      if "rod" in fn_clean and "rod" in cap_norm: is_match = True
                      if "bic" in fn_clean and ("biconical" in cap_norm or "bic" in cap_norm): is_match = True
                      if "log" in fn_clean and ("log" in cap_norm or "logperiodic" in cap_norm): is_match = True
                      if "horn" in fn_clean and "horn" in cap_norm: is_match = True
                      
                      if "transientimmunity" in norm(sec_header) or "ti" in (target_dir.lower() if target_dir else fn_norm) or "ccc" in fn_norm or "icc" in fn_norm:
                          cti_map = {
                              "p1": ["pulse1"], "p2a": ["pulse2a"], "p2b": ["pulse2b"], "p3a": ["pulse3a"], "p3b": ["pulse3b"], "p4": ["pulse4"], "p5": ["pulse5b"], "p5b": ["pulse5b"],
                              "pccc3a": ["pulsea"], "ccc3a": ["pulsea"], "pccc3b": ["pulseb"], "ccc3b": ["pulseb"],
                              "piccneg": ["pulsenegative2b"], "iccneg": ["pulsenegative2b"], "piccpos": ["pulsepositive2a"], "iccpos": ["pulsepositive2a"]
                          }
                          for k, v_list in cti_map.items():
                              if fn_clean.startswith(k) and any(v in cap_norm for v in v_list):
                                  is_match = True
                                  break
                              
                      temp_ctx = cap_norm + norm(sec_header) + norm(cond_header)
                      if (is_data_chapter or any(kw in temp_ctx for kw in ["data", "데이터", "그래프", "graph"])) and ("data" in fn_norm or "그래프" in fn_norm or "re1" in fn_norm or "re2" in fn_norm or "ver" in fn_norm or "hor" in fn_norm or "plus" in fn_norm or "minus" in fn_norm or "supplyline" in fn_norm or "returnline" in fn_norm or "qpk" in fn_norm or "50" in fn_norm or "750" in fn_norm or "cal" in fn_norm or "cw" in fn_norm or "am" in fn_norm):
                        is_match = True
                        
                  if is_match:
                    score = len(fn_norm)
                    
                    ctx_all = cap_norm + norm(sec_header) + norm(cond_header)
                    
                    if current_sample:
                        if f"#{current_sample}" in fn_raw or f"시료{current_sample}" in fn_raw:
                            score += 500
                        elif current_sample in re.findall(r'\d+', fn_raw):
                            score += 50
                            
                    mode_match = re.search(r'mode\s*(\d+)|모드\s*(\d+)', table_context_text, re.IGNORECASE)
                    if mode_match:
                        mode_num = mode_match.group(1) or mode_match.group(2)
                        if f"mode{mode_num}" in fn_norm or f"모드{mode_num}" in fn_norm:
                            score += 500
                            
                    for n in re.findall(r'\d+', fn_clean):
                        if n in ctx_all: score += 50
                        
                    if "transientimmunity" in ctx_all or "ti" in (target_dir.lower() if target_dir else fn_norm) or "ccc" in fn_norm or "icc" in fn_norm:
                        cti_map = {
                            "p1": ["pulse1"], "p2a": ["pulse2a"], "p2b": ["pulse2b"], "p3a": ["pulse3a"], "p3b": ["pulse3b"], "p4": ["pulse4"], "p5": ["pulse5b"], "p5b": ["pulse5b"],
                            "pccc3a": ["pulsea"], "ccc3a": ["pulsea"], "pccc3b": ["pulseb"], "ccc3b": ["pulseb"],
                            "piccneg": ["pulsenegative2b"], "iccneg": ["pulsenegative2b"], "piccpos": ["pulsepositive2a"], "iccpos": ["pulsepositive2a"]
                        }
                        for k, v_list in cti_map.items():
                            if fn_clean.startswith(k):
                                if any(v in ctx_all for v in v_list): score += 1000
                                else: score -= 1000
                                break

                    if "mfi" in (target_dir.lower() if target_dir else fn_norm):
                        if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                        if "600" in ctx_all: ctx_all += "dc"
                        if "650" in ctx_all: ctx_all += "ac"
                        
                    if "mfe" in (target_dir.lower() if target_dir else fn_norm) or "icnirp" in (target_dir.lower() if target_dir else fn_norm):
                        axis_match = re.search(r'([xyz])(plus|minus)(\d+)', fn_clean)
                        if axis_match:
                            a, sign, num = axis_match.groups()
                            if f"{a}{sign}{num}" in ctx_all: score += 500
                            else: score -= 500
                        else:
                            has_dut = "dut" in fn_clean or "시험품" in fn_clean or "_d_" in fn_raw.lower() or bool(re.search(r'^d\d', fn_clean)) or "안테나d" in fn_clean
                            has_harness = "har" in fn_clean or "하네스" in fn_clean or "_h_" in fn_raw.lower() or bool(re.search(r'^h\d', fn_clean)) or "안테나h" in fn_clean
                            ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                            ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all or "har" in ctx_all
                            
                            if has_dut or ctx_has_dut:
                                if has_dut and ctx_has_dut: score += 200
                                else: score -= 500
                            if has_harness or ctx_has_harness:
                                if has_harness and ctx_has_harness: score += 200
                                else: score -= 500
                                
                            if "mfe60" in (target_dir.lower() if target_dir else fn_norm):
                                if "시험셋업dut" in cap_norm:
                                    if "안테나d" in fn_clean or "_d_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험셋업harness" in cap_norm or "시험셋업har" in cap_norm:
                                    if "안테나h" in fn_clean or "_h_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험품셋업" in cap_norm:
                                    if "시험품" in fn_clean and "안테나" not in fn_clean:
                                        score += 20000
                                    else:
                                        score -= 20000
                            elif "icnirp" in (target_dir.lower() if target_dir else fn_norm):
                                if "시험셋업dut" in cap_norm:
                                    if "안테나" in fn_clean and "안테나h" not in fn_clean and "_h_" not in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험셋업harness" in cap_norm or "시험셋업har" in cap_norm:
                                    if "안테나h" in fn_clean or "_h_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                
                            for ax in ['x', 'y', 'z']:
                                if f"{ax}축" in fn_clean or f"dut{ax}" in fn_clean or f"har{ax}" in fn_clean or f"harness{ax}" in fn_clean or f"시험품{ax}" in fn_clean or f"하네스{ax}" in fn_clean:
                                    if f"{ax}축" in ctx_all or f"dut{ax}" in ctx_all or f"harness{ax}" in ctx_all or f"har{ax}" in ctx_all:
                                        score += 200
                                    else:
                                        score -= 500
                        
                    if "esdi" in (target_dir.lower() if target_dir else fn_norm):
                        if "contact" in ctx_all or "접촉" in ctx_all:
                            if "island" in fn_clean or "esdiisland" in fn_clean: score += 500
                        elif "island" in fn_clean or "esdiisland" in fn_clean:
                            score -= 500
                            
                    if "ces" in (target_dir.lower() if target_dir else fn_norm):
                        if "750" in fn_clean:
                            score += 200 if "750" in ctx_all else -500
                            if "750" not in ctx_all and ("setup" in fn_clean or "셋업" in fn_clean): score -= 1000
                        elif "50" in fn_clean:
                            score += 200 if "50" in ctx_all else 0
                            
                        for cl in ["allline", "powerline", "signalline"]:
                            if cl in fn_clean: score += 200 if cl in ctx_all else -500
                            
                        conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                        if conn_match:
                            port = conn_match.group(1) or conn_match.group(2)
                            if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                            else: score -= 500
                            
                        has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                        has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                        if has_no_gnd_fn or has_no_gnd_ctx:
                            if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                            else: score -= 500
                        
                    if "pt" in (target_dir.lower() if target_dir else fn_norm):
                        has_pt_freq_in_ctx = any(k in ctx_all for k in ["222", "2500", "5850", "6000", "망치", "메가", "기가", "무전"])
                        is_setup_or_dut_ctx = any(k in ctx_all for k in ["setup", "셋업", "dut", "시험품"])
                        
                        pt_mapping = [
                            (["222", "망치"], ["222", "망치"]),
                            (["2500", "메가"], ["2500", "메가", "mhz"]),
                            (["5850", "6000", "기가"], ["5850", "6000", "기가", "ghz"]),
                            (["무전"], ["무전"])
                        ]
                        for file_kws, ctx_kws in pt_mapping:
                            for f_kw in file_kws:
                                if f_kw in fn_clean:
                                    if any(c_kw in ctx_all for c_kw in ctx_kws):
                                        score += 200
                                    elif not has_pt_freq_in_ctx and is_setup_or_dut_ctx and f_kw in ["2500", "메가"]:
                                        score += 200
                                    else:
                                        score -= 500
                        
                    if "re" in (target_dir.lower() if target_dir else fn_norm):
                        nums = re.findall(r'\d+', fn_raw)
                        if "30" in nums: score += 200 if ("30" in ctx_all and "200" not in ctx_all) else -500
                        if "200" in nums: score += 200 if ("200" in ctx_all and "1000" not in ctx_all) else -500
                        if "1000" in nums: score += 200 if ("1000" in ctx_all and "5925" not in ctx_all and "6000" not in ctx_all) else -500
                        if "5925" in nums: score += 200 if "5925" in ctx_all else -500
                        if "6000" in nums: score += 200 if "6000" in ctx_all else -500
                        has_re_freq_in_ctx = any(k in ctx_all for k in ["30", "200", "1000", "5925", "6000", "mhz", "ghz"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        if "rod" in fn_clean: score += 200 if "rod" in ctx_all else -500
                        if "bic" in fn_clean:
                            if "biconical" in ctx_all or "bic" in ctx_all: score += 200
                            elif not has_re_freq_in_ctx and is_setup_ctx: score += 200
                            else: score -= 500
                        if "log" in fn_clean: score += 200 if ("log" in ctx_all or "logperiodic" in ctx_all) else -500
                        if "horn" in fn_clean: score += 200 if "horn" in ctx_all else -500
                        
                    if "ri" in (target_dir.lower() if target_dir else fn_norm) or "alse" in (target_dir.lower() if target_dir else fn_norm):
                        if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                        
                        has_dut = "dut" in fn_clean or "시험품" in fn_clean or "_d_" in fn_raw.lower() or bool(re.search(r'^d\d', fn_clean))
                        has_harness = "harness" in fn_clean or "하네스" in fn_clean or "har" in fn_clean or "_h_" in fn_raw.lower() or bool(re.search(r'^h\d', fn_clean))
                        ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                        ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all or "har" in ctx_all
                        
                        if has_dut or ctx_has_dut:
                            if has_dut and ctx_has_dut: score += 200
                            elif has_dut and ("setup" in ctx_all or "셋업" in ctx_all): pass
                            else: score -= 500
                        if has_harness or ctx_has_harness:
                            if has_harness and ctx_has_harness: score += 200
                            else: score -= 500
                            
                        fn_nums = re.findall(r'\d+', fn_raw)
                        freqs_to_check = [("20", "80"), ("80", "1000"), ("400", "1000"), ("80", "3100"), ("400", "3100"), ("3100", "6000")]
                        for f1, f2 in freqs_to_check:
                            if (f1 in fn_nums and f2 in fn_nums) or f"{f1}{f2}" in fn_clean:
                                score += 200 if (f1 in ctx_all and f2 in ctx_all) else -500
                                
                        # 단일 주파수 직접 매칭 추가
                        has_ri_freq_in_ctx = any(f in ctx_all for f in ["20", "80", "200", "400", "1000", "3100", "6000"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        for single_freq in ["80", "200", "1000", "3100", "6000"]:
                            if single_freq in fn_nums:
                                if single_freq in ctx_all:
                                    score += 100
                                elif single_freq == "80" and not has_ri_freq_in_ctx and is_setup_ctx and "h" in fn_clean:
                                    score += 2000
                                else:
                                    score -= 200
                        
                    for kw in ["ac", "dc", "plus", "minus", "lh", "rh", "supplyline", "returnline", "qpk"]:
                        if kw in fn_clean and kw in ctx_all: score += 200
                    for match in re.finditer(r'(connect|line|커넥터|라인)[a-z0-9]+|(mode|모드)[a-z0-9]+', fn_clean):
                        if match.group(0) in ctx_all: score += 200
                        
                    if "bci" in (target_dir.lower() if target_dir else fn_norm):
                        has_bci_freq_in_ctx = any(k in ctx_all for k in ["150", "450", "750"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        for bci_kw in ["cw", "am", "cal"]:
                            if bci_kw in fn_clean: score += 200 if bci_kw in ctx_all else -500
                        for bci_kw in ["150", "450", "750"]:
                            if bci_kw in fn_clean:
                                if bci_kw in ctx_all:
                                    score += 200
                                elif bci_kw == "150" and not has_bci_freq_in_ctx and is_setup_ctx:
                                    score += 200
                                else:
                                    score -= 500
                            
                        conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                        if conn_match:
                            port = conn_match.group(1) or conn_match.group(2)
                            if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                            else: score -= 500
                            
                        
                    has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                    has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                    if has_no_gnd_fn or has_no_gnd_ctx:
                        if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                        else: score -= 500
                        
                    is_monitoring_ctx = "모니터링" in ctx_all or "monitoring" in ctx_all
                    if "canmonitoring" in fn_clean or "can모니터링" in fn_clean or "can통신모니터링" in fn_clean:
                        score += 500 if is_monitoring_ctx else -1000
                    elif "linmonitoring" in fn_clean or "lin모니터링" in fn_clean or "lin통신모니터링" in fn_clean:
                        score += 500 if is_monitoring_ctx else -1000
                    elif "canin" in fn_clean or "can통신연결" in fn_clean:
                        score += 500 if ("can" in ctx_all and not is_monitoring_ctx) else -1000
                    elif "canout" in fn_clean:
                        score += 500 if ("can" in ctx_all and "out" in ctx_all) else -1000
                        
                    dir_keys = ["xplus", "xminus", "yplus", "yminus", "zplus", "zminus", "ambient"]
                    if any(dk in cap_norm for dk in dir_keys):
                      if any(dk in fn_norm for dk in dir_keys):
                        score += 100
                      elif "dut" in fn_norm or "시험품" in fn_norm:
                        score -= 50
                        
                    is_data_space = is_data_chapter or any(kw in ctx_all for kw in ["data", "데이터", "그래프", "graph", "결과", "result"])
                    is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업", "photo", "사진", "lisn", "연결"])
                    if not is_setup_space:
                      if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                        score -= 1000
                    if is_data_space and not is_setup_space:
                      if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                        continue
                      if "ces" in (target_dir.lower() if target_dir else fn_norm) and not any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]):
                        continue
                      if any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]): score += 500
                      if fn_norm and cap_norm and (fn_norm in cap_norm or cap_norm in fn_norm): score += 500
                      if "re1" in fn_norm: score += 200 if "120k" in ctx_all else -500
                      if "re2" in fn_norm: score += 200 if "1m" in ctx_all else -500
                      if "ver" in fn_norm: score += 200 if "vertical" in ctx_all else -500
                      if "hor" in fn_norm: score += 200 if "horizontal" in ctx_all else -500
                      if "supplyline" in fn_norm: score += 200 if "supplyline" in ctx_all else -500
                      if "returnline" in fn_norm: score += 200 if "returnline" in ctx_all else -500
                      if "qpk" in fn_norm: score += 200 if "qpk" in ctx_all else -500
                      
                    if is_setup_space:
                        has_dut_explicit = "dut" in fn_norm or bool(re.search(r'(^|[^a-z])d([^a-z]|$)', fn_clean))
                        has_har_explicit = "har" in fn_norm or bool(re.search(r'(^|[^a-z])h([^a-z]|$)', fn_clean))
                        has_dut_generic = "시험품" in fn_norm and not has_dut_explicit
                        has_har_generic = "하네스" in fn_norm and not has_har_explicit
                        
                        ctx_has_dut_explicit = "dut" in ctx_all
                        ctx_has_dut_generic = "시험품" in ctx_all
                        ctx_has_har_explicit = "harness" in ctx_all or "har" in ctx_all
                        ctx_has_har_generic = "하네스" in ctx_all
                        
                        if ctx_has_dut_explicit:
                            if has_dut_explicit: score += 500
                            elif has_dut_generic: score += 50
                        elif ctx_has_dut_generic:
                            if has_dut_generic: score += 200
                            elif has_dut_explicit: score += 50
                            
                        if ctx_has_har_explicit:
                            if has_har_explicit: score += 500
                            elif has_har_generic: score += 50
                        elif ctx_has_har_generic:
                            if has_har_generic: score += 200
                            elif has_har_explicit: score += 50
                    # Explicit Setup & DUT matching
                    if is_setup_space and "시험셋업" in fn_clean and "시험품" not in fn_clean:
                        if "시험품" not in cap_norm and "dut" not in cap_norm:
                            score += 5000
                    if "시험품" in fn_clean:
                        if "시험품" in cap_norm or "dut" in cap_norm:
                            score += 5000
                            
                    # Explicit AC/DC matching
                    for p_kw in ["ac", "dc"]:
                        if p_kw in fn_clean:
                            if p_kw in ctx_all: score += 5000
                            else: score -= 5000
                    
                    if score > best_score:
                      best_score = score
                      best_match = fpath
                      
                if best_match:
                  target_img_path = best_match

              # 2차: 만약 다 못 찾았으면, 이미 사용된 이미지 중에서라도 다시 탐색 (안전망)
              if not target_img_path:
                best_match = None
                best_score = -1
                for fpath in search_files_for_cell:
                  fn_raw = os.path.splitext(os.path.basename(fpath))[0]
                  fn_norm = norm(fn_raw)
                  fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
                  
                  score = 0
                  is_cti_match = False
                  if "transientimmunity" in cap_norm + norm(sec_header) or "ti" in (target_dir.lower() if target_dir else fn_norm) or "ccc" in fn_norm or "icc" in fn_norm:
                      cti_map = {
                          "p1": ["pulse1"], "p2a": ["pulse2a"], "p2b": ["pulse2b"], "p3a": ["pulse3a"], "p3b": ["pulse3b"], "p4": ["pulse4"], "p5": ["pulse5b"], "p5b": ["pulse5b"],
                          "pccc3a": ["pulsea"], "ccc3a": ["pulsea"], "pccc3b": ["pulseb"], "ccc3b": ["pulseb"],
                          "piccneg": ["pulsenegative2b"], "iccneg": ["pulsenegative2b"], "piccpos": ["pulsepositive2a"], "iccpos": ["pulsepositive2a"]
                      }
                      for k, v_list in cti_map.items():
                          if fn_clean.startswith(k) and any(v in cap_norm for v in v_list):
                              is_cti_match = True
                              break

                  if (fn_clean and fn_clean in cap_norm) or (cap_norm and fn_norm in cap_norm) or is_cti_match:
                    score = len(fn_norm)
                    if is_cti_match: score += 1000
                    
                    ctx_all = cap_norm + norm(sec_header) + norm(cond_header)
                    for n in re.findall(r'\d+', fn_clean):
                        if n in ctx_all: score += 200
                        
                    if "mfi" in (target_dir.lower() if target_dir else fn_norm):
                        if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                        if "600" in ctx_all: ctx_all += "dc"
                        if "650" in ctx_all: ctx_all += "ac"
                        
                    if "mfe" in (target_dir.lower() if target_dir else fn_norm) or "icnirp" in (target_dir.lower() if target_dir else fn_norm):
                        axis_match = re.search(r'([xyz])(plus|minus)(\d+)', fn_clean)
                        if axis_match:
                            a, sign, num = axis_match.groups()
                            if f"{a}{sign}{num}" in ctx_all: score += 500
                            else: score -= 500
                        else:
                            has_dut = "dut" in fn_clean or "시험품" in fn_clean or "_d_" in fn_raw.lower() or bool(re.search(r'^d\d', fn_clean)) or "안테나d" in fn_clean
                            has_harness = "har" in fn_clean or "하네스" in fn_clean or "_h_" in fn_raw.lower() or bool(re.search(r'^h\d', fn_clean)) or "안테나h" in fn_clean
                            ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                            ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all or "har" in ctx_all
                            
                            if has_dut or ctx_has_dut:
                                if has_dut and ctx_has_dut: score += 200
                                else: score -= 500
                            if has_harness or ctx_has_harness:
                                if has_harness and ctx_has_harness: score += 200
                                else: score -= 500
                                
                            if "mfe60" in (target_dir.lower() if target_dir else fn_norm):
                                if "시험셋업dut" in cap_norm:
                                    if "안테나d" in fn_clean or "_d_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험셋업harness" in cap_norm or "시험셋업har" in cap_norm:
                                    if "안테나h" in fn_clean or "_h_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험품셋업" in cap_norm:
                                    if "시험품" in fn_clean and "안테나" not in fn_clean:
                                        score += 20000
                                    else:
                                        score -= 20000
                            elif "icnirp" in (target_dir.lower() if target_dir else fn_norm):
                                if "시험셋업dut" in cap_norm:
                                    if "안테나" in fn_clean and "안테나h" not in fn_clean and "_h_" not in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                elif "시험셋업harness" in cap_norm or "시험셋업har" in cap_norm:
                                    if "안테나h" in fn_clean or "_h_" in fn_raw.lower():
                                        score += 20000
                                    else:
                                        score -= 20000
                                
                            for ax in ['x', 'y', 'z']:
                                if f"{ax}축" in fn_clean or f"dut{ax}" in fn_clean or f"har{ax}" in fn_clean or f"harness{ax}" in fn_clean or f"시험품{ax}" in fn_clean or f"하네스{ax}" in fn_clean:
                                    if f"{ax}축" in ctx_all or f"dut{ax}" in ctx_all or f"harness{ax}" in ctx_all or f"har{ax}" in ctx_all:
                                        score += 200
                                    else:
                                        score -= 500
                        
                    if "esdi" in (target_dir.lower() if target_dir else fn_norm):
                        if "contact" in ctx_all or "접촉" in ctx_all:
                            if "island" in fn_clean or "esdiisland" in fn_clean: score += 500
                        elif "island" in fn_clean or "esdiisland" in fn_clean:
                            score -= 500
                            
                    if "ces" in (target_dir.lower() if target_dir else fn_norm):
                        if "750" in fn_clean:
                            score += 200 if "750" in ctx_all else -500
                            if "750" not in ctx_all and ("setup" in fn_clean or "셋업" in fn_clean): score -= 1000
                        elif "50" in fn_clean:
                            score += 200 if "50" in ctx_all else 0
                            
                        for cl in ["allline", "powerline", "signalline"]:
                            if cl in fn_clean: score += 200 if cl in ctx_all else -500
                            
                        conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                        if conn_match:
                            port = conn_match.group(1) or conn_match.group(2)
                            if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                            else: score -= 500
                            
                        has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                        has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                        if has_no_gnd_fn or has_no_gnd_ctx:
                            if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                            else: score -= 500
                        
                    if "pt" in (target_dir.lower() if target_dir else fn_norm):
                        has_pt_freq_in_ctx = any(k in ctx_all for k in ["222", "2500", "5850", "6000", "망치", "메가", "기가", "무전"])
                        is_setup_or_dut_ctx = any(k in ctx_all for k in ["setup", "셋업", "dut", "시험품"])
                        
                        pt_mapping = [
                            (["222", "망치"], ["222", "망치"]),
                            (["2500", "메가"], ["2500", "메가", "mhz"]),
                            (["5850", "6000", "기가"], ["5850", "6000", "기가", "ghz"]),
                            (["무전"], ["무전"])
                        ]
                        for file_kws, ctx_kws in pt_mapping:
                            for f_kw in file_kws:
                                if f_kw in fn_clean:
                                    if any(c_kw in ctx_all for c_kw in ctx_kws):
                                        score += 200
                                    elif not has_pt_freq_in_ctx and is_setup_or_dut_ctx and f_kw in ["2500", "메가"]:
                                        score += 200
                                    else:
                                        score -= 500
                        
                    if "re" in (target_dir.lower() if target_dir else fn_norm):
                        parts = fn_raw.lower().split('_')
                        if "30" in parts: score += 200 if ("30" in ctx_all and "200" not in ctx_all) else -500
                        if "200" in parts: score += 200 if ("200" in ctx_all and "1000" not in ctx_all) else -500
                        if "1000" in parts: score += 200 if ("1000" in ctx_all and "5925" not in ctx_all and "6000" not in ctx_all) else -500
                        if "5925" in parts: score += 200 if "5925" in ctx_all else -500
                        if "6000" in parts: score += 200 if "6000" in ctx_all else -500
                        has_re_freq_in_ctx = any(k in ctx_all for k in ["30", "200", "1000", "5925", "6000", "mhz", "ghz"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        if "rod" in parts: score += 200 if "rod" in ctx_all else -500
                        if "bic" in parts:
                            if "biconical" in ctx_all or "bic" in ctx_all: score += 200
                            elif not has_re_freq_in_ctx and is_setup_ctx: score += 200
                            else: score -= 500
                        if "log" in parts: score += 200 if ("log" in ctx_all or "logperiodic" in ctx_all) else -500
                        if "horn" in parts: score += 200 if "horn" in ctx_all else -500
                        
                    if "ri" in (target_dir.lower() if target_dir else fn_norm) or "alse" in (target_dir.lower() if target_dir else fn_norm):
                        if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                        
                        has_dut = "dut" in fn_clean or "시험품" in fn_clean
                        has_harness = "harness" in fn_clean or "하네스" in fn_clean
                        ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                        ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all
                        
                        if has_dut or ctx_has_dut:
                            if has_dut and ctx_has_dut: score += 200
                            elif has_dut and ("setup" in ctx_all or "셋업" in ctx_all): pass
                            else: score -= 500
                        if has_harness or ctx_has_harness:
                            if has_harness and ctx_has_harness: score += 200
                            else: score -= 500
                            
                        fn_nums = re.findall(r'\d+', fn_raw)
                        freqs_to_check = [("20", "80"), ("80", "1000"), ("400", "1000"), ("80", "3100"), ("400", "3100"), ("3100", "6000")]
                        for f1, f2 in freqs_to_check:
                            if (f1 in fn_nums and f2 in fn_nums) or f"{f1}{f2}" in fn_clean:
                                score += 200 if (f1 in ctx_all and f2 in ctx_all) else -500
                                
                        # 단일 주파수 직접 매칭 추가
                        has_ri_freq_in_ctx = any(f in ctx_all for f in ["20", "80", "200", "400", "1000", "3100", "6000"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        for single_freq in ["80", "200", "1000", "3100", "6000"]:
                            if single_freq in fn_nums:
                                if single_freq in ctx_all:
                                    score += 100
                                elif single_freq == "80" and not has_ri_freq_in_ctx and is_setup_ctx and "h" in fn_clean:
                                    score += 2000
                                else:
                                    score -= 200
                        
                    for kw in ["ac", "dc", "plus", "minus", "lh", "rh"]:
                        if kw in fn_clean and kw in ctx_all: score += 200
                    for match in re.finditer(r'(connect|line|커넥터|라인)[a-z0-9]+|(mode|모드)[a-z0-9]+', fn_clean):
                        if match.group(0) in ctx_all: score += 200
                        
                    if "bci" in (target_dir.lower() if target_dir else fn_norm):
                        has_bci_freq_in_ctx = any(k in ctx_all for k in ["150", "450", "750"])
                        is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                        for bci_kw in ["cw", "am", "cal"]:
                            if bci_kw in fn_clean: score += 200 if bci_kw in ctx_all else -500
                        for bci_kw in ["150", "450", "750"]:
                            if bci_kw in fn_clean:
                                if bci_kw in ctx_all:
                                    score += 200
                                elif bci_kw == "150" and not has_bci_freq_in_ctx and is_setup_ctx:
                                    score += 200
                                else:
                                    score -= 500
                            
                        conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                        if conn_match:
                            port = conn_match.group(1) or conn_match.group(2)
                            if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                            else: score -= 500
                            
                        
                    has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                    has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                    if has_no_gnd_fn or has_no_gnd_ctx:
                        if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                        else: score -= 500
                        
                    is_monitoring_ctx = "모니터링" in ctx_all or "monitoring" in ctx_all
                    if "canmonitoring" in fn_clean or "can모니터링" in fn_clean or "can통신모니터링" in fn_clean:
                        score += 500 if is_monitoring_ctx else -1000
                    elif "linmonitoring" in fn_clean or "lin모니터링" in fn_clean or "lin통신모니터링" in fn_clean:
                        score += 500 if is_monitoring_ctx else -1000
                    elif "canin" in fn_clean or "can통신연결" in fn_clean:
                        score += 500 if ("can" in ctx_all and not is_monitoring_ctx) else -1000
                    elif "canout" in fn_clean:
                        score += 500 if ("can" in ctx_all and "out" in ctx_all) else -1000
                        
                    dir_keys = ["xplus", "xminus", "yplus", "yminus", "zplus", "zminus", "ambient"]
                    if any(dk in cap_norm for dk in dir_keys):
                      if any(dk in fn_norm for dk in dir_keys):
                        score += 100
                      elif "dut" in fn_norm or "시험품" in fn_norm:
                        score -= 50
                        
                    is_data_space = is_data_chapter or any(kw in ctx_all for kw in ["data", "데이터", "그래프", "graph", "결과", "result"])
                    is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업", "photo", "사진", "lisn", "연결"])
                    if not is_setup_space:
                      if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                        score -= 1000
                    if is_data_space and not is_setup_space:
                      if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                        continue
                      if "ces" in (target_dir.lower() if target_dir else fn_norm) and not any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]):
                        continue
                      if any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]): score += 500
                      if fn_norm and cap_norm and (fn_norm in cap_norm or cap_norm in fn_norm): score += 500
                      if "supplyline" in fn_norm: score += 200 if "supplyline" in ctx_all else -500
                      if "returnline" in fn_norm: score += 200 if "returnline" in ctx_all else -500
                      if "qpk" in fn_norm: score += 200 if "qpk" in ctx_all else -500
                      
                    if is_setup_space:
                        has_dut_explicit = "dut" in fn_norm or bool(re.search(r'(^|[^a-z])d([^a-z]|$)', fn_clean))
                        has_har_explicit = "har" in fn_norm or bool(re.search(r'(^|[^a-z])h([^a-z]|$)', fn_clean))
                        has_dut_generic = "시험품" in fn_norm and not has_dut_explicit
                        has_har_generic = "하네스" in fn_norm and not has_har_explicit
                        
                        ctx_has_dut_explicit = "dut" in ctx_all
                        ctx_has_dut_generic = "시험품" in ctx_all
                        ctx_has_har_explicit = "harness" in ctx_all or "har" in ctx_all
                        ctx_has_har_generic = "하네스" in ctx_all
                        
                        if ctx_has_dut_explicit:
                            if has_dut_explicit: score += 500
                            elif has_dut_generic: score += 50
                        elif ctx_has_dut_generic:
                            if has_dut_generic: score += 200
                            elif has_dut_explicit: score += 50
                            
                        if ctx_has_har_explicit:
                            if has_har_explicit: score += 500
                            elif has_har_generic: score += 50
                        elif ctx_has_har_generic:
                            if has_har_generic: score += 200
                            elif has_har_explicit: score += 50
                    # Explicit Setup & DUT matching
                    if is_setup_space and "시험셋업" in fn_clean and "시험품" not in fn_clean:
                        if "시험품" not in cap_norm and "dut" not in cap_norm:
                            score += 5000
                    if "시험품" in fn_clean:
                        if "시험품" in cap_norm or "dut" in cap_norm:
                            score += 5000
                            
                    # Explicit AC/DC matching
                    for p_kw in ["ac", "dc"]:
                        if p_kw in fn_clean:
                            if p_kw in ctx_all: score += 5000
                            else: score -= 5000
                        
                    if score > best_score:
                      best_score = score
                      best_match = fpath
                if best_match:
                  target_img_path = best_match

            # C. 키워드 매칭 (시료번호 + 시험항목 + 조건)
            if not target_img_path and current_sample:
              s_norm = norm(current_sample)
              sec_norm = norm(sec_header)
              cond_norm = norm(cond_header)

              best_match = None
              best_score = -1
              for fpath in search_files:
                if fpath in used_images: continue
                
                score = 0
                
                fn_raw = os.path.splitext(os.path.basename(fpath))[0]
                fn_norm = norm(fn_raw)
                fn_clean = norm(re.sub(r'^[a-zA-Z0-9]+_', '', fn_raw))
                
                is_match = False
                if s_norm in fn_norm or f"#{s_norm}" in os.path.basename(fpath):
                  if (sec_norm and sec_norm in fn_norm) or (cond_norm and cond_norm in fn_norm) or (fn_clean and fn_clean in sec_norm):
                    is_match = True
                  elif ("시험전" in sec_norm and "시험전" in fn_norm) or ("시험후" in sec_norm and "시험후" in fn_norm):
                    is_match = True
                    
                if not is_match:
                  parts = fn_raw.lower().split('_')
                  if "2080" in parts and "20" in cap_norm and "80" in cap_norm: is_match = True
                  for freq in ["30", "50", "150", "200", "222", "450", "750", "1000", "2500", "3100", "5850", "5925", "6000"]:
                    if freq in parts and freq in cap_norm: is_match = True
                  if "rod" in parts and "rod" in cap_norm: is_match = True
                  if "bic" in parts and ("biconical" in cap_norm or "bic" in cap_norm): is_match = True
                  if "log" in parts and ("log" in cap_norm or "logperiodic" in cap_norm): is_match = True
                  if "horn" in parts and "horn" in cap_norm: is_match = True
                  
                  if "supplyline" in fn_norm or "returnline" in fn_norm or "qpk" in fn_norm or "50" in fn_norm or "750" in fn_norm or "cal" in fn_norm or "cw" in fn_norm or "am" in fn_norm:
                    temp_ctx = sec_norm + cond_norm + cap_norm
                    if is_data_chapter or any(kw in temp_ctx for kw in ["data", "데이터", "그래프", "graph"]):
                      is_match = True
                
                if is_match:
                  score = len(fn_norm)
                  
                  ctx_all = sec_norm + cond_norm + cap_norm
                  
                  # C 루프에서도 셋업/데이터 공간 분리 방어 규칙 적용
                  is_setup_space = any(kw in ctx_all for kw in ["setup", "셋업", "photo", "사진", "lisn", "연결"])
                  if not is_setup_space:
                    if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                      score -= 1000
                  is_data_space = is_data_chapter or any(kw in ctx_all for kw in ["data", "데이터", "그래프", "graph", "결과", "result"])
                  if is_data_space and not is_setup_space:
                    if "ces" in (target_dir.lower() if target_dir else fn_norm) and not any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]):
                      score -= 5000
                  
                  for n in re.findall(r'\d+', fn_clean):
                      if n in ctx_all: score += 200
                      
                  if "mfi" in (target_dir.lower() if target_dir else fn_norm):
                      if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                      if "600" in ctx_all: ctx_all += "dc"
                      if "650" in ctx_all: ctx_all += "ac"
                      
                  if "mfe" in (target_dir.lower() if target_dir else fn_norm) or "icnirp" in (target_dir.lower() if target_dir else fn_norm):
                      axis_match = re.search(r'([xyz])(plus|minus)(\d+)', fn_clean)
                      if axis_match:
                          a, sign, num = axis_match.groups()
                          if f"{a}{sign}{num}" in ctx_all: score += 500
                          else: score -= 500
                      else:
                          has_dut = "dut" in fn_clean or "시험품" in fn_clean or "_d_" in fn_raw.lower() or bool(re.search(r'^d\d', fn_clean))
                          has_harness = "har" in fn_clean or "하네스" in fn_clean or "_h_" in fn_raw.lower() or bool(re.search(r'^h\d', fn_clean))
                          ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                          ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all or "har" in ctx_all
                          
                          if has_dut or ctx_has_dut:
                              if has_dut and ctx_has_dut: score += 200
                              else: score -= 500
                          if has_harness or ctx_has_harness:
                              if has_harness and ctx_has_harness: score += 200
                              else: score -= 500
                              
                          for ax in ['x', 'y', 'z']:
                              if f"{ax}축" in fn_clean or f"dut{ax}" in fn_clean or f"har{ax}" in fn_clean or f"harness{ax}" in fn_clean or f"시험품{ax}" in fn_clean or f"하네스{ax}" in fn_clean:
                                  if f"{ax}축" in ctx_all or f"dut{ax}" in ctx_all or f"harness{ax}" in ctx_all or f"har{ax}" in ctx_all:
                                      score += 200
                                  else:
                                      score -= 500
                      
                  if "esdi" in (target_dir.lower() if target_dir else fn_norm):
                      if "contact" in ctx_all or "접촉" in ctx_all:
                          if "island" in fn_clean or "esdiisland" in fn_clean: score += 500
                      elif "island" in fn_clean or "esdiisland" in fn_clean:
                          score -= 500
                          
                  if "ces" in (target_dir.lower() if target_dir else fn_norm):
                      if "750" in fn_clean:
                          score += 200 if "750" in ctx_all else -500
                          if "750" not in ctx_all and ("setup" in fn_clean or "셋업" in fn_clean): score -= 1000
                      elif "50" in fn_clean:
                          score += 200 if "50" in ctx_all else 0
                          
                      for cl in ["allline", "powerline", "signalline"]:
                          if cl in fn_clean: score += 200 if cl in ctx_all else -500
                          
                      conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                      if conn_match:
                          port = conn_match.group(1) or conn_match.group(2)
                          if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                          else: score -= 500
                          
                      has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                      has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                      if has_no_gnd_fn or has_no_gnd_ctx:
                          if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                          else: score -= 500
                      
                  if "pt" in (target_dir.lower() if target_dir else fn_norm):
                      has_pt_freq_in_ctx = any(k in ctx_all for k in ["222", "2500", "5850", "6000", "망치", "메가", "기가", "무전"])
                      is_setup_or_dut_ctx = any(k in ctx_all for k in ["setup", "셋업", "dut", "시험품"])
                      
                      pt_mapping = [
                          (["222", "망치"], ["222", "망치"]),
                          (["2500", "메가"], ["2500", "메가", "mhz"]),
                          (["5850", "6000", "기가"], ["5850", "6000", "기가", "ghz"]),
                          (["무전"], ["무전"])
                      ]
                      for file_kws, ctx_kws in pt_mapping:
                          for f_kw in file_kws:
                              if f_kw in fn_clean:
                                  if any(c_kw in ctx_all for c_kw in ctx_kws):
                                      score += 200
                                  elif not has_pt_freq_in_ctx and is_setup_or_dut_ctx and f_kw in ["2500", "메가"]:
                                      score += 200
                                  else:
                                      score -= 500
                      
                  if "re" in (target_dir.lower() if target_dir else fn_norm):
                      parts = fn_raw.lower().split('_')
                      if "30" in parts: score += 200 if ("30" in ctx_all and "200" not in ctx_all) else -500
                      if "200" in parts: score += 200 if ("200" in ctx_all and "1000" not in ctx_all) else -500
                      if "1000" in parts: score += 200 if ("1000" in ctx_all and "5925" not in ctx_all and "6000" not in ctx_all) else -500
                      if "5925" in parts: score += 200 if "5925" in ctx_all else -500
                      if "6000" in parts: score += 200 if "6000" in ctx_all else -500
                      has_re_freq_in_ctx = any(k in ctx_all for k in ["30", "200", "1000", "5925", "6000", "mhz", "ghz"])
                      is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                      if "rod" in parts: score += 200 if "rod" in ctx_all else -500
                      if "bic" in parts:
                          if "biconical" in ctx_all or "bic" in ctx_all: score += 200
                          elif not has_re_freq_in_ctx and is_setup_ctx: score += 200
                          else: score -= 500
                      if "log" in parts: score += 200 if ("log" in ctx_all or "logperiodic" in ctx_all) else -500
                      if "horn" in parts: score += 200 if "horn" in ctx_all else -500
                      
                  if "ri" in (target_dir.lower() if target_dir else fn_norm) or "alse" in (target_dir.lower() if target_dir else fn_norm):
                      if "cal" in fn_clean: score += 200 if ("cal" in ctx_all or "calibration" in ctx_all) else -500
                      
                      has_dut = "dut" in fn_clean or "시험품" in fn_clean
                      has_harness = "harness" in fn_clean or "하네스" in fn_clean
                      ctx_has_dut = "dut" in ctx_all or "시험품" in ctx_all
                      ctx_has_harness = "harness" in ctx_all or "하네스" in ctx_all
                      
                      if has_dut or ctx_has_dut:
                          if has_dut and ctx_has_dut: score += 200
                          elif has_dut and ("setup" in ctx_all or "셋업" in ctx_all): pass
                          else: score -= 500
                      if has_harness or ctx_has_harness:
                          if has_harness and ctx_has_harness: score += 200
                          else: score -= 500
                          
                      fn_nums = re.findall(r'\d+', fn_raw)
                      freqs_to_check = [("20", "80"), ("80", "1000"), ("400", "1000"), ("80", "3100"), ("400", "3100"), ("3100", "6000")]
                      for f1, f2 in freqs_to_check:
                          if (f1 in fn_nums and f2 in fn_nums) or f"{f1}{f2}" in fn_clean:
                              score += 200 if (f1 in ctx_all and f2 in ctx_all) else -500
                              
                      # 단일 주파수 직접 매칭 추가
                      has_ri_freq_in_ctx = any(f in ctx_all for f in ["20", "80", "200", "400", "1000", "3100", "6000"])
                      is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                      for single_freq in ["80", "200", "1000", "3100", "6000"]:
                          if single_freq in fn_nums:
                              if single_freq in ctx_all:
                                  score += 100
                              elif single_freq == "80" and not has_ri_freq_in_ctx and is_setup_ctx and "h" in fn_clean:
                                  score += 2000
                              else:
                                  score -= 200
                      
                  for kw in ["ac", "dc", "plus", "minus", "lh", "rh", "supplyline", "returnline", "qpk"]:
                      if kw in fn_clean and kw in ctx_all: score += 200
                  for match in re.finditer(r'(connect|line|커넥터|라인)[a-z0-9]+|(mode|모드)[a-z0-9]+', fn_clean):
                      if match.group(0) in ctx_all: score += 200
                      
                  if "bci" in (target_dir.lower() if target_dir else fn_norm):
                      has_bci_freq_in_ctx = any(k in ctx_all for k in ["150", "450", "750"])
                      is_setup_ctx = "setup" in ctx_all or "셋업" in ctx_all
                      for bci_kw in ["cw", "am", "cal"]:
                          if bci_kw in fn_clean: score += 200 if bci_kw in ctx_all else -500
                      for bci_kw in ["150", "450", "750"]:
                          if bci_kw in fn_clean:
                              if bci_kw in ctx_all:
                                  score += 200
                              elif bci_kw == "150" and not has_bci_freq_in_ctx and is_setup_ctx:
                                  score += 200
                              else:
                                  score -= 500
                          
                      conn_match = re.search(r'connect([a-z0-9]+)|([a-z0-9]+)커넥터', fn_clean)
                      if conn_match:
                          port = conn_match.group(1) or conn_match.group(2)
                          if f"connect{port}" in ctx_all or f"{port}커넥터" in ctx_all: score += 200
                          else: score -= 500
                          
                      
                  has_no_gnd_fn = "withoutgnd" in fn_clean or "gnd제외" in fn_clean or "gndx제외" in fn_clean
                  has_no_gnd_ctx = "withoutgnd" in ctx_all or "gnd제외" in ctx_all or "gndx제외" in ctx_all
                  if has_no_gnd_fn or has_no_gnd_ctx:
                      if has_no_gnd_fn and has_no_gnd_ctx: score += 200
                      else: score -= 500
                      
                  is_monitoring_ctx = "모니터링" in ctx_all or "monitoring" in ctx_all
                  if "canmonitoring" in fn_clean or "can모니터링" in fn_clean or "can통신모니터링" in fn_clean:
                      score += 500 if is_monitoring_ctx else -1000
                  elif "linmonitoring" in fn_clean or "lin모니터링" in fn_clean or "lin통신모니터링" in fn_clean:
                      score += 500 if is_monitoring_ctx else -1000
                  elif "canin" in fn_clean or "can통신연결" in fn_clean:
                      score += 500 if ("can" in ctx_all and not is_monitoring_ctx) else -1000
                  elif "canout" in fn_clean:
                      score += 500 if ("can" in ctx_all and "out" in ctx_all) else -1000
                      
                  dir_keys = ["xplus", "xminus", "yplus", "yminus", "zplus", "zminus", "ambient"]
                  if any(dk in sec_norm for dk in dir_keys) or any(dk in cond_norm for dk in dir_keys):
                    if any(dk in fn_norm for dk in dir_keys):
                      score += 100
                    elif "dut" in fn_norm or "시험품" in fn_norm:
                      score -= 50
                      
                  temp_ctx = sec_norm + cond_norm + cap_norm
                  is_data_space = is_data_chapter or any(kw in temp_ctx for kw in ["data", "데이터", "그래프", "graph", "결과", "result"])
                  is_setup_space = any(kw in temp_ctx for kw in ["setup", "셋업", "photo", "사진", "lisn"])
                  if not is_setup_space:
                    if "dut" in fn_norm or "시험품" in fn_norm or "setup" in fn_norm or "셋업" in fn_norm or "lisn" in fn_norm:
                      score -= 1000
                  if is_data_space and not is_setup_space:
                    if "ces" in (target_dir.lower() if target_dir else fn_norm) and not any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]):
                      continue
                    if any(kw in fn_norm for kw in ["data", "데이터", "그래프", "graph", "결과", "result"]): score += 500
                    if fn_norm and cap_norm and (fn_norm in cap_norm or cap_norm in fn_norm): score += 500
                  
                  if is_setup_space:
                      has_dut_explicit = "dut" in fn_norm or bool(re.search(r'(^|[^a-z])d([^a-z]|$)', fn_clean))
                      has_har_explicit = "har" in fn_norm or bool(re.search(r'(^|[^a-z])h([^a-z]|$)', fn_clean))
                      has_dut_generic = "시험품" in fn_norm and not has_dut_explicit
                      has_har_generic = "하네스" in fn_norm and not has_har_explicit
                      
                      ctx_has_dut_explicit = "dut" in temp_ctx
                      ctx_has_dut_generic = "시험품" in temp_ctx
                      ctx_has_har_explicit = "harness" in temp_ctx or "har" in temp_ctx
                      ctx_has_har_generic = "하네스" in temp_ctx
                      
                      if ctx_has_dut_explicit:
                          if has_dut_explicit: score += 500
                          else: score -= 500
                      elif ctx_has_dut_generic:
                          if has_dut_generic: score += 200
                          elif has_dut_explicit: score -= 500
                          
                      if ctx_has_har_explicit:
                          if has_har_explicit: score += 500
                          else: score -= 500
                      elif ctx_has_har_generic:
                          if has_har_generic: score += 200
                          elif has_har_explicit: score -= 500
                      # Explicit Setup & DUT matching
                      if "시험셋업" in fn_clean and "시험품" not in fn_clean:
                          if "시험품" not in cap_norm and "dut" not in cap_norm:
                              score += 5000
                      if "시험품" in fn_clean:
                          if "시험품" in cap_norm or "dut" in cap_norm:
                              score += 5000
                              
                      # Explicit AC/DC matching
                      for p_kw in ["ac", "dc"]:
                          if p_kw in fn_clean:
                              if p_kw in temp_ctx: score += 5000
                              else: score -= 5000
                      
                  if score > best_score:
                    best_score = score
                    best_match = fpath
                    
              if best_match:
                target_img_path = best_match

            # D. 순서 번호 매칭 (예: 01.png, 02.png...)
            if not target_img_path:
              seq_str1 = f"{current_sample}_{sample_slot_counter:02d}" if current_sample else ""
              seq_str2 = f"{current_sample}_{sample_slot_counter}" if current_sample else ""
              seq_str3 = f"{sample_slot_counter:02d}"
              seq_str4 = f"{sample_slot_counter}"

              for fpath in search_files:
                fn = os.path.splitext(os.path.basename(fpath))[0]
                if (seq_str1 and fn == seq_str1) or (seq_str2 and fn == seq_str2) or fn == seq_str3 or fn == seq_str4:
                  target_img_path = fpath
                  break

            # 이미지 발견 시 Word 셀에 용량 최적화 삽입
            if target_img_path and os.path.isfile(target_img_path):
              used_images.add(target_img_path)
              log(f"   [Word 삽입] Table {t_idx+1} 시료#{current_sample} Slot {sample_slot_counter} -> {os.path.basename(target_img_path)}")
              
              cell.paragraphs[0].clear()
              cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
              cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
              set_cell_margins(cell, top=0, start=0, bottom=0, end=0)

              cwidth = cell.width
              cheight = row.height
              if cheight is None:
                cheight = row.height_rule
                if row.height_rule is None:
                  cheight = 300000

              target_run = cell.paragraphs[0].add_run()
              
              if "제품사진" in target_img_path.replace(" ", "") or "시험품사진" in target_img_path.replace(" ", ""):
                img_w = Cm(14.0)
                img_h = Cm(9.5)
              elif "transientimmunity" in norm(sec_header) and "파형" in sec_header and "cti" in target_img_path.lower():
                img_w = Cm(13.0)
                img_h = Cm(9.75)
              else:
                img_w = cwidth - padding*2
                img_h = cheight - padding*2
                
              add_high_quality_picture(target_run, target_img_path, img_width=img_w, img_height=img_h)
              
      result_file = file_path.replace(".docx", "_스마트이미지삽입.docx")
      last_file_path = result_file
      doc.save(result_file)
      log(f"-- 저장 완료: {result_file}\n")
      progress(0.5 + 0.5 * (i + 1) / target_file_cnt)

  except PermissionError:
    log(f"!! 파일 권한 오류 (PermissionError) !!\n결과 워드 파일이 이미 Word에서 열려 있습니다. 파일을 닫고 다시 시도해주세요.", True)
    messagebox.showerror("저장 실패", "결과 파일이 MS Word에서 열려 있어 저장할 수 없습니다.\n\nWord 프로그램을 닫은 후 다시 실행해 주세요.")
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "파일이 열려 있어 저장에 실패했습니다.", duration=5, threaded=True)
    return
  except Exception as e:
    error_traceback = traceback.format_exc()
    log(f"!!오류 발생!!\n\n{error_traceback}", True)
    toast = win10toast.ToastNotifier()
    toast.show_toast("작업 실패", "오류 발생! 로그를 확인해주세요.", duration=5, threaded=True)
    return

  if UI.get("_checkbox", False):
    jobs_done(last_file_path)
  else:
    jobs_done()
#def end