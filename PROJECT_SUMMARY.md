# Image Renamer 專案說明

## 專案目標

本專案是一個 Python 圖片批次更名與歸檔工具，主要功能為：
- 從 Excel 名冊讀取姓名與項次對照表
- 根據 Excel 名冊自動校正圖片檔名中的序號
- 將更新後的圖片歸檔到指定資料夾（支援自動創建按人名命名的子資料夾）
- 記錄無法匹配的圖片檔案

## 專案架構

```
Image_Renamer/
├── rename_images.py          # 主程式
├── requirements.txt          # 依賴套件清單
├── PROJECT_SUMMARY.md        # 本說明文件
└── .gitignore                # Git 忽略設定
```

## 核心功能特性

### 1. 智慧檔案選取介面
- **Excel 檔案選取**：支援 `.xlsx` 和 `.xls` 格式
- **動態分頁選擇**：若 Excel 含多個工作表，自動彈窗讓使用者選擇要讀取的分頁
- **歸檔模式選擇**：詢問是否為每個人建立獨立子資料夾
- **來源與目標位置**：分別指定圖片來源資料夾與歸檔目標位置

### 2. Excel 資料解析
- 自動清除欄位名稱前後空白
- 建立雙向對應表：姓名→序號、序號→姓名
- 支援編號格式化（例如 `1` → `01`，`1.0` → `01`）

### 3. 檔名智慧解析
- 自動檢測檔名中的舊序號與姓名
- 從 Excel 讀取最新序號並更新
- 保留檔名中的其他資訊（例如描述或版本碼）
- 支援多種檔名格式

### 4. 檔案處理流程
- **來源同步更新**：在原始資料夾內重新命名圖片檔案
- **自動建立資料夾**：根據選擇自動建立歸檔子資料夾
- **檔案複製**：將更新後的檔案複製到目標位置
- **錯誤處理**：失敗檔案詳細記錄與顯示

## 程式碼主要函數說明

### `ask_sheet_name(sheet_names)`
彈出下拉選單讓使用者從多個 Excel 分頁中選擇，若只有一個分頁則直接返回。

### `ask_create_subfolder()`
詢問使用者是否要為每個人建立 `序號_姓名` 格式的獨立子資料夾。

### `select_paths_and_sheet()`
主要的路徑與設定選取流程，涵蓋 Excel 檔案、工作表分頁、歸檔模式、來源與目標資料夾的選擇。

### `clean_no_str(raw_val)`
清理與格式化序號字串，將 `1` 或 `1.0` 轉換為 `01` 的兩位數格式。

### `load_excel_mapping(excel_file, target_sheet)`
讀取指定 Excel 工作表，建立 `姓名→序號` 和 `序號→姓名` 的雙向對應字典。

### `parse_filename(filename, name_to_no, no_to_name)`
解析檔名，自動偵測並提取其中的序號與姓名，返回最終的序號、姓名和剩餘部分。

### `main()`
程式主函數，協調所有功能模組的執行流程。

## 依賴套件

```
pandas>=2.0.0      # 用於讀取與處理 Excel 檔案
openpyxl>=3.1.0    # pandas 讀取 .xlsx 所需的後端
```

## 使用方式

### 安裝相依套件

```bash
pip install -r requirements.txt
```

### 執行程式

```bash
python rename_images.py
```

### 使用流程

1. **選擇 Excel 名冊檔案** → 若含多個分頁則進行分頁選擇
2. **設定歸檔模式** → 選擇是否為每個人建立獨立的子資料夾
3. **選擇來源圖片資料夾** → 指定原始圖片所在位置
4. **選擇目標歸檔位置** → 指定新檔案要複製到的地方
5. **程式自動執行** → 更新檔名、建立資料夾、複製歸檔
6. **查看處理結果** → 顯示成功與失敗的統計

## 程式碼完整內容

```python
import os
import sys
import shutil
import pandas as pd
from tkinter import Tk, filedialog, Label, Button, messagebox
from tkinter.ttk import Combobox

def ask_sheet_name(sheet_names):
    """
    💡 UIUX 優化：彈出一個微型視窗讓使用者下拉選取 Excel 分頁
    """
    if len(sheet_names) == 1:
        return sheet_names[0]

    selected_sheet = [None] 
    
    window = Tk()
    window.title("請選擇 Excel 工作表分頁")
    window.geometry("350x150")
    window.attributes('-topmost', True)
    window.resizable(False, False)

    window.update_idletasks()
    x = (window.winfo_screenwidth() // 2) - (window.winfo_width() // 2)
    y = (window.winfo_screenheight() // 2) - (window.winfo_height() // 2)
    window.geometry(f"+{x}+{y}")

    Label(window, text="偵測到多個分頁，請選擇要讀取哪一個：", font=("Arial", 10)).pack(pady=15)
    
    combo = Combobox(window, values=sheet_names, state="readonly", width=30)
    combo.current(0)
    combo.pack(pady=5)

    def on_confirm():
        selected_sheet[0] = combo.get()
        window.quit()
        window.destroy()

    def on_cancel():
        print("❌ 使用者取消了分頁選取，程式結束。")
        window.quit()
        window.destroy()
        sys.exit() 

    window.protocol("WM_DELETE_WINDOW", on_cancel)
    Button(window, text=" 確定 (OK) ", command=on_confirm, width=12, bg="#4CAF50", fg="white").pack(pady=15)
    
    window.mainloop()
    
    if selected_sheet[0] is None:
        sys.exit()
        
    return selected_sheet[0]

def ask_create_subfolder():
    """
    💡 UIUX 新增：詢問使用者是否要為每個人創建獨立的「序號_姓名」子資料夾
    """
    window = Tk()
    window.withdraw()  # 隱藏主視窗
    window.attributes('-topmost', True)
    
    # 使用 messagebox 彈出 
    result = messagebox.askyesnocancel(
        title="資料夾歸檔設定",
        message="請問是否要為每個人「創建獨立的子資料夾」？\n\n【是】➜ 建立「序號_姓名」資料夾，將檔案放入其中。\n【否】➜ 所有檔案直接混裝輸出在目標資料夾根目錄。"
    )
    
    window.destroy()
    
    if result is None:  # 使用者按了「取消」或右上角的 X
        print("❌ 使用者取消了歸檔設定，程式結束。")
        sys.exit()
        
    return result

def select_paths_and_sheet():
    """
    嚴謹的智慧選取流程，任何步驟按取消或 X 關閉皆會優雅中斷。
    """
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    # 1. 選擇 Excel
    print("請選擇『名冊 Excel 檔案』...")
    excel_path = filedialog.askopenfilename(
        parent=root,
        title="請選擇名冊 Excel 檔案",
        filetypes=[("Excel 檔案", "*.xlsx *.xls")]
    )
    if not excel_path:
        print("❌ 已取消選取 Excel 檔案，程式結束。")
        root.destroy()
        sys.exit()
    print(f"✅ 已選取 Excel: {excel_path}\n")

    # 2. 指定分頁 
    try:
        excel_obj = pd.ExcelFile(excel_path)
        sheet_names = excel_obj.sheet_names
        target_sheet = ask_sheet_name(sheet_names)
        print(f"📊 系統決定讀取工作表分頁: 〖 {target_sheet} 〗\n")
    except SystemExit:
        root.destroy()
        sys.exit()
    except Exception as e:
        print(f"❌ 無法讀取 Excel 結構或分頁。錯誤: {e}")
        input("\n按任意鍵結束...")
        root.destroy()
        sys.exit()

    # 3. 詢問是否創建子資料夾
    create_subfolder = ask_create_subfolder()
    mode_str = "【建立獨立子資料夾】" if create_subfolder else "【直接平鋪於目標目錄，不建資料夾】"
    print(f"📂 歸檔模式設定: {mode_str}\n")

    # 4. 選擇原始圖片資料夾
    print("請選擇『來源圖片資料夾』...")
    src_folder_path = filedialog.askdirectory(
        parent=root,
        title="請選擇來源圖片資料夾 (放原始圖片的地方)"
    )
    if not src_folder_path:
        print("❌ 已取消選取來源圖片資料夾，程式結束。")
        root.destroy()
        sys.exit()
    print(f"✅ 已選取來源資料夾: {src_folder_path}\n")

    # 5. 選擇創建新資料夾的目標位置
    print("請選擇『創建資料夾的目標位置』...")
    dst_folder_path = filedialog.askdirectory(
        parent=root,
        title="請選擇新資料夾要創建在哪裡 (儲存分類檔案的地方)"
    )
    if not dst_folder_path:
        print("❌ 已取消選取目標位置，程式結束。")
        root.destroy()
        sys.exit()
    print(f"✅ 已選取目標位置: {dst_folder_path}\n")
    
    root.destroy()
    return excel_path, target_sheet, create_subfolder, src_folder_path, dst_folder_path

def clean_no_str(raw_val):
    if pd.isna(raw_val):
        return ""
    val_str = str(raw_val).strip()
    if '.' in val_str:
        val_str = val_str.split('.')[0].strip()
    if val_str.isdigit():
        return f"{int(val_str):02d}"
    return val_str

def load_excel_mapping(excel_file, target_sheet):
    try:
        df = pd.read_excel(excel_file, sheet_name=target_sheet)
        df.columns = df.columns.astype(str).str.strip()
        
        print("="*50)
        print(" 🔍 目前分頁讀取到的 Excel 欄位名稱如下：")
        print(f"    {df.columns.tolist()}")
        print("="*50 + "\n")
    except Exception as e:
        print(f"❌ 無法讀取 Excel 檔案內容。錯誤: {e}")
        input("\n按任意鍵結束...")
        sys.exit()

    name_to_no = {}
    no_to_name = {}
    
    for index, row in df.iterrows():
        if pd.isna(row.get("項次")) or pd.isna(row.get("姓名")):
            continue
            
        name = str(row["姓名"]).strip()
        no_str = clean_no_str(row["項次"])
        if not no_str:
            continue

        name_to_no[name] = no_str
        no_to_name[no_str] = name

    return name_to_no, no_to_name

def parse_filename(filename, name_to_no, no_to_name):
    base, ext = os.path.splitext(filename)
    parts = [p.strip() for p in base.split("_") if p.strip()]
    if not parts:
        return None, None, ""

    detected_no = None
    detected_name = None
    consumed_indices = set()

    for i, part in enumerate(parts):
        if part in name_to_no:
            detected_name = part
            consumed_indices.add(i)
            break

    for i, part in enumerate(parts):
        if i in consumed_indices:
            continue
        cleaned_part = clean_no_str(part)
        if cleaned_part in no_to_name:
            detected_no = cleaned_part
            consumed_indices.add(i)
            break

    final_no = None
    final_name = None

    if detected_name:
        final_name = detected_name
        final_no = name_to_no[detected_name]
    elif detected_no:
        final_no = detected_no
        final_name = no_to_name[detected_no]

    remaining_parts = [part for i, part in enumerate(parts) if i not in consumed_indices]
    remaining_str = "_".join(remaining_parts)

    return final_no, final_name, remaining_str

def main():
    # 這裡多接收一個 create_subfolder 布林值參數
    excel_file, target_sheet, create_subfolder, image_folder, output_root_folder = select_paths_and_sheet()
    
    name_to_no, no_to_name = load_excel_mapping(excel_file, target_sheet)

    archive_tasks = []
    ignored_files = []

    for filename in os.listdir(image_folder):
        old_path = os.path.join(image_folder, filename)
        if not os.path.isfile(old_path):
            continue

        base, ext = os.path.splitext(filename)
        final_no, final_name, remaining_str = parse_filename(filename, name_to_no, no_to_name)

        if final_no and final_name:
            if remaining_str:
                final_filename = f"{final_no}_{final_name}_{remaining_str}{ext}"
            else:
                final_filename = f"{final_no}_{final_name}{ext}"
                
            # 💡 關鍵 SRP 優化：根據使用者的選擇決定目標目錄
            if create_subfolder:
                sub_folder_name = f"{final_no}_{final_name}"
                target_dir_path = os.path.join(output_root_folder, sub_folder_name)
            else:
                target_dir_path = output_root_folder
                
            src_new_path = os.path.join(image_folder, final_filename)
            final_dst_path = os.path.join(target_dir_path, final_filename)
            
            archive_tasks.append((old_path, src_new_path, target_dir_path, final_dst_path, final_filename))
        else:
            ignored_files.append(filename)

    # 執行檔案操作
    print("="*50)
    if not archive_tasks:
        print(" ❌ 沒有偵測到可成功對應名冊的圖片檔案。")
    else:
        print(f" 🚀 預計處理 {len(archive_tasks)} 個檔案（舊序號自動校正、同步修改來源與複製歸檔）：")
        print("-" * 50)
        
        success_count = 0
        for old_path, src_new_path, target_dir, final_dst_path, final_name in archive_tasks:
            try:
                # 重新命名來源端檔案（若有需要）
                if old_path != src_new_path:
                    if os.path.exists(src_new_path):
                        os.remove(src_new_path)
                    os.rename(old_path, src_new_path)
                
                # 確保目標資料夾存在（不管是根目錄還是子資料夾）
                os.makedirs(target_dir, exist_ok=True)
                shutil.copy2(src_new_path, final_dst_path)
                
                # UIUX 輸出微調，讓日誌更易讀
                dest_log = os.path.basename(target_dir) if create_subfolder else "目標根目錄"
                print(f"✅ [成功] 來源已更新 ➜ 📁 歸檔至 【{dest_log}】 📄 {final_name}")
                success_count += 1
            except Exception as e:
                print(f"❌ [失敗] 檔案 {os.path.basename(old_path)} 處理失敗。原因: {e}")

        print("-" * 50)
        print(f"🎉 任務完成！成功更新並分類了 {success_count} 個檔案。")

    if ignored_files:
        print("\n⚠️  注意：以下檔案在 Excel 中找不到任何對應的序號或姓名，未做任何修改與歸檔：")
        for f in ignored_files:
            print(f"  - {f}")
    print("="*50)

    input("\n處理完成！請按 Enter 鍵關閉視窗...")

if __name__ == '__main__':
    main()
```

## 設計亮點

1. **優雅的錯誤處理**：任何步驟取消都能優雅中斷程式
2. **雙向對應**：支援從姓名或序號兩種方式識別檔案對象
3. **靈活的歸檔模式**：使用者可自選是否建立子資料夾
4. **智慧檔名解析**：自動剝離舊序號，識別姓名和剩餘描述
5. **即時視覺回饋**：使用 Emoji 與彩色提示增強使用者體驗

## 未來改進方向

- [ ] 支援檔名模糊搜尋或編輯距離匹配
- [ ] 增加 Dry-Run 模式預覽結果
- [ ] 支援批量匯入與批次配置
- [ ] 提供圖形化界面（GUI）以取代命令列提示
- [ ] 匯出詳細的處理日誌報告
