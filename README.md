# Excel/Google Sheets -> PowerPoint Generator (Python)

Tool web bang Python giup tu dong tao file .pptx tu du lieu Excel hoac Google Sheets.

### Windows PowerShell

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe launcher.py
```

Neu da tao san moi truong ao `.venv`, chay truc tiep:

```powershell
.\.venv\Scripts\python.exe -m streamlit run src\app.py
```

### macOS

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python launcher.py
```

Neu da tao san moi truong ao `.venv`, chay truc tiep:

```bash
.venv/bin/python -m streamlit run src/app.py
```

Launcher se tu mo trinh duyet tai dia chi localhost. Neu khong tu mo, truy cap dia chi hien trong terminal.

## Dong goi thanh app desktop

Can build tren dung he dieu hanh muc tieu: Windows build ra `.exe`, macOS build ra executable/macOS app. PyInstaller khong cross-compile giua Windows va macOS.

### Windows

PyInstaller phải được chạy trên Windows để tạo `.exe`. Tạo hai artifact riêng:

```powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller

$env:EXCELTOPP_BUILD = "onedir"
.\.venv\Scripts\python.exe -m PyInstaller --clean --noconfirm packaging.spec
.\dist\ExcelToPowerPoint\ExcelToPowerPoint.exe

$env:EXCELTOPP_BUILD = "onefile"
.\.venv\Scripts\python.exe -m PyInstaller --clean --noconfirm packaging.spec
.\dist\ExcelToPowerPointOneFile.exe
```

Bản `onedir` là thư mục portable cần gửi nguyên thư mục `dist/ExcelToPowerPoint`. Bản `onefile` là một file `.exe` duy nhất. Cả hai đều đã chứa Python, Streamlit và dependency runtime nên máy người dùng không cần cài Python.

### macOS

```bash
.venv/bin/python -m pip install pyinstaller
EXCELTOPP_BUILD=onedir .venv/bin/python -m PyInstaller --clean --noconfirm packaging.spec
./dist/ExcelToPowerPoint/ExcelToPowerPoint
```

Bản macOS cần được build trên macOS tương ứng; PyInstaller không cross-compile giữa Windows và macOS.

Template import được lưu ngoài bundle. Mặc định app dùng thư mục `data/templates` cạnh executable nếu có quyền ghi, sau đó fallback sang `%LOCALAPPDATA%/ExcelToPowerPoint/templates` trên Windows. Có thể đặt thư mục khác bằng biến môi trường `EXCELTOPP_DATA_DIR`. Google Sheets cần URL public và kết nối HTTPS.

## Cai dat va chay ung dung

Thuc hien cac lenh sau trong thu muc `excelToPP`:

```bash
python3 -m pip install -r requirements.txt
python3 -m streamlit run src/app.py
```

Mac dinh app chay tai http://localhost:8501.

## Cau truc

- `launcher.py`: khoi dong Streamlit va mo trinh duyet
- `packaging.spec`: cau hinh PyInstaller cho Windows/macOS
- `src/app.py`: UI Streamlit
- `src/data_loader.py`: Doc du lieu tu Excel/Google Sheets
- `src/generator.py`: Sinh file PowerPoint
- `src/cli.py`: Chay bang command line

## Kiem tra nhanh

```bash
python3 -m unittest discover -s tests
python3 -m py_compile src/*.py launcher.py
```
