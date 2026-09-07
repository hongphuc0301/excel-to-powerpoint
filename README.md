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

```powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller
.\.venv\Scripts\python.exe -m PyInstaller --clean --noconfirm packaging.spec
.\dist\ExcelToPowerPoint\ExcelToPowerPoint.exe
```

### macOS

```bash
.venv/bin/python -m pip install pyinstaller
.venv/bin/python -m PyInstaller --clean --noconfirm packaging.spec
./dist/ExcelToPowerPoint/ExcelToPowerPoint
```

Ban co the nen thu muc `dist/ExcelToPowerPoint` thanh ZIP de gui cho may khac cung he dieu hanh. May nguoi dung van can macOS/Windows phu hop va co the can cho phep mo ung dung lan dau.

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
