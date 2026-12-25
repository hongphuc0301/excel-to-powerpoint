# Excel/Google Sheets -> PowerPoint Generator (Python)

Tool web bang Python giup tu dong tao file .pptx tu du lieu Excel hoac Google Sheets.

## Lien ket nhanh

- **Web su dung truc tiep (Render)**: https://excel-to-powerpoint-studio.onrender.com
- **Kho ma nguon GitHub (`main`)**: https://github.com/hongphuc0301/excel-to-powerpoint
- **Trang theo doi build/deploy (Render Dashboard)**: https://dashboard.render.com/web/srv-dcn3da4ipgvc73b694hg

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
- `src/api.py`: Backend REST API bang FastAPI (tu dong phuc vu SPA `frontend/dist`)
- `src/app.py`: UI Streamlit
- `src/data_loader.py`: Doc du lieu tu Excel (`.xlsx`), CSV va Google Sheets
- `src/generator.py`: Sinh file PowerPoint, hieu ung trinh chieu va render anh xem truoc
- `src/template_library.py`: Thu vien 10 mau PPTX co san (giang day tieng Anh/Nhat co hieu ung & tong hop)
- `src/presets.py`: Luu va nap cau hinh anh xa JSON dung chung cho Web UI & CLI
- `src/cli.py`: Chay bang command line (ho tro `--preset`, `--all-sheets`, `--google-sheet`)
- `frontend/`: Giao dien web React + TypeScript + Vite (keo tha truc tiep len slide, thu vien mau co anh, xem truoc toan man hinh)

## Kiem tra nhanh

```bash
python3 -m unittest discover -s tests
python3 -m py_compile src/*.py launcher.py
```

## Giao dien FastAPI + React (v2)

Chay ban production (FastAPI phuc vu ca API `/api/*`, Swagger `/docs` va giao dien React da build tai `http://127.0.0.1:8000`):

```powershell
# Build frontend mot lan (hoac sau khi sua frontend/)
cd frontend
npm install
npm run build
cd ..

# Khoi dong server
.\.venv\Scripts\python.exe -m uvicorn src.api:app --host 127.0.0.1 --port 8000
```

Hoac chay che do phat trien (hot-reload):
- Terminal 1 (Backend): `.\.venv\Scripts\python.exe -m uvicorn src.api:app --reload --port 8000`
- Terminal 2 (Frontend): `cd frontend; npm run dev` (truy cap `http://localhost:5173`)

## Trien khai len web (co link dung truc tiep)

Du an da co san `Dockerfile` (multi-stage build React + FastAPI + font tieng Viet/Nhat) va `render.yaml`:

[![Deploy to Render](https://render.com/images/deploy-to-render-button.svg)](https://render.com/deploy?repo=https://github.com/hongphuc0301/excel-to-powerpoint)

- **Render.com (khuyen dung — chay ban FastAPI + React day du)**: Nhan nut **Deploy to Render** o tren hoac vao Render -> **New +** -> **Blueprint** -> chon repo `hongphuc0301/excel-to-powerpoint`.
- **Streamlit Community Cloud (ban giao dien Streamlit)**: Ket noi repo va chon Main file path la `src/app.py`.
- **Docker tu host**:
  ```bash
  docker build -t exceltopp .
  docker run -p 8000:8000 exceltopp
  ```
