# Excel/Google Sheets -> PowerPoint Generator (Python)

Tool web bang Python giup tu dong tao file .pptx tu du lieu Excel hoac Google Sheets.

## Tinh nang

- Nhap du lieu tu:
  - File Excel (.xlsx, .xls)
  - Google Sheets (qua URL hoac Sheet ID, public/published)
- Mapping linh hoat:
  - Chon cot tieu de slide
  - Chon cac cot noi dung bullet
- Xuat PowerPoint .pptx voi moi dong du lieu la mot slide.
- Giao dien web than thien bang Streamlit.
- Pro mode:
  - Theme preset: Ocean, Forest, Sunset
  - Layout mode: auto, bullets, two_columns, quote
  - Background style: solid, soft_shapes, diagonal_band
  - Template mode: chon thu vien template co san, import template suu tam, upload file PPTX mau
  - Template preview: xem danh sach slide + thumbnail de chon cover/body khong can doan index
  - Co the download template de xem thu truoc khi dung
  - Batch export: 1 file ZIP, moi sheet Excel la 1 file .pptx

## Cai dat

```bash
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
```

## Chay ung dung

```bash
python3 -m streamlit run src/app.py
```

Mac dinh app chay tai http://localhost:8501.

## Cach dung nhanh

1. Chon nguon du lieu: Excel hoac Google Sheets.
2. Tai file Excel hoac dan URL Google Sheets.
3. Xem preview du lieu.
4. Chon cot title va cac cot content.
5. Chon Theme, Layout mode va Background neu can.
6. Nhan Generate .pptx roi tai file ve.

## Pro Workflow

1. Chon Theme, Layout mode va Background trong Pro Settings.
2. Chon template co san, import template vao thu vien, hoac upload file vao Template PPTX neu muon dung mau rieng.
3. Chinh Cover layout index va Body layout index neu can.
4. Neu file Excel co nhieu sheet, dung nut Generate ZIP from all sheets.
5. App tu auto map cot cho tung sheet va dong goi thanh 1 file .zip.

## Google Sheets luu y

- Cach don gian nhat la dung sheet public hoac Publish to web de app co the doc du lieu CSV.
- App ho tro URL dang thong dung nhu:
  - https://docs.google.com/spreadsheets/d/<SHEET_ID>/edit#gid=0
  - Hoac dan truc tiep SHEET_ID.

## Cau truc

- src/app.py: UI Streamlit
- src/data_loader.py: Doc du lieu tu Excel/Google Sheets
- src/generator.py: Sinh file PowerPoint
- src/cli.py: Chay bang command line (tuy chon)

## CLI (tuy chon)

```bash
python src/cli.py --excel "samples/input.xlsx" --output "output.pptx"
```

CLI pro:

```bash
python src/cli.py --excel "samples/input.xlsx" --output "output.pptx" --theme Ocean --layout-mode auto --background-style soft_shapes --max-slides 100
```

CLI voi template:

```bash
python src/cli.py --excel "samples/input.xlsx" --output "output_like_template.pptx" --template "samples/template.pptx" --template-cover-layout-index 0 --template-body-layout-index 1
```

Batch CLI (all sheets -> zip):

```bash
python3 src/cli.py --excel "samples/input.xlsx" --output "batch_output.zip" --all-sheets --theme Forest --layout-mode two_columns --background-style diagonal_band
```

## Kiem tra nhanh

```bash
python3 -m unittest discover -s tests
python3 -m py_compile src/*.py
```
