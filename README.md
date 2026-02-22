# Tien xu li Data - AI Knowledge Hub

Pipeline 5 buoc de tien xu li tai lieu cho he thong RAG.

## Pipeline Overview

```
Input Documents (DOCX, PPTX, PDF, XLSX)
    |
    v
+---------------------------------------------+
| Step 1: Convert -> Hierarchical DOCX         |
|   * DOCX: Gemini AI convert bang -> bullet   |
|     list, giu anh dung vi tri per row        |
|   * PPTX: Extract slides -> DOCX (giu anh,  |
|     sort theo vi tri top-bottom, left-right) |
|   * PDF: pdf2docx -> fix spacing -> Gemini   |
|   * XLSX: Gemini convert sheets + extract    |
|     anh theo vi tri anchor                   |
|   Output: output/step1_hierarchical_docx/    |
+---------------------------------------------+
    |
    v
+---------------------------------------------+
| Step 2: DOCX -> Markdown + Images            |
|   * Docling convert DOCX -> Markdown         |
|   * Extract anh tu DOCX + tao HTTPS URL      |
|   * Anh dung thu tu xuat hien trong file     |
|   * XLSX -> Markdown (rieng)                 |
|   Output: output/step2_markdown/             |
+---------------------------------------------+
    |
    v
+---------------------------------------------+
| Step 3: Clean & Fix Markdown                 |
|   * Deduplicate merged table cells           |
|   * Fix dong qua dai                         |
|   Output: output/step3_cleaned/              |
+---------------------------------------------+
    |
    v
+---------------------------------------------+
| Step 4: Chunk cho RAG                        |
|   * Token-based chunking (tiktoken/fallback) |
|   * Section-aware (header hierarchy context) |
|   * Bao ve image links khong bi cat          |
|   * Sentence-aware splitting                 |
|   * Overlap giua chunks                      |
|   Output: output/step4_chunks/               |
+---------------------------------------------+
    |
    v
+---------------------------------------------+
| Step 5: Tao Summary per Project              |
|   * Gemini AI tom tat 2-3 cau               |
|   * Phan loai nganh nghe                     |
|   Output: output/step5_summaries/            |
+---------------------------------------------+
```

## Quick Start

```bash
# Install dependencies
pip install -r requirements.txt

# Copy va chinh .env
cp .env.example .env
# Sua GEMINI_API_KEY va INPUT_FOLDER

# Chay tat ca steps
python run_pipeline.py --input /path/to/data --all

# Chi chay 1 step
python run_pipeline.py --input /path/to/data --step 1

# Chay range steps
python run_pipeline.py --input /path/to/data --step 1-3

# Filter theo folder number range
python run_pipeline.py --input /path/to/data --all --folder-range 340-1110

# Preview (khong xu li)
python run_pipeline.py --input /path/to/data --all --dry-run
```

## Chay tung step rieng le

```bash
# Step 1: Convert -> Hierarchical DOCX
python -m step1_to_hierarchical.batch /path/to/input --output ./output/step1_hierarchical_docx
python -m step1_to_hierarchical.batch /path/to/input --file-types docx,pptx --folder-range 340-1110

# Step 2: DOCX -> Markdown
python -m step2_to_markdown.batch ./output/step1_hierarchical_docx --output ./output/step2_markdown

# Step 3: Clean Markdown
python -m step3_clean.batch ./output/step2_markdown --output ./output/step3_cleaned

# Step 4: Chunk
python -m step4_chunk.batch ./output/step3_cleaned --output ./output/step4_chunks --chunk-size 2000

# Step 5: Summarize
python -m step5_summarize.batch ./output/step4_chunks --output ./output/step5_summaries
```

## Cau truc thu muc

```
Tien xu li data/
|-- run_pipeline.py                 # Orchestrator chay tat ca steps
|-- requirements.txt
|-- .env / .env.example
|
|-- step1_to_hierarchical/          # Convert documents -> Hierarchical DOCX
|   |-- docx_converter.py           # DOCX tables -> hierarchical (Gemini)
|   |                                 Giu anh dung vi tri per row
|   |-- pptx_converter.py           # PPTX -> DOCX (giu anh, sort by position)
|   |-- pdf_converter.py            # PDF -> DOCX (pdf2docx + fix spacing + Gemini)
|   |-- xlsx_converter.py           # XLSX -> DOCX (Gemini + extract anh theo anchor)
|   +-- batch.py                    # Unified batch runner
|
|-- step2_to_markdown/              # DOCX -> Markdown + Images
|   |-- docx_to_md.py              # DOCX -> MD (Docling + image extraction)
|   |                                Thu tu image links dung theo document
|   |-- xlsx_to_md.py              # XLSX -> MD
|   +-- batch.py                    # Batch runner (chi xu ly DOCX va XLSX)
|
|-- step3_clean/                    # Clean & Fix markdown
|   |-- clean_tables.py            # Deduplicate merged cells
|   |-- fix_long_lines.py          # Fix dong qua dai
|   |-- fix_dangerous_files.py     # Handle files dac biet (anh trong bang)
|   +-- batch.py
|
|-- step4_chunk/                    # Chunk markdown cho RAG
|   |-- chunker.py                 # MarkdownChunker class
|   |                                Token-based, sentence-aware, image-safe
|   |                                Extracted from document_service.py
|   +-- batch.py
|
|-- step5_summarize/                # Generate project summaries
|   |-- summarizer.py              # ProjectSummarizer class (Gemini)
|   +-- batch.py
|
|-- utils/                          # Shared utilities
|   |-- https_server.py            # HTTPS server serve anh
|   +-- ocr_service.py             # LightOnOCR service
|
+-- output/                         # Output theo tung step
    |-- step1_hierarchical_docx/
    |-- step2_markdown/
    |   +-- images/
    |-- step3_cleaned/
    |-- step4_chunks/               # JSON files per document
    +-- step5_summaries/            # JSON summaries per project
```

## Cac fix quan trong da ap dung

### 1. Anh trong bang giu dung vi tri (Step 1)
`step1_to_hierarchical/docx_converter.py`:
- `extract_images_per_row()`: Track anh thuoc row nao
- Anh duoc chen ngay sau bullet text cua row tuong ung (khong don xuong cuoi)

### 2. PPTX giu anh dung thu tu (Step 1)
`step1_to_hierarchical/pptx_converter.py`:
- Sort shapes theo position (top -> bottom, left -> right)
- `doc.add_picture()` theo dung thu tu visual

### 3. XLSX extract anh theo vi tri (Step 1)
`step1_to_hierarchical/xlsx_converter.py`:
- `extract_sheet_images()`: Extract anh tu `sheet._images`
- Sort theo anchor position (row, col)
- Chen anh vao DOCX sau dung dong text tuong ung

### 4. Thu tu image links dung (Step 2)
`step2_to_markdown/docx_to_md.py`:
- Extract anh theo dung thu tu xuat hien trong document
- Replace placeholder theo thu tu sequential

### 5. Chunking giong backend (Step 4)
`step4_chunk/chunker.py` — extracted tu `backend/app/services/document_service.py`:
- `_simple_chunk_text()` -> `simple_chunk()`: Character-based voi image link protection
- `_adjust_chunk_boundary_for_images()` -> `_adjust_boundary_for_images()`: Khong cat giua `![...](...)`
- `chunk_text_with_context()` -> `chunk_with_context()`: Section-aware voi header hierarchy
- `_extract_sections()`: Parse markdown headers thanh hierarchy
- `_chunk_section()`: Token-based splitting, sentence-aware cho paragraphs qua dai
- `_get_overlap_text()`: Overlap giua chunks

### 6. Gemini safety fallback (Step 1, Step 5)
- Khi Gemini block `PROHIBITED_CONTENT`, tu retry voi prompt don gian hon
- Safety settings `BLOCK_NONE` cho tat ca harm categories

## Environment Variables

| Variable | Default | Mo ta |
|----------|---------|-------|
| `GEMINI_API_KEY` | (required) | API key cho Gemini |
| `INPUT_FOLDER` | - | Thu muc chua data goc |
| `LOCAL_SERVER_URL` | `https://localhost:8443` | Base URL cho image links |
| `LOCAL_IMAGE_PATH` | `images` | Path prefix cho images |
