# 📄 SheetCraft PDF

**SheetCraft PDF** is a fast, lightweight PDF imposition, smart auto-crop, and multi-document merge studio available as both a **responsive Web Application** (powered by Streamlit) and a **Native Desktop GUI** (powered by Tkinter/ttk).

---

## ✨ Key Features

* **N-Up Sheet Imposition:** Arrange multiple source pages onto single sheets using custom grids (`2×1`, `1×2`, `2×2`, `3×2`, up to `12×12`) across standard paper sizes (`A4`, `A3`, `A5`, `Letter`, `Legal`, `Tabloid`, or `Match Source`).
* **Smart Auto-Orientation:** Automatically chooses Portrait or Landscape orientation to maximize page fill.
* **Smart Whitespace Auto-Crop:** Detects true content bounds (text, images, vector paths) while ignoring full-page white background fills, with adjustable border padding and manual point insets (`Top`, `Bottom`, `Left`, `Right`).
* **Printer-Safe Numbering & Cut Lines:** Stamps crisp `7pt` sheet or source page numbers with a `16pt` hardware dead-zone clearance and isolated overlay stream so mobile/vendor print drivers (Canon PRINT, AirPrint, HP, Brother) never clip them.
* **Flexible Page Filtering:** Filter pages using intuitive expressions like `1-10, 14, 20-`, `odd`, or `even`.
* **Multi-PDF Merge & Bookmarks:** Combine multiple PDFs, reorder files, apply per-file page ranges, and auto-generate Table of Contents (TOC) bookmarks.
* **Zero-Reload Continuous Scroll Preview:** Smooth sliding-window previewer (`±2` pages in memory) with aspect-matched framing, zoom/pan, and instant switching between **Output Sheet** and **Source Page** views.
* **Batch Folder Processing (Desktop):** Apply your N-Up layout across an entire folder of PDFs in one click.

---

## 🚀 Quick Start (Run Locally)

### 1. Install Dependencies
```bash
pip install streamlit pymupdf pillow
```

### 2. Run the Web App (Desktop & Mobile Browser)
```bash
streamlit run sheetcraft_pdf.py
```

### 3. Run the Native Desktop GUI
```bash
python sheetcraft_pdf.py
```

### 4. Run Built-in Self-Tests
```bash
python sheetcraft_pdf.py --test
```

---

## 🌐 Cloud Deployment & Android Installation

1. Push `sheetcraft_pdf.py` and a `requirements.txt` containing:
   ```text
   streamlit
   pymupdf
   pillow
   ```
2. Deploy for free on [Streamlit Community Cloud](https://share.streamlit.io) by pointing to `sheetcraft_pdf.py`.
3. Open your live app URL in **Chrome on Android**, tap **`⋮` → Add to Home screen → Install** to use **SheetCraft PDF** like a native mobile app.

---

## 🛠️ Tech Stack

* **PDF Engine:** [PyMuPDF (`fitz`)](https://pymupdf.readthedocs.io/)
* **Web Interface:** [Streamlit](https://streamlit.io/) + Custom Vanilla JS Virtualized Scroll Viewer
* **Desktop Interface:** Python `tkinter` / `ttk` with Per-Monitor High-DPI awareness
* **Image Processing:** [Pillow (`PIL`)](https://python-pillow.org/)