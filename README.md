# PDF to Excel OCR Extractor

This document provides extremely detailed technical documentation about the codebase, how it is structured, how to modify it, and how the build process works.

## Codebase Architecture

The project consists of three main components:
1. **`app.py`**: The frontend User Interface.
2. **`OCR_script.py`**: The backend logic for PDF processing and OCR.
3. **`build_exe.bat`**: The PyInstaller build script for creating the portable `.exe`.

### 1. The Frontend (`app.py`)

This file is responsible for the entire graphical user interface, built using `customtkinter` to achieve a modern, dark-mode look.

**Key responsibilities of `app.py`:**
- **UI Elements:** Draws the Splash Screen, Main Window, Buttons, File selector, and the live log terminal.
- **Portability Hack:** At the very top, `app.py` checks if it's running as a packaged executable (`hasattr(sys, '_MEIPASS')`). If it is, it sets the `PADDLE_PDX_CACHE_HOME` environment variable to `sys._MEIPASS`. This is critical: it forces the PaddleOCR engine to read its 500MB AI models directly from the temporary RAM folder PyInstaller creates, instead of downloading them from the internet or extracting them to the user's hard drive. This makes the `.exe` 100% offline and portable.
- **Threading:** When you click "Start Extraction", it launches a background thread `threading.Thread(target=self._run_pipeline)`. This prevents the UI from freezing while the heavy OCR task runs.
- **Lazy Loading:** It imports `OCR_script.py` *inside* the background thread, not at the top of the file. This ensures the app opens instantly, rather than waiting 5 seconds for the heavy AI libraries to load into memory.

### 2. The Backend (`OCR_script.py`)

This file does all the heavy lifting. It takes a PDF, converts it to images, identifies tables using computer vision, runs Optical Character Recognition (OCR), and writes the text into an Excel file.

**Key responsibilities of `OCR_script.py`:**
- **Monkey-Patching dependencies:** At the top of the file, it modifies PaddleX's internal dependency checker (`paddlex.utils.deps`). PaddleX usually refuses to run in PyInstaller because it strictly checks `pip` metadata for libraries like `cv2`. The script replaces these checks with functions that always return `True` (or actually check `importlib` for PyInstaller).
- **Lazy OCR Initialization:** The `PaddleOCR` engine is initialized inside a `_get_ocr()` singleton function rather than globally. This fixes a major crash where PaddleX would complain "PDX has already been initialized" if imported too early by PyInstaller.
- **Image Processing Pipeline:**
  1. `fitz` (PyMuPDF) converts PDF pages to images.
  2. OpenCV (`cv2`) applies Gaussian blur and adaptive thresholding to find table grids.
  3. `PaddleOCR` scans the image for text.
  4. The bounding boxes of the text are matched against the bounding boxes of the grid cells to reconstruct the table structure.
  5. `openpyxl` writes the final matched grid into `.xlsx` files.

### 3. The Build Script (`build_exe.bat`)

This is a Windows batch file that runs `pyinstaller` to bundle all the Python files, libraries, UI assets, and AI models into a single `OCRExtractor.exe`.

**What the flags mean:**
- `--name OCRExtractor`: Names the output file.
- `--noconsole`: Hides the black command prompt window behind the UI.
- `--onefile`: Packs everything into a single `.exe` file.
- `--add-data "pictures;pictures"`: Bundles the folder containing your splash screen images.
- `--add-data "...\official_models;official_models"`: This is the most important part. It bundles the 500MB of PaddleOCR AI models directly into the `.exe`.
- `--hidden-import ...`: Forces PyInstaller to include libraries that it couldn't automatically detect, like `paddlex`, `paddleocr`, and `openpyxl.styles`.

---

## How to Modify the Project

### Changing the Default Output Directory

By default, the UI sets the output directory to a folder on your Desktop called `OCR_Output`.

To change this:
1. Open `app.py` in a code editor.
2. Search for the `__init__` function in the `App` class (around line 105).
3. Look for this code:
   ```python
   desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
   self.output_directory = os.path.join(desktop_path, "OCR_Output")
   ```
4. Change `self.output_directory` to whatever hardcoded path you want, or change "OCR_Output" to a different folder name. For example:
   ```python
   self.output_directory = "C:\\MyCustomFolder\\ExtractedData"
   ```

*(Note: The backend `OCR_script.py` also has fallback variables `INPUT_DIR` and `OUTPUT_DIR` at the top, but `app.py` overrides them when running the UI.)*

### Removing the Splash Screen Pictures

If you want to remove the splash screen images (the triangular logo graphics):

1. **Delete the files:** Delete the `pictures` folder entirely.
2. **Update the Build Script:** Open `build_exe.bat` and remove the line:
   `--add-data "pictures;pictures" ^`
3. **Update the Code:** Open `app.py` and find the `SplashScreen` class (around line 25).
4. Remove the block of code that attempts to load the images using `Image.open(...)` (around line 50-60).
5. Remove the code that creates the `ctk.CTkImage` elements and `ctk.CTkLabel` widgets that display them.
6. Replace it with a simple text label if you still want a loading screen, or remove the `SplashScreen` class entirely and change the bottom of the file to just launch the `App` directly instead of passing it through the splash screen sequence.

### Changing OCR Language or Settings

If you need to scan PDFs in languages other than English:
1. Open `OCR_script.py`.
2. Look for the `# CONFIGURATION` section at the top.
3. Change `OCR_LANG = "en"` to the desired language code (e.g., `"ch"` for Chinese, `"fr"` for French).
4. If you change the language, you **must** run it in regular Python first so PaddleOCR can download the new language models to your `.paddlex/official_models` folder before you build the `.exe`.

### Rebuilding the Application

Whenever you make changes to `app.py`, `OCR_script.py`, or any images, you must rebuild the `.exe`:
1. Open a command prompt or PowerShell.
2. Navigate to the project directory.
3. Run `.\build_exe.bat`.
4. Wait 10-15 minutes. The new `.exe` will be located in the `dist` folder.
