# Offline Convert

Open **Offline Convert.exe** on 64-bit Windows 10 or 11. Browse for a file or paste its full path, select an output format, then select **Convert file**. Files go to the Windows Downloads folder. If a destination already exists, the app adds a number to the new file's name. Use **History** to reopen a saved result or clear the list. The list stores up to 250 successful conversions in a local SQLite database in `%LOCALAPPDATA%\Offline Convert`.

The executable includes its conversion engines. It runs without an account, internet access, Microsoft Office, Python, or a separate FFmpeg installation. Select local files and folders. If Windows syncs a folder using another service, that service controls its own syncing.

## Supported conversions

The output menu shows the choices for the selected source.

| Source files | Output choices |
| --- | --- |
| PDF | DOCX, TXT, PNG, JPEG. Multi-page images come in a ZIP. |
| DOCX, ODT, RTF, TXT, Markdown, HTML | PDF and the other listed document formats |
| PNG, JPEG, WebP, AVIF, HEIC, GIF, BMP, TIFF, ICO and select additional raster formats | PNG, JPEG, WebP, AVIF, HEIC, GIF, BMP, TIFF, ICO, PDF |
| XLS, XLSX, XLSM, XLSB, ODS, CSV, TSV, tabular JSON | XLSX, ODS, CSV, TSV, tabular JSON, PDF |
| PPTX | PDF, TXT |
| MP3, WAV, M4A, AAC, FLAC, Ogg, Opus, WMA, AIFF and select additional audio formats | MP3, WAV, M4A, AAC, FLAC, Ogg, Opus, WMA, AIFF |
| MP4, MKV, WebM, MOV, AVI, WMV, MPEG and select additional video formats | MP4, MKV, WebM, MOV, AVI, WMV, MPEG, GIF or an extracted audio track |
| ZIP, TAR, TAR.GZ, TAR.BZ2, TAR.XZ | The other listed archive formats |

Same-format conversions are omitted. Legacy DOC and PPT, protected PDFs, and archives with passwords or links require a different source file.

ReportLab writes DOCX-to-PDF output and identifies itself in the file's Creator and Producer metadata. It supports common Word elements. Exact page layout, fonts, complex drawing objects, and advanced formatting may change. Text from PDFs can be edited in Word. Scanned pages without a text layer are inserted as images. Enable **Keep PDF pages as images** to preserve a visual copy of every page. The app does not perform OCR.

For DOCX-to-PDF, the **PDF author** field starts with your Windows username. Enter another name to use it for the current session or select **Use Windows name** to restore the default. A blank field also uses the Windows username. This changes the generated PDF's Author metadata.

Other document conversions mainly preserve text. Spreadsheet exports use stored cell values. CSV and TSV take the first worksheet. Slide PDFs render basic text, pictures and tables. Media output uses the first video or audio stream as applicable. Archive conversion preserves file and folder contents.

## Run the DOCX and PDF scripts

The included source requires Python 3.13 and the packages in `requirements.txt`. Run the commands below from the source folder after installing those packages.

```powershell
python docx_pdf.py docx-to-pdf "C:\Files\input.docx" "C:\Files\result.pdf"
python docx_pdf.py docx-to-pdf "C:\Files\input.docx" "C:\Files\named.pdf" --author "Jordan Lee"
python docx_pdf.py pdf-to-docx "C:\Files\input.pdf" "C:\Files\result.docx"
python docx_pdf.py pdf-to-docx "C:\Files\scan.pdf" "C:\Files\scan.docx" --page-images
```

Use `python app.py --convert "C:\Files\input.png" --to webp` for the same conversion pipeline as the Windows app. The packaged version also accepts `--convert`, `--to`, and `--report "C:\Files\conversion.json"`.

## Rebuild on Windows

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\build.ps1 -Python .\.venv\Scripts\python.exe -FFmpeg "C:\Local Tools\ffmpeg\bin\ffmpeg.exe"
```

The bundled media engine is FFmpeg 9.1, run as a separate process. Its upstream license and build information are included in the `third_party` directory. See [FFmpeg's exact source revision](https://github.com/FFmpeg/FFmpeg/commit/74e4393595) and [Gyan's Windows builds](https://www.gyan.dev/ffmpeg/builds/).
