# <img src="./logo.svg" width="40" alt=""> 展翼 <img src="./wordmark.svg" width="190" alt="show idea time">

Time to let your ideas take flight.

**[Open the online reader](https://hcqazlj.github.io/read-markdown/)** · [简体中文](README.md) · English

**show idea time** is a browser-based document reader with Markdown editing and basic text editing for Word documents and PowerPoint slides. Import a report folder to follow links between chapters, view images and watch videos in context. Keep Word documents, presentations and spreadsheets in the same file tree.

## Read a report

The interface is in Simplified Chinese. The labels below match the controls on screen.

1. [Open the reader](https://hcqazlj.github.io/read-markdown/), select the root folder (**根目录**) and choose **导入文件夹** to import a folder. You can also drag the folder onto the page.
2. Open the main document, such as `README.md`. Select preview (**预览**) to browse the heading outline. Click a heading to jump to a section, or use the back and forward arrows to revisit earlier positions.
3. Select **全屏** for full-screen reading and press `Esc` to exit. To edit, switch to split view (**双栏**). The preview on the left and source on the right scroll together using the locations of corresponding content.

For example, import the entire `report` folder to keep these relative links working.

```text
report/
├── README.md
├── chapters/
│   └── results.md
└── images/
    └── comparison.png
```

```markdown
[Read the conclusions](chapters/results.md#conclusions)

![Comparison](images/comparison.png)
```

## Supported formats

| Format | What you can do |
| --- | --- |
| Markdown and TXT | Edit with live preview, navigate headings, view highlighted code and Mermaid diagrams, and export Markdown or HTML |
| Word documents (DOCX) | Edit ordinary paragraphs and table text, add paragraphs, and download the autosaved document. Some complex paragraphs are read-only |
| Presentations (PPTX) | View slide layouts, jump between slides, edit text, and download the PPTX. Complex shapes, charts and animations may not render fully |
| XLSX, XLS, CSV, TSV and ODS | Preview tables and switch worksheets. Large sheets show a limited range of rows and columns |
| PDFs, images, audio and video | Open files supported by your browser’s built-in viewers and players |
| Other files | Import, move, rename, download and include in ZIP exports |

For PPTX files, click a thumbnail to jump to a slide. Choose **预览** for a single-page preview or **放映** to present from the current slide. Use the arrows or Space to advance, Home and End for the first and last slides, and Esc to exit.

In Word documents, choose decimal, Chinese, circled, alphabetic or Roman numbering, or a bullet style. Enter continues a list. Press Enter on an empty item to exit. The toolbar also offers strikethrough and line spacing.

Click a paragraph in a DOCX or PPTX to edit it. Select text to change the font, size, color, bold, italic or underline. With no selection, formatting applies to the active paragraph. Changes are saved in the browser. Choose **下载文件** to download a copy. Fonts and layout may differ from desktop Office.

Direct video links such as MP4 files can play inside paragraphs and tables. The reader also recognizes YouTube links and embeds. Muted autoplay depends on browser settings, network access and the video provider’s embedding permissions.

## Organize and back up your files

- Click **根目录** to collapse or expand the entire tree. When dragging from your computer, check the destination shown before releasing. Drop onto a folder to import there, onto a file to import beside it, or onto the reading pane or empty space to import at the root.
- Drag files or entire folders onto a destination. Hover to expand a nested folder, or right-click and choose **移动到…** to pick a destination.
- Click **移出** to move up one level, or drop an item onto **根目录** to move it to the root. Check relative links after moving or renaming files. The reader leaves the Markdown source unchanged.
- **Files are stored in IndexedDB in the current browser.** Edits leave the original files on disk untouched. There is no automatic cross-device sync. Clearing site data or ending a private browsing session can erase your files.
- Use **全部导出** to back up the entire file tree, or right-click a folder to export it as a ZIP. To restore, extract the archive and import the folder.

## Run locally

With Python 3 installed, start a static server from the repository directory. No build step is required.

```sh
git clone https://github.com/hcqazlj/read-markdown.git
cd read-markdown
python -m http.server 8000 --bind 127.0.0.1
```

Open the [local reader](http://127.0.0.1:8000/). Some scripts and styles load from a CDN and require internet access. The local site and GitHub Pages use separate browser storage.

Pushes to `main` trigger the [GitHub Actions workflow](.github/workflows/deploy.yml) that publishes the [GitHub Pages site](https://hcqazlj.github.io/read-markdown/).
