# PDF Switcher

[下载 Windows 绿色版](https://github.com/ThreeSteam/pdf-switcher/releases/latest) · [使用说明](portable/使用说明.txt)

解压后运行 PDF Switcher.exe，拖入 Word 文件或文件夹，点击「开始转换」。需要已安装并激活的 Microsoft Word 桌面版。默认在原文件夹生成同名 PDF，跳过已有文件。

1.3 版采用单栏布局，列表直接显示输出文件名，悬停查看完整路径，切换修订显示方式。批量转换复用独立的 Word 进程，支持自动编号、失败重试和双击打开结果。

## Development

Windows WPF Word-to-PDF converter. A portable executable with embedded PowerShell workers; desktop Microsoft Word is required. Files are processed locally and exported beside their source with the same base name.

Build: run `powershell -NoProfile -ExecutionPolicy Bypass -File .\build.ps1` on Windows with .NET Framework 4.x. Output: `portable\PDF Switcher.exe`.

The UI supports multi-file/folder drops, duplicate filtering, a serial queue, progress, cancel remaining, retries, and locating results. Folder drops include immediate children only. Existing PDFs are skipped by default. Explicit overwrite exports to a temporary file then replaces the existing file atomically. Source documents are opened read-only and closed without saving.

Revision modes: follow the view Word establishes when opening the saved document, clean export, or all revisions/comments. This does not capture unsaved state from an already open Word window.

Each batch reuses a dedicated hidden Word process, identified by process ID and start time. The UI remains responsive and enforces a three-minute per-phase timeout. After an error the next job starts a fresh worker. The interface shows per-file stages and a failure summary. Double-click a completed row to open the PDF. Optional numbering preserves existing PDFs by adding (2), (3), etc.

Developer smoke hooks: `--preview <png-path>` renders the WPF window; `--test <folder> [auto|clean|markup|overwrite|numbered]` uses the production queue and writes `result.json` beside test files. Use only a dedicated test folder.

The reference styling and native Word attachment helper originate from the user's local Word Redline project. No client documents are included in the portable distribution.

## Two looks

The program holds two interfaces: `src/*.xaml` is the Apple-style look and `src/win11/*.xaml` the Windows 11 (Fluent) look. `src/Look.cs` loads one, swaps the page of the open window when the user changes it, and holds the Fluent colors, the light/dark and accent settings, and Mica. Control names must match in both.

The choice made in the program is stored in `look.txt` beside it (`plain` or `win11`). For tests, the environment variables `LOOK_STYLE` (`plain`, `win11`) and `LOOK_MODE` (`light`, `dark`) override the settings.

Mica needs Windows 11 22H2; older versions get a solid background.
