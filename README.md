# Excel Flowchart Generator

🇬🇧 **English** · 🇹🇷 [Türkçe](README.tr.md)

A macro-enabled Excel template that draws process flowcharts automatically from a table. You list the steps and the connections between them on two sheets, and a VBA macro draws the diagram with shapes and arrows. No Visio or other tools are needed. To update the flow, edit the table and click **Akışı yenile** (Refresh flow).

![Excel](https://img.shields.io/badge/Excel-217346?logo=microsoftexcel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-macro-5C2D91)
![Business Analysis](https://img.shields.io/badge/use%20case-process%20modeling-orange)

> The template's interface and sample data are in Turkish. Sheet and column names are translated in the tables below.

![Flow preview](docs/akis-onizleme.png)
*Sample flow: the steps of a software request from intake to go-live (27 steps, 31 connections). The image is split into three rows for readability; in Excel the flow is drawn as a single row.*

## Why?

<!-- TODO (Mert): Describe in 2-3 sentences the need behind this template.
     E.g. "Process documents in our team were drawn by hand in Visio/PowerPoint and had to be
     rearranged after every change..." Add how many processes / people use it, if known. -->

Drawing process diagrams by hand means rearranging boxes and arrows after even the smallest change. In this template, the table is the source of the flow and the macro generates the diagram from it. As a result:

- Adding or removing a step takes a single row change.
- Anyone with Excel can update the flow, with no extra licenses.
- Details such as owner, description and document link live inside the diagram and appear when you click a step.

## Features

- **Automatic drawing from a table:** Builds the flowchart from the data on the `Adımlar` (Steps) and `Bağlantılar` (Connections) sheets.
- **Three shape types:** Step (rectangle), Decision (diamond), Start/End (oval).
- **Conditional arrows:** Arrows leaving a decision can carry labels such as "Yes / No / Revision".
- **Automatic layout:**
  - Each step's column is determined by the longest path from the start to that step.
  - When several arrows leave a step, the longest continuing branch stays on the main line and the others open on side lines.
  - Arrows that loop back (revision or correction cycles) are routed through a separate corridor below the flow, so they never cross the boxes.
  - Spacing between steps widens automatically to fit the longest condition label.
- **Two directions:** Left to right or top to bottom.
- **Clickable details:** Clicking a step shows its owner, description and link. If there is a link, it asks whether to open it. Steps with links are drawn with a bold border.
- **Data validation:** Formulas flag duplicate IDs or IDs with spaces, empty step names, and arrows pointing to steps that don't exist.
- **Appearance settings:** Box sizes, spacing, font and size, and whether the owner is shown are set on the `Ayarlar` (Settings) sheet. To change colors, just change a cell's fill color; the macro reads the color from the cell.

## File Structure

| File | Contents |
|---|---|
| `Akis_Tasarlama.xlsm` | Ready-to-use template with the macro and a sample flow |
| `src/AkisCizim.bas` | Source code of the VBA module (for review or for importing into another workbook) |
| `docs/akis-onizleme.png` | Image of the sample flow |

**Sheets in the workbook:**

| Sheet | Purpose |
|---|---|
| `Kullanım` (Usage) | Setup and usage instructions |
| `Adımlar` (Steps) | ID, Step name, Shape, Owner, Description, Link |
| `Bağlantılar` (Connections) | From, To, Condition (one row per arrow) |
| `Ayarlar` (Settings) | Size, spacing, font, direction and color settings |
| `Akış` (Flow) | The diagram drawn by the macro |

## Usage

1. Download and open `Akis_Tasarlama.xlsm`, then enable macros.
   - If macros are blocked: right-click the file → *Properties* → check *Unblock*.
2. Enter the steps on the `Adımlar` sheet. IDs must be unique and contain no spaces (S01, S02 …).
3. Enter the arrows on the `Bağlantılar` sheet. If several arrows leave one step, put each arrow on its own row.
4. If a `Kontrol` (Check) column shows anything other than `OK`, fix that row.
5. Click **Akışı yenile** (Refresh flow) on the `Akış` sheet. If the button isn't there on first use, run it via *Alt+F8 → AkisiCiz → Run*.

> Cells with a yellow background and blue text are input fields. Cells with a gray background contain formulas; don't change them.

**To add the macro to your own workbook:** Open the VBA editor with Alt+F11 and use *File → Import File…* to select `src/AkisCizim.bas`. Your workbook needs `Adımlar`, `Bağlantılar`, `Ayarlar` and `Akış` sheets.

## Technical Notes

- Written in pure VBA, with no external libraries, add-ins or references.
- For layout, the connections are treated as a directed graph. A DFS first detects back edges (loops). In the remaining graph, each step gets a rank (layer) based on its longest-path distance from the start. Side branches are then placed in free columns/rows so they don't overlap.
- Turkish characters in the code are produced with `ChrW()`, so the module imports cleanly into Excel installations with different regional settings.
- Built for desktop Excel on Windows.
<!-- TODO (Mert): Add a note here if you've tested it in Excel for Mac. -->

## Developer

**Mert Akgündüz** · [LinkedIn](https://www.linkedin.com/in/mert-akg%C3%BCnd%C3%BCz-350b02149/) · [GitHub](https://github.com/MertAkg)
