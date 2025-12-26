# P2P-Exception-Tracker-Excel-and-Macro

Exception Tracker For P2P 

Link : https://capgemini-my.sharepoint.com/personal/jagadeesan_mohan_capgemini_com/Documents/Desktop/Sony%20DP/Exception/SONY%20-%20Exception%20Tracker.xlsm?web=1

Summary
The Exception Tracker workbook has been designed to provide a streamlined, user‑friendly navigation experience using interactive icons. Each banner‑style icon—such as Clear, Exception, Conclusion, EMEA, APAC, and NA—can be configured either as a hyperlink to a specific worksheet or as a macro‑enabled button that performs automated actions.
Hyperlinked icons allow users to move instantly between functional sections of the tracker, while macro‑assigned icons support advanced operations such as clearing filters or triggering workflow logic. Shapes can be formatted and positioned consistently across worksheets for visual clarity, and additional navigation enhancements, such as Freeze Panes or Quick Access Toolbar shortcuts, ensure icons remain accessible during data review.
This setup transforms the workbook into a structured, dashboard‑like interface that improves usability, minimizes manual effort, and supports accurate exception management across regional sheets.


Page 1

![Image](https://github.com/user-attachments/assets/83f2a3ec-b23f-47ad-acbf-d35cd15d481e)

Page 2

![Image](https://github.com/user-attachments/assets/53ca6922-c7d2-4161-be6c-79403b6213cd)

Page 3

![Image](https://github.com/user-attachments/assets/e4425d55-9410-4da1-bb5c-f2eacd01f844)

Page 4

![Image](https://github.com/user-attachments/assets/11798376-d961-4c83-b8ad-a5c259e1c830)

page5

![Image](https://github.com/user-attachments/assets/087a0225-c08b-4822-8b6c-8679604e8fc6)


Page 6

![Image](https://github.com/user-attachments/assets/0b8ecf5c-306f-421a-a81c-7fdc8439cc0c)


1) Make an icon (shape or picture) a hyperlink to another sheet
Steps (no VBA needed):

Insert → Shapes (or Pictures) → choose the banner/arrow.
Right‑click the shape → Edit Text (type “EMEA”, “APAC”, “NA”, “Exception”, etc.).
Right‑click the shape → Link (or Hyperlink…).
In the dialog: Place in This Document → pick the target sheet and (optional) cell (e.g., EMEA!A1).
Format the shape (Fill, Outline, Shadow) to look like your icons.


Tip: Use Home → Find & Select → Selection Pane to name shapes (e.g., btnEMEA, btnException) so you can find/duplicate them easily.


2) Assign a macro to an icon (so clicking runs VBA)
You can make the same icon both a hyperlink and a macro button; typically we assign a macro only (to avoid double actions). If you prefer a macro, do this:
Steps:

Press Alt+F11 → VBA editor.
Insert → Module → paste the code (see Section 3).
Go back to Excel. Right‑click the shape → Assign Macro… → choose the macro (e.g., GoToEMEA).


3) Ready‑to‑use VBA macros (paste these in a standard module)
Plain Textvba isn’t fully supported. Syntax highlighting is based on Plain Text.' === Navigation macros ===Sub GoToException()    NavigateToSheet "EXCEPTIONS", "A1"End SubSub GoToCoCode()    NavigateToSheet "CoCode", "A1"End SubSub GoToConclusion()    NavigateToSheet "Conclusion", "A1"End SubSub GoToEMEA()    NavigateToSheet "EMEA", "A1"End SubSub GoToAPAC()    NavigateToSheet "APAC", "A1"End SubSub GoToNA()    NavigateToSheet "NA", "A1"End Sub' === Utility: generic navigation with optional filter clear ===Sub NavigateToSheet(targetSheet As String, Optional targetCell As String = "A1", _                    Optional clearFilters As Boolean = True)    On Error GoTo SafeExit    With ThisWorkbook.Worksheets(targetSheet)        .Activate        .Range(targetCell).Select        If clearFilters Then            ' Clear filters if a Table or AutoFilter exists            If .AutoFilterMode Then .AutoFilterMode = False            Dim tbl As ListObject            For Each tbl In .ListObjects                On Error Resume Next                tbl.AutoFilter.ShowAllData                On Error GoTo 0            Next tbl        End If    End WithSafeExit:End Sub' === Optional: Clear all filters on the current sheet ===Sub ClearAllFiltersActiveSheet()    On Error Resume Next    If ActiveSheet.AutoFilterMode Then ActiveSheet.AutoFilterMode = False    Dim tbl As ListObject    For Each tbl In ActiveSheet.ListObjects        tbl.AutoFilter.ShowAllData    Next tblEnd Sub``Show more lines
How to use:

Assign GoToEMEA to the EMEA icon, GoToAPAC to APAC, etc.
If you want the click to both navigate and clear filters in that sheet, keep clearFilters := True. Set it to False if you prefer to preserve filters.


4) Keep “one macro button visible in the icon” while scrolling
There’s no native “sticky” floating button in Excel, but you have practical options:
Option A — Freeze panes (simplest)

Put the icon in the top row (or leftmost column).
View → Freeze Panes → e.g., Freeze Top Row.
The icon stays visible while you scroll data vertically.

Option B — Add to the Quick Access Toolbar (QAT) / Ribbon

Store the macro in ThisWorkbook.
Add the macro to the QAT or a custom ribbon group.
The button is always visible regardless of sheet/scroll.

Option C — Reposition by event (advanced)
If you must have a floating icon overlay, use an event to keep it at a fixed screen position:
Plain Textvba isn’t fully supported. Syntax highlighting is based on Plain Text.' In the target WORKSHEET code module (right‑click the sheet → View Code)Private Sub Worksheet_SelectionChange(ByVal Target As Range)    ' Keep shape "btnSticky" anchored near top-right of the visible window    Dim shp As Shape, visRange As Range    On Error Resume Next    Set shp = Me.Shapes("btnSticky")    Set visRange = ActiveWindow.VisibleRange    On Error GoTo 0    If shp Is Nothing Or visRange Is Nothing Then Exit Sub    ' Position relative to visible range    With shp        .Top = visRange.Cells(1, visRange.Columns.Count).Top - 10  ' near top of visible        .Left = visRange.Cells(1, visRange.Columns.Count).Left + visRange.Width - .Width - 10    End WithEnd SubShow more lines

Create a shape named btnSticky and assign it your macro.
This will “follow” the viewport when you move the selection; it’s the closest to a sticky button.


5) Usability & design tips

Duplicate the nav strip across sheets: Select all icons → Ctrl+C → go to each sheet → Ctrl+V.
Shape properties: Right‑click shape → Size & Properties → Properties → usually Don’t move or size with cells (so columns resizing doesn’t distort icons).
Protect sheets but allow hyperlinks/macros: Review → Protect Sheet; keep Edit Objects allowed if you want clickable shapes; macros run regardless of protection.
Consistent names: btnClear, btnException, btnConclusion, btnEMEA, etc., make maintenance easier.
Accessibility: Provide clear text labels on each icon (you already do), keep contrast high (your red/green/blue banners are good).


6) Want me to wire this up for you?
If you share the workbook (or the sheet names if they differ from EXCEPTIONS / CoCode / Conclusion / EMEA / APAC / NA), I can:

Drop in the VBA,
Assign each icon,
Set up freeze panes / a sticky button per your preference.
