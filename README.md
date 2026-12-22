# excel-pdf-generator
# PDF Tools for Excel — Setup \& User Guide

Export any Excel worksheet to a clean, single-page-wide PDF in one click. The PDF is automatically saved in the exact same folder as your Excel file.

\---

## One-Time Setup (Takes 2 Minutes)

### Step 1: Unblock the Downloaded File (Important!)

Windows automatically blocks files received by email or chat. Unlock it first so Excel can run it:

1. Find **`PDFGenerator.xlam`** in your **Downloads** folder.
2. **Right-click** the file and choose **Properties**.
3. At the bottom of the window, look for **Security** and tick the **Unblock** checkbox.
4. Click **Apply**, then **OK**.

> \*\*Note:\*\* If you do not see an \*\*Unblock\*\* checkbox, your PC didn't block it—move straight to Step 2.

\---

### Step 2: Move the File to Excel's Add-Ins Folder

Do **not** leave the file in your Downloads folder (if you ever clear Downloads, the button will stop working). Move it to Excel's permanent Add-Ins folder instead:

1. Press the **Windows key + R** on your keyboard to open the **Run** box.
2. Copy and paste this exact line into the box and press **Enter**:

```
   %AppData%\\Microsoft\\AddIns
```

3. A folder will pop up. **Move (cut and paste)** `PDFGenerator.xlam` from your Downloads folder into this folder.

\---

### Step 3: Turn On the Add-In in Excel

1. Open **Microsoft Excel** (a blank workbook is fine).
2. Click **File** (top-left corner) → **Options** (bottom-left corner).

   * *If you don't see Options, click **More...** first, then <b>Options</b>.*
3. Click **Add-ins** in the left sidebar.
4. At the very bottom next to **Manage:**, make sure it says **Excel Add-ins**, then click **Go...**.
5. Tick the checkbox next to **PDFGenerator** and click **OK**.

   * *Don't see it in the list? Click **Browse...**, double-click `PDFGenerator.xlam`, and click <b>OK</b>.*

You will now see a new **PDF Tools** tab on your Excel top menu bar. You never need to repeat these steps again.

\---

## How to Use It

1. Open your saved Excel workbook and click the worksheet tab you want to export.
2. Click the **PDF Tools** tab at the top of Excel.
3. Click **Print Active Sheet to PDF**.

**What happens next:**

* All columns automatically fit onto 1 page wide so nothing gets awkwardly cut off.
* Your PDF is saved in the **same folder as your Excel file** as `WorkbookName\_SheetName.pdf`.
* The finished PDF opens automatically so you can review or share it right away.

\---

## Quick Fixes

|Problem|How to Fix It|
|-|-|
|**I don't see the "PDF Tools" tab**|Close Excel completely. Check **Step 1** (make sure the file is unblocked) and **Step 3** (make sure **PDFGenerator** is ticked), then reopen Excel.|
|**"Please save this workbook first"**|The tool needs to know which folder to save the PDF in. Save your Excel file first (`Ctrl + S`), then click the button again.|
|**"Could not save the PDF"**|You probably still have the previous version of that PDF open. Close the PDF viewer window and try again.|
|**Message about OneDrive / SharePoint**|Save a local copy of your Excel file to your PC (e.g., Desktop or Documents) first, then export.|
|**I want to remove the add-in**|Go to **File → Options → Add-ins → Go...**, untick **PDFGenerator**, and click **OK**.|
