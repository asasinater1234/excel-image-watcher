# Excel Image Toolkit

A simple desktop app (Windows) with two tabs:

- **Insert Images** — for each row, looks for a sub-folder named after the
  product's **category**, then for an image inside it named after the
  **product**, and embeds it into the sheet.
- **Extract Images** — pulls images already embedded in an Excel sheet back
  out, saving each one into a folder named after its **category**, as a
  file named after its **product**.

Example: category `Arduino`, product `Uno R3`
- Insert looks for: `<image folder>/Arduino/Uno R3.png`
- Extract saves to: `<output folder>/Arduino/Uno R3.png`

No more typing into a command window — just fill in the fields and click a button.

## 1. First-time setup (one time only)

You said Python is already installed, so you just need the extra packages.

1. Put the whole `excel_image_toolkit` folder somewhere permanent (e.g. `Documents`).
2. Open Command Prompt **in that folder**:
   - In File Explorer, click the address bar, type `cmd`, hit Enter.
3. Install the required packages:

   ```
   pip install -r requirements.txt
   ```

That's it — setup is done.

## 2. Running the app

Double-click **`Run_App.bat`**.

- This opens the app with no black console window in the background.
- A shortcut to `Run_App.bat` can be pinned to your Start Menu or Desktop
  for one-click access any time (right-click the file → **Send to → Desktop**).

If double-clicking doesn't seem to do anything, run it from Command Prompt instead
(`python app.py`) so you can see any error message.

## 3. Using the app

### Insert Images tab

1. **Excel file** — your order/product sheet (.xlsx).
2. **Image folder** — the *main* folder, with one sub-folder per category
   (e.g. `Images/Arduino/`, `Images/Raspberry Pi/`, ...).
3. **Columns**:
   - **Product column** — has names like "Uno R3" (default A)
   - **Category column** — has names like "Arduino" (default B)
   - **Put picture in** — which column the embedded picture should go into (default C)
4. **Picture size** — how large the embedded thumbnail should be, in pixels.
5. Click **Insert Images**.

The original file is never overwritten — a new file is saved next to it
with `_output` added to the name (e.g. `Orders_output.xlsx`). Click
**Open Output Folder** afterward to jump straight to it.

Matching is forgiving about capitalization and extra spaces (e.g. "arduino"
and "Arduino " both match), but the category folder and image file name
otherwise need to match the spreadsheet values.

### Extract Images tab

1. **Excel file** — the sheet containing embedded images.
2. **Save images to** — a main folder; a sub-folder is created automatically
   per category.
3. **Columns**:
   - **Product column** — used to name each saved file (default A)
   - **Category column** — used to name the sub-folder it's saved into (default B)
4. Click **Extract Images**.

## Notes

- Supported image formats: JPG, PNG, GIF, BMP, WEBP.
- The activity log at the bottom of each tab shows progress, and lists any
  products that couldn't be matched/extracted and why (missing category
  folder vs. missing image file).
- Make sure the Excel file isn't open in Excel while running a tool
  (Excel locks the file, which will cause a save error).
