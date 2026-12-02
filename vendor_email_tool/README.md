# Vendor Email Tool

Collects, for every vendor code in an Excel file, the vendor's details
straight from the ALP vendor pages:

| Column | What it is |
| --- | --- |
| `vendor_code` | the code from your input file |
| `vendor_link` | clickable link to the ALP vendor page |
| `vendor_name` | the vendor's name |
| `vendor_email` | the Contact Information **E-mail** |
| `userlist` | all emails from the vendor's **User List** tab (comma-separated) |

It drives the real ALP website in a browser window (there is no API), so
you stay signed in and in control the whole time.

---

## 1. One-time setup (do this once per computer)

1. Make sure **Google Chrome** is installed.
2. Make sure **Python 3.11 (64-bit)** is installed.
   - Get it from <https://www.python.org/downloads/release/python-3119/>
   - During install, tick **"Add python.exe to PATH"**.
3. Double-click **`setup.bat`**.
   - It builds a private environment inside this folder and installs
     everything the tool needs. It needs internet for this step.
   - Wait until it says **"Setup complete."**

You never need to touch Python again after this.

---

## 2. Run it

1. Put your vendor-code Excel file in this folder.
   - It must have a column named exactly **`vendor_code`**
     (any other columns are ignored).
2. Double-click **`run.bat`**.
3. When asked, drag your Excel file onto the window and press Enter
   (or type its name).
4. A Chrome window opens on ALP.
   - **Sign in to ALP** if it asks.
   - When the ALP search box is visible, come back to the black window
     and press **Enter** to start.
5. Leave it running. It saves after **every** vendor, so it is safe to
   stop and restart.

### Where are my results?

A file named like `yourfile_results.xlsx` appears in this folder.

> **Tip:** Keep that results file **closed in Excel** while the tool is
> running. If it is open (locked), the tool saves to a `..._locked_...`
> copy instead so your run never crashes.

### Resuming after a stop

Just run it again on the **same input file** pointing at the **same
results file** — already-collected vendors are skipped automatically.

```
run.bat "my vendor codes.xlsx" "my vendor codes_results.xlsx"
```

---

## 3. Sharing the work across the team

Just hand each person their own Excel file (any split you like — by
rows, by region, however you want). Each person drops their file in this
folder and runs `run.bat`. There's nothing special to coordinate; the
tool only cares that the file has a `vendor_code` column.

---

## Extra options (optional)

Run from a terminal if you want switches:

```
run.bat "codes.xlsx"                 collect everything
run.bat "codes.xlsx" --log           also write a detailed .log file
run.bat "codes.xlsx" --limit 20      only the first 20 (quick test)
run.bat "codes.xlsx" "out.xlsx"      choose the output file name
```

---

## Troubleshooting

- **"Python was not found"** → install Python 3.11 (step 1), ticking
  "Add python.exe to PATH", then run `setup.bat` again.
- **"not set up yet"** when you run → you skipped `setup.bat`; run it.
- **Browser opens but nothing happens** → make sure you pressed Enter in
  the black window *after* ALP finished loading / you signed in.
- **Dependency install failed** → you may be behind a strict proxy;
  re-run `setup.bat` on a normal connection.
- **All emails blank** → confirm you are actually signed in to ALP
  (the pages won't show contact details when signed out).
