<p align="center">
  <img src="assets/banner.png" alt="Teddy the Profiler: your kind and clever little data-quality bear" width="100%">
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.9%2B-d9a066?style=for-the-badge&logo=python&logoColor=white">
  <img alt="Teradata" src="https://img.shields.io/badge/Teradata-table%20profiler-c9775a?style=for-the-badge">
  <img alt="Windows friendly" src="https://img.shields.io/badge/Windows-friendly-7f9fb5?style=for-the-badge&logo=windows&logoColor=white">
  <img alt="License" src="https://img.shields.io/badge/License-CC_BY--NC--SA_4.0-8fb08c?style=for-the-badge">
  <img alt="Made with honey" src="https://img.shields.io/badge/Made%20with-%F0%9F%A7%B8%20%2B%20%F0%9F%8D%AF-cf8a8f?style=for-the-badge">
</p>

<p align="center">
  <a href="#-what-teddy-does">🍯 Features</a> •
  <a href="#-a-peek-inside-teddys-den">📸 Screenshots</a> •
  <a href="#-quick-start">🚀 Quick Start</a> •
  <a href="#-whats-in-the-csv">📊 CSV Output</a> •
  <a href="#-cozy-themes">🎨 Themes</a> •
  <a href="#-troubleshooting">🧯 FAQ</a>
</p>

---

## 🧸 Hi, I'm Teddy!

Every day, tables show up in your inbox. Some are tidy. Some are... *adventurous*. 🙈

I'm **Teddy the Profiler**, a gentle little bear with a very good nose for data quality. Hand me a Teradata table and I'll sniff through **every column**, then bring you back one neat CSV that tells you:

- 🔍 **which values live in each column**, and how much of the column each one makes up (NULL counts as a value too, because it *is* one!)
- 🕳️ **how many NULLs hide in your ID columns**, as a count and a percentage
- ➖ **whether any negative numbers snuck in**, and exactly which ones

No SQL. No shell. No fuss. Just a cozy window, a few clicks, and a hug of a report. 🤗

---

## 🍯 What Teddy does

| | |
|---|---|
| 🔍 **Full profile** | Every distinct value in a column (NULL included), its count, and its percentage of the column |
| 🕳️ **NULL + negatives check** | For the columns you pick (think `CUSTOMER_ID`): the NULL count and percentage, whether negative values exist, and which ones |
| 🏆 **Top 30 mode** | Only the 30 most frequent values per column, plus NULL, with everything else rolled into one tidy "other" row so percentages still add up |
| 📄 **One CSV, many answers** | A single UTF-8 CSV that opens straight in Excel, saved to your Downloads folder |
| 🛡️ **Read-only and gentle** | Only `SELECT` queries, with `LOCKING ROW FOR ACCESS`, so Teddy never blocks anyone and never changes a thing |
| 🖥️ **A friendly window** | Dark, cozy, resizable, with a progress bar and a colorful activity log. No command line needed |

---

## 📸 A peek inside Teddy's den

**1. Pick what each column needs.** Click a column to switch it between a *full profile* and *NULL + negatives only* (amber rows). Handy for IDs!

<p align="center">
  <img src="assets/screenshot-choose.png" alt="Choosing the check for each column" width="85%">
</p>

**2. Watch Teddy work, then grab your report.**

<p align="center">
  <img src="assets/screenshot-results.png" alt="Teddy finished profiling a table" width="85%">
</p>

> 🧪 The screenshots use a pretend table (`demo.sales_orders`) with made-up numbers.

---

## 🚀 Quick start

### 🧺 What you need

- 🐍 **Python 3.9 or newer** from [python.org](https://www.python.org/downloads/) (tick **"Add python.exe to PATH"** in the installer). Built and tried on Python 3.12.
- 🔌 **The Teradata driver**, installed once.
- 🔑 A Teradata account that can `SELECT` from the table you want to check.
- 🌐 Access to your Teradata server (company network or VPN, if your site needs it).

### 🪄 Option A: One-Click Launch (Easiest for Windows — No Terminal Needed!)

1. Click the green **Code** button above → **Download ZIP** and extract the folder.
2. Double-click **`Start_Teddy.bat`**.
3. On the first run, Teddy automatically creates his own Python environment, installs the Teradata driver, and opens the cozy desktop window! 🧸✨

### 💻 Option B: Three little terminal steps

```bash
# 1. Get Teddy (or click the green "Code" button > "Download ZIP")
git clone https://github.com/Salt73/Teddy-the-profiler.git
cd Teddy-the-profiler

# 2. Install the Teradata driver (only once per computer)
py -m pip install -r requirements.txt

# 3. Wake Teddy up
py teddy.pyw
```

Or simply **double-click `teddy.pyw`**. No console window will pop up. ✨

### 🖱️ Give Teddy a home on your Desktop

Open Teddy and click **Create desktop shortcut** (top right). You'll get a **Teddy the Profiler** icon with the little bear on it. 🧸

- Keep `teddy.pyw` and `teddy.ico` together in the same folder, because the shortcut opens the file from there.
- Moved or replaced the file? Click the button again to refresh the shortcut.
- Windows only. On other systems, start Teddy with `python teddy.pyw`.

### ⚙️ Optional: set Teddy's defaults

At the top of `teddy.pyw` there's a small, friendly settings block:

| Setting | What it does | Default |
|---|---|---|
| `TERADATA_HOST` | Pre-fills the **Server** box (leave the placeholder and the box starts empty) | `"YOUR_TERADATA_HOSTNAME"` |
| `LOGMECH` | Pre-selects the logon method: `""`, `"LDAP"`, `"KRB5"` or `"TD2"` | `""` |
| `WARN_DISTINCT_THRESHOLD` | Warn when a column has more distinct values than this | `100000` |
| `LARGE_TABLE_ROWS` | Ask before profiling tables bigger than this | `50000000` |
| `TOP_N_VALUES` | How many values "Top N" mode keeps | `30` |
| `MAX_NEGATIVE_VALUES_LISTED` | Cap on negative values listed per column | `10000` |

---

## 🧭 How to use Teddy

### 1️⃣ Connect

Enter your **Server** (the same name or IP your SQL tool uses), **Username** and **Password**. Not sure about the **Logon method**? Leave it on *Default*. If your company signs in with LDAP or Kerberos, pick that one.

> 🔐 Teddy asks for your credentials every session and never saves them.

### 2️⃣ Choose the table

Type it as `DATABASE.TABLE` (for example `dashboard.sales_revenue`) and click **Load columns**. Pasted it with quotes, brackets or a trailing semicolon? Teddy tidies that up for you. 🧹

### 3️⃣ Choose the check for each column

Every column starts as a **full profile**. For high-cardinality columns like IDs, where nearly every value is different, switch them to **NULL + negatives only**:

- 👆 **Click a column** to switch it (click again to switch back)
- ✅ **Select all** / 🧽 **Clear all** switch every column at once
- ⌨️ **Type names** (comma-separated, any capitalization) and press **Apply**. Misspelled names are politely reported

Then choose what to list for the full-profile columns: **all distinct values** or only the **top 30** by count (plus NULL).

### 4️⃣ Start profiling

Press **▶ Start profiling** and watch the progress bar. Changed your mind? **Stop** cancels cleanly and leaves no half-written file behind.

When Teddy is done, use **Open CSV** or **Show in folder**. 🎉

> 💡 **Teddy's golden rule:** switch ID-like columns to *NULL + negatives only*. Listing every value of a column with millions of distinct values makes for a very large file. Teddy will warn you if he smells one.

---

## 📊 What's in the CSV?

One tidy file: `profile_<DATABASE>_<TABLE>_<timestamp>.csv`

| Column | Meaning |
|---|---|
| `database_name`, `table_name` | Where the data came from |
| `column_position`, `column_name`, `data_type` | Which column, in table order, and its Teradata type |
| `check_type` | What kind of row this is (see below) |
| `value` | The value being counted (`NULL` for NULL) |
| `is_null` | `true` for the NULL value, otherwise `false` |
| `value_count` | How many rows have this value |
| `total_rows` | Rows in the table |
| `value_percentage` | The share of the column (or of the table for NULL/negative checks) |
| `distinct_values_count` | How many distinct values the column has (NULL counts as one) |
| `note` | A friendly heads-up when a row needs context |

### 🏷️ The `check_type` values

| `check_type` | What it means |
|---|---|
| `DISTINCT_VALUES` | One row per distinct value of a fully profiled column (NULL included) |
| `OTHER_VALUES` | In Top 30 mode: everything outside the top values, rolled into one row |
| `NULL_CHECK` | NULL count and percentage for a column on your NULL + negatives list |
| `NEGATIVE_CHECK` | Whether negative values exist (count and percentage), for numeric columns |
| `NEGATIVE_VALUE` | One row per negative value, most negative first |
| `SKIPPED` | The type can't be grouped (BLOB, CLOB, JSON, XML, ARRAY, UDT) |
| `ERROR` | Teradata rejected that column's query. The message is in `note` and Teddy carries on |
| `VALIDATION_WARNING` | A column's counts didn't add up to the table total, so the table probably changed mid-run |

<details>
<summary>🍯 <b>A taste of the output</b> (demo data)</summary>

<br>

| column_name | check_type | value | value_count | value_percentage | distinct_values_count | note |
|---|---|---|---|---|---|---|
| CUSTOMER_ID | NULL_CHECK | NULL | 60 | 0.600000 | | |
| CUSTOMER_ID | NEGATIVE_CHECK | NEGATIVE_ROWS | 12 | 0.120000 | 2 | Percentages are of total table rows. |
| CUSTOMER_ID | NEGATIVE_VALUE | -999 | 9 | 0.090000 | 2 | |
| STATUS | DISTINCT_VALUES | Shipped | 6100 | 61.000000 | 5 | |
| STATUS | DISTINCT_VALUES | Delivered | 2900 | 29.000000 | 5 | |
| STATUS | DISTINCT_VALUES | Pending | 700 | 7.000000 | 5 | |
| STATUS | DISTINCT_VALUES | Cancelled | 250 | 2.500000 | 5 | |
| STATUS | DISTINCT_VALUES | NULL | 50 | 0.500000 | 5 | |
| NOTES | SKIPPED | | | | | Type cannot be grouped. |

</details>

---

## 🧠 Teddy's smart tricks

Teddy may be cuddly, but he's careful with your data:

- 🎯 **Exact counts.** Real `GROUP BY` queries, never samples or estimates. NULL is its own group.
- 🔡 **Case-sensitive text.** `Shipped` and `SHIPPED` stay separate (Teddy falls back gracefully if your system refuses, and says so in the `note`).
- 👀 **View-friendly.** Column types come from `DBC.ColumnsQV`, so views work, not just tables.
- 🚰 **Gentle on memory.** Results are streamed in batches instead of loaded all at once.
- ⚡ **One scan, many answers.** The row count, all NULL counts and all negative counts share a single query.
- ✅ **Self-checking.** Each column's counts must add up to the table total, or Teddy raises a `VALIDATION_WARNING`.
- 🗂️ **Excel-aware.** Teddy warns you at 80% of Excel's row limit, and again if you'd go over it. Text that looks like a formula (`=`, `+`, `-`, `@`) is neutralized so Excel can't run it.
- 🐘 **Big-table manners.** Very large tables ask for your OK first.
- 💾 **Safe saving.** The CSV is written to a temporary file and renamed only when finished, so you never get a half-finished report.
- 🧵 **Always responsive.** The window never freezes, even during long queries.
- 📐 **Fits any window.** Drag the dividers between panels, stretch or maximize the window, and scrollbars appear if it gets tiny.

---

## 🎨 Cozy themes

Pick your favorite from the **Theme** menu (top right). Teddy remembers your choice. All themes are dark, warm and kind to tired eyes. 😴

<p align="center">
  <img src="assets/themes.png" alt="Teddy Honey, Cherry Cocoa, Mint Forest and Midnight Grape themes" width="90%">
</p>

| Theme | Mood |
|---|---|
| 🍯 **Teddy Honey** | Cocoa brown with honey, sage and dusty rose (the default) |
| 🍒 **Cherry Cocoa** | Deep burgundy with rose and caramel |
| 🌲 **Mint Forest** | Deep green with sage and amber |
| 🍇 **Midnight Grape** | Indigo with violet and teal |

---

## 🛡️ Safe, private and honest

- 🔒 **Read-only.** Teddy runs `SELECT` statements only.
- 🙈 **Credentials stay with you.** They are never written to disk, logged or put in the report. The only thing Teddy remembers is your theme, in `~/.teddy_profiler.json`.
- 🧼 **Careful with names.** The database and table you type are validated (letters, digits, `_` and `$`), and column names from the catalog are quoted safely.
- 🐻 **Honest about his limits** (see below).

### 🧩 Good to know

- Teddy is young. He has been exercised thoroughly against a simulated Teradata driver, but every Teradata system is a little different. If something looks odd on your system, please [open an issue](../../issues). Error messages are very welcome. 💛
- Table and database names typed into Teddy support letters, digits, `_` and `$` only.
- Profiling scans the table once per fully profiled column, so very large tables can take a while or hit spool limits. Moving ID-like columns to *NULL + negatives only* helps a lot.
- Exact grouping on `FLOAT` columns uses the exact stored values, so values that look alike can be listed separately.
- The desktop-shortcut button is Windows-only. Everything else works wherever Python and Tk do.

---

## 🧯 Troubleshooting

<details>
<summary><b>Nothing happens when I double-click <code>teddy.pyw</code></b></summary>

<br>

Open Command Prompt in the folder and run `py teddy.pyw` to see the error. Usually Python isn't installed or isn't linked to `.pyw` files. Right-click the file, choose **Open with**, and pick Python (`pythonw.exe`).

</details>

<details>
<summary><b>"The Teradata driver is not installed"</b></summary>

<br>

Run `py -m pip install teradatasql` once, then start Teddy again.

</details>

<details>
<summary><b>"Could not connect"</b></summary>

<br>

Check the server name, username and password, the **Logon method**, and that you're on the company network or VPN. Teddy's activity log shows Teradata's message.

</details>

<details>
<summary><b>"Could not find DATABASE.TABLE"</b></summary>

<br>

Check the spelling, and that your account has access to the table's metadata. Teddy accepts `database.table` only, with exactly one dot.

</details>

<details>
<summary><b>Some columns say <code>SKIPPED</code> or <code>ERROR</code></b></summary>

<br>

`SKIPPED` columns have types that can't be grouped (like BLOB or JSON). For `ERROR`, read the `note` column: it holds Teradata's message (for example a permission or spool limit). The other columns are unaffected.

</details>

<details>
<summary><b>My CSV is huge, or Excel cuts it off</b></summary>

<br>

A column with millions of distinct values is the cause. Switch ID-like columns to *NULL + negatives only*, or use **Top 30** mode. Excel can only show 1,048,576 rows, and Teddy warns you before you get there.

</details>

<details>
<summary><b>I can't replace <code>teddy.pyw</code> with a new version</b></summary>

<br>

Close Teddy first (check Task Manager for `pythonw.exe`), and make sure the new file is named exactly `teddy.pyw`. Or put the new file in a fresh folder, open it, and click **Create desktop shortcut** again.

</details>

---

## 🗂️ What's in the den

```text
Teddy-the-profiler/
├── teddy.pyw           🧸 the whole app (double-click me!)
├── requirements.txt    🔌 the Teradata driver
├── assets/             🖼️ banner, logo, icon and screenshots
├── CHANGELOG.md        📜 what's new
├── LICENSE             ⚖️ CC BY-NC-SA 4.0 (Non-Commercial)
└── README.md           💌 you are here
```

---

## 🗺️ Teddy's wish list

Ideas for future honey-pots (no promises, lots of enthusiasm):

- 🪟 Remember window size and divider positions
- 🧮 Exact distinct counts for NULL-check columns
- 🍎 One-click launchers for macOS and Linux
- 📦 A single-file `.exe` for colleagues without Python
- 🗃️ Profile several tables in one go

Got an idea? [Tell Teddy](../../issues). 💬

---

## 🤝 Contributing

Bug reports, ideas and pull requests are all very welcome. 🐾

1. Fork the repo and create a branch
2. Make your change (keeping `teddy.pyw` a single, dependency-light file is part of the charm)
3. Open a pull request and tell Teddy what you changed

## 📜 License

[CC BY-NC-SA 4.0](LICENSE) — free for personal, academic, and non-commercial use with attribution; commercial use and resale are prohibited. 🧸

---

<p align="center">
  <img src="assets/logo.png" alt="Teddy" width="90"><br>
  <sub>Made with 🧸, 🍯 and a lot of ☕ by <b>Mohammed Sultan</b>. Be kind to your data, and it will be kind to you.</sub>
</p>
