# SSL Certificate Checker

A local web tool for batch-checking server SSL certificate expiry dates against records stored in an Excel file.

---

## Requirements

- [Node.js](https://nodejs.org/) v14 or higher

---

## Installation

Run once in the project directory:

```bash
npm install
```

---

## Start

```bash
node server.js
```

Then open your browser at: [http://localhost:3000](http://localhost:3000)

---

## Usage

1. **Upload the Excel file**
   - Click the upload area or drag and drop your `.xlsx` certificate tracking file
   - The tool reads **Column I (Test URL)** and **Column K (Expires On)**

2. **Run the check**
   - Click the **Check Certificates** button
   - The tool concurrently connects to each URL and retrieves the live SSL certificate expiry date
   - Once complete, a results table is shown with a summary count of Match / Mismatch / Error

3. **Review results**

   | Status | Meaning |
   |--------|---------|
   | ✅ Match | Live certificate expiry matches the Excel record |
   | ❌ Mismatch | Live certificate expiry differs from the Excel record |
   | ⚠️ Error | Could not connect to the URL (timeout, DNS failure, etc.) |

4. **Download the report**
   - Click the **Download HTML Report** button
   - The downloaded HTML file contains all original Excel columns, with **Live Cert Expiry** and **Status** appended as the last two columns
   - Open the file in any browser — rows are colour-coded by status

---

## Excel File Format

| Column | Content |
|--------|---------|
| Column I | Test URL (hyperlink or plain text) |
| Column K | Expires On (e.g. `Sunday, October 25, 2026 at 6:59:59 PM`) |

- Rows 1–2 are treated as headers; data starts from row 3
- All other columns (Site ID, Server Name, Bindings, etc.) are passed through to the report as-is

---

## Stop the Server

Press `Ctrl + C` in the terminal.
