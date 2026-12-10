# ShiftHours Calculator

A browser-based DTR calculator built with Next.js. It is designed around the supplied November 2026 workbook format and can be deployed to Vercel.

## Features
- Upload `.xlsx` or `.xls` DTR workbook.
- Reads employee names/IDs from the two employee panels on each worksheet.
- Reads AM IN / AM OUT for same-day morning entries.
- Reads PM IN and pairs it with the following day's AM OUT for overnight entries.
- Calculates late minutes against 8:00 AM and 5:00 PM.
- Caps credited duty at 9 hours for morning and 15 hours for night shifts.
- Exports filtered results to Excel.
- Processes the workbook locally in the browser; there is no database and no upload to an application server.

## Important assumptions to verify
This first version interprets the provided workbook as follows:
- Employee name is in column J for the left panel and column Y for the right panel.
- Employee number is in column J (row 4) and column Y (row 4) respectively.
- Daily attendance rows are 12–42.
- Morning: AM IN to same-day AM OUT.
- Night: PM IN to the next calendar day's AM OUT.
- Late minutes are measured from the configured shift start.
- Credited hours are the actual elapsed time, capped at the shift maximum. Early arrivals do not increase the cap. Overtime is not added.

Please validate a few known employee/day examples before using this for official payroll or attendance records. If your workbook layout changes, the parser may need adjustment.

## Run locally
1. Install Node.js 18 or later.
2. Extract this folder.
3. In a terminal inside the folder, run:
   ```bash
   npm install
   npm run dev
   ```
4. Open http://localhost:3000

## Deploy to Vercel
1. Upload this project to a GitHub repository.
2. In Vercel, choose **Add New → Project** and import that repository.
3. Keep the default Next.js build settings.
4. Select **Deploy**.

No environment variables are required.
