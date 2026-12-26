# SheetSense — post texts (Day 7, Dec 26 2026)

## LinkedIn
Day 7 of building one real problem-solving project every day 🚀

Today: **SheetSense** — messy sales sheet in, clean report out 📊

Every small business knows this file: title rows above the header, prices stored as text ("Rs. 1,450"), three date formats, duplicate rows, blank rows — and a TOTAL row that double-counts everything if you sum the column.

SheetSense fixes it in seconds:
✅ Finds the real header under title rows, understands Qty / Rate / Amount / Branch aliases
✅ Parses currency text, "40 pcs", accounting negatives and mixed dates
✅ Removes duplicates + blank rows, excludes TOTAL rows, calculates missing totals (qty × price)
✅ Dashboard: total revenue, orders, average order value, best month, category + monthly charts, top products
✅ Every fix listed with counts — nothing happens silently
✅ Download a multi-sheet Excel report or cleaned CSV
✅ Private: processed in memory, never stored

On the built-in messy sample it reports 538,550 revenue across 21 orders — after calculating 10 missing totals and removing the duplicate, blanks and misleading TOTAL row.

Built with Python + Flask + openpyxl, 12 tests passing, free and open source (MIT).

▶ Live demo: https://sheetsense.onrender.com (free tier, may take ~30s to wake)
💻 GitHub: https://github.com/Zohaibullah19/sheetsense

I build automation tools like this for businesses — invoice generators, PDF tools, email automation, file organisers. If your team loses hours to manual spreadsheet work, my DMs are open.

#Python #Flask #Automation #Excel #DataCleaning #BuildInPublic #FullStackDeveloper

## X (draft — post only when signed in)
Day 7: SheetSense 📊

Drop a messy Excel/CSV sales export → it finds the header, fixes currency text + mixed dates, removes duplicates/TOTAL rows, and builds revenue, category & monthly charts.

Python + Flask, 12 tests, MIT.
Demo: https://sheetsense.onrender.com
Code: https://github.com/Zohaibullah19/sheetsense
