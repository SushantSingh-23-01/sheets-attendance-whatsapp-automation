# Complete Attendance — WhatsApp Report Generator

[Goolge Sheet Preview](https://docs.google.com/spreadsheets/d/1-fhtckJZHsjvtWmcgUv1SkhnOx01Lf_mlnlEgyP-lUg/edit?usp=sharing)

## Features

- **Custom Sheets Menu:** Adds `Attendance Menu > Generate Attendance` directly to the Google Sheets UI.
- **Multi-Grade Support:** Configured for Grades **9, 10, 11, and 12** via a single `CONFIG` object.
- **Automatic Absentee Calculation:** Cross-references present students from form submissions against the master student list.
- **Latest-Entry & Date Validation:** Picks the most recent submission per grade and checks whether it matches today's date (`dd-MM-yyyy`).
- **WhatsApp-Ready Formatting:** Outputs bolded headers (`*ATTENDANCE*`, `*Present*`, `*Absent*`) and numbered student lists.
- **Batch Writing:** Writes all grade reports in a single `setValues()` call for fast execution.
- **Automatic Form Submit Trigger:** Runs `publishAttendance()` automatically whenever a new Google Form response is submitted (in addition to manual runs from the custom menu).
