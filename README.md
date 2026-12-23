# Timetable desk

A free web tool for college timetable committees – an aSc-style view of any schedule, with rule checks, drag-and-drop editing, suggestions, comparison and Excel export.

**Open it:** https://moazelnaggar.github.io/timetable/ (works in Chrome, Edge, Firefox, Safari; no sign-in).

- Upload the university system's *Schedule Report* (UniTime / Banner) or your own college schedule.
- Add your college's basic data: academic plans and level codes, override pairs, room rules and requirements, instructor / room / class / level availability, course demand.
- See the week by level, class, room, teacher or course; read the checks; drag to fix; ask for free places; compare two versions; export back to Excel.

**Your data never leaves your computer.** The app keeps it in your browser; use *Project → Save project file* to keep a copy or pass it to a colleague. Do not upload schedules or project files to this repository.

Full instructions: the **Help** tab inside the app.

Files: `index.html` (page and manual), `app.js` (logic), `style.css`; Excel reading and writing uses SheetJS 0.18.5 (Apache-2.0) from cdnjs.
