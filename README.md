# Timetable Scheduler PWA — Slot-Driven (Sections Supported)

## Input
Sheet **Subjects** with:
`School Name | Program | Year | Semester | Section | Subject Code | Subject Name | Faculty Name | Hours/Week`

## Steps
1) Upload the Excel.  
2) For each detected class (School, Program, Year, Semester, Section), define **Day Slots** (max 10/day): Start, End, Type (Teaching/Break/Lunch). Optional classroom. Copy Monday to others.  
3) Generate — scheduler uses only **Teaching** slots, obeys:
   - Max 2 continuous teaching slots/day per faculty
   - ≥ 60 min gap when the same faculty teaches different classes on the same day
   - No faculty/classroom double-booking
   - Fair spread across the week
4) Download Excel with **Timetables**, **Faculty Summary**, **Classroom Usage**.
