# NCCVT SkillWorks

Math, ELA, Social Studies, and SAT practice for New Castle County Vocational-Technical School District courses.

- `index.html` is the student app and the SkillWorks welcome page.
- `dashboard.html` is the Class Dashboard for teachers and staff.
- `beta/` is the test site. It has its own separate data and is for trying changes before they reach everyone.
- `gas/` is the SkillWorks server (Google Apps Script). Changes to it deploy automatically.

Students and teachers sign in with their school Google accounts. Progress is saved in the browser and on the SkillWorks server, which keeps class lists and student progress in a Google Sheet owned by the district SkillWorks account. Teachers see work only from students in their classes; administrators see the whole school.

The earlier version, which saved everything in each person's own Google Drive, is kept in this repository's history.
