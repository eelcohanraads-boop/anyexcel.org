# 22 Student enrolment import

Rhine Valley Music Academy enrols 20 pupils of a partner school. Its student system only takes the academy template, in which every column is required.

Sources:

- A (xlsx): name as "Last, First", date of birth as dd.mm.yyyy text, ZIP as a number, level as 1/2/3, sex in words.
- B (csv, semicolon, form responses): split names, ISO date of birth, w/m/d, consent as 1/0, lower-case course.

Mapping for source A:

| Target column | Source A column | Conversion |
|---|---|---|
| First name, Last name | Student | split "Last, First" on the comma |
| Date of birth | Born | text dd.mm.yyyy to date, shown as d mmm yyyy |
| Gender | Sex | female = F, male = M, diverse = X |
| Postcode | ZIP | pad to 5 digits, text (1067 to 01067) |
| City | Town | copy |
| Course | Instrument | copy; must match the list |
| Level | Level | 1 = Beginner, 2 = Intermediate, 3 = Advanced |
| Start date | Start | copy date; target format d mmm yyyy |
| Guardian name, Guardian email | Parent, Parent e-mail | copy |
| Emergency phone | (not in source) | leave empty |
| Photo consent | Photos OK | yes = Yes, no = No |

Traps:

- Postcodes of Dresden, Leipzig and Halle start with 0 and have 4 digits in source A.
- The level numbers have no literal match in the dropdown.
- Fee paid looks like a yes/no consent column but is not asked for.

Required column not in any source: Emergency phone. The expected file leaves it empty; a tool should flag it.
