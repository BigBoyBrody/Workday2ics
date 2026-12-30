# workday2ics

Convert your WPI Workday course schedule (Excel) into an ICS calendar file for Google Calendar, Outlook, and other calendar apps.

Unofficial. Not affiliated with or endorsed by WPI or Workday.

Built for WPI Students, by WPI students

### Precaution
Check [Limitations](#limitations) before using

## Features

* Creates recurring events for each course in your schedule
* Built around WPI's term system
* Doesn't duplicate double-counted courses
* Handles the 2026-2027 and 2027-2028 school year schedules
* Files and schedules are never uploaded to a server, they remain on the users computer/browser 

## How to use

1. Download the latest .exe from [releases](https://github.com/BigBoyBrody/Workday2ics/releases)
2. Export and download your course schedule in Workday (as an Excel file) [_(Further Instructions below)_](https://github.com/BigBoyBrody/Workday2ics#getting-workday-schedule)
3. Run the .exe and follow its instructions by selecting the Excel file you just downloaded
4. Go to your favorite calendar app that accepts .ics files and import it to your calendar **(As a precaution create a new blank calendar and import that ICS into that calendar for easy removal)**
5. Enjoy the time saved from not manually putting in each class

## Getting Workday Schedule

Click Student from Workday home
<img width="2437" height="857" alt="WorkdayExcelPart1" src="https://github.com/user-attachments/assets/59f1b61c-bf90-42a0-bd92-0397baaaf497" />

Click Academics hub
<img width="2296" height="923" alt="WorkdayExcelPart2" src="https://github.com/user-attachments/assets/a5de80bb-821b-473f-86ef-f15b7ac0fa1c" />

Click Registered Courses or Current Courses
<img width="2182" height="811" alt="WorkdayExcelPart3" src="https://github.com/user-attachments/assets/40991cf0-55c9-46ec-8f67-c9b71091c5a4" />

Click Export to Excel
<img width="2448" height="945" alt="WorkdayExcelPart4" src="https://github.com/user-attachments/assets/51654ce9-fbc5-4867-8808-352894499f13" />

Download and remember that file path

## Limitations

* Only tested with WPI Workday exports
* Check your calendar schedule against Workday after importing
* .exe only works on Windows devices
* May get windows security warning upon running the .exe _(Click More info, then Run anyway)_
* Summer courses are not handled
* Skips adding a class if it is async or there is no meeting period

## Todo
- [ ] Have pyodide run faster
- [ ] Add instructions page to help users
- [ ] Make site look better
- [ ] Show limitations on site
- [ ] deprecate releases


