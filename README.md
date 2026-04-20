# VTU Internship Diary Filler

Playwright automation for filling internship diary entries on the VTU Internyet portal.

This script:
- attaches to an already logged-in Chrome session
- reads rows pasted into the script
- skips dates already visible on the diary entries page
- creates entries date by date
- can auto-generate `Work Summary` and `Learnings / Outcomes`
- can also use custom `Work Summary`, `Learnings`, `Hours`, and `Skills` from pasted data

## What You Must Change

Open `internship_diary_playwright.js` and update:

### 1. `CONFIG.internshipName`
Set this to the exact internship name shown in the portal.

Example:
```js
internshipName: 'Your Internship Name Here'
```

### 2. `CONFIG.lastFilledDate`
Set this to the last diary date that is already filled in the portal.

Example:
```js
lastFilledDate: '2026-04-10'
```

The script starts from the next date.

### 3. `CONFIG.hoursWorked`
This is the default hours value used when a pasted row does not provide its own hours.

Example:
```js
hoursWorked: '8'
```

### 4. `CONFIG.skills`
This is the default skills list used when a pasted row does not provide its own skills.

Example:
```js
skills: ['HTML', 'CSS', 'JavaScript', 'React']
```

### 5. `CONFIG.saveEntries`
- `true`: actually saves entries
- `false`: dry run only

Example:
```js
saveEntries: true
```

### 6. `PASTED_LOG_DATA`
Replace the sample rows with your own rows copied from:
- Excel
- Google Sheets
- any chat that preserves tab-separated rows

## What You Do Not Need To Change

Usually you can leave these as-is:
- `debugEndpoint`
- `entriesUrl`
- `processOnlyOneEntry`
- `skipSundays`
- `skipCompletedRows`

Change them only if you know you need different behavior.

## Data Format

Paste rows into `PASTED_LOG_DATA`.

### Minimum required columns
The script needs these columns by position:

1. `Date`
2. any value
3. any value
4. any value
5. any value
6. `Project Name`
7. `Task Done`

### Optional columns
8. `Status`
9. `Hours Worked`
10. `Custom Work Summary`
11. `Custom Learnings / Outcomes`
12. `Skills` as comma-separated values

## How the Script Uses Your Data

### Auto-generated mode
If you only provide:
- `Date`
- `Project Name`
- `Task Done`

then the script will:
- generate `Work Summary` from `Project Name + Task Done`
- generate `Learnings / Outcomes` from `Project Name + Task Done`
- use `CONFIG.hoursWorked`
- use `CONFIG.skills`

### Custom override mode
If you also provide:
- `Hours Worked`
- `Custom Work Summary`
- `Custom Learnings / Outcomes`
- `Skills`

then the script will use those values directly for that row.

## Example Rows

### Basic row
```text
11 Apr 2026	Saturday	08:00	16:00	8 hrs	Designing Color Theme Page	Developed the Color Theme Page
```

This will:
- use the row date
- auto-generate summary
- auto-generate learnings
- use default hours from `CONFIG.hoursWorked`
- use default skills from `CONFIG.skills`

### Full custom row
```text
11 Apr 2026	Saturday	08:00	16:00	8 hrs	Designing Color Theme Page	Developed the Color Theme Page	In Process	7.5	Completed the Color Theme page implementation and refined the UI behavior for theme switching.	Improved understanding of theme management, UI consistency, and frontend state handling.	HTML, CSS, JavaScript, React
```

This will:
- use `7.5` as hours
- use the custom work summary exactly as pasted
- use the custom learnings exactly as pasted
- use the custom skills list exactly as pasted

## Setup

### 1. Install Node.js
Install Node.js from the official website.

### 2. Install dependencies
In the project folder run:

```powershell
npm install
```

### 3. Start Chrome in debug mode
Windows example:

```powershell
& "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="C:\temp\diary-debug-profile"
```

### 4. Log into the portal manually
Open the VTU portal in that Chrome window and log in yourself.

### 5. Open the diary entries page
Go to the `Internship Diary Entries` page before running the script.

## Run

```powershell
node internship_diary_playwright.js
```

Or:

```powershell
npm start
```

## Recommended First Test

Set this first:

```js
processOnlyOneEntry: true,
saveEntries: false,
```

That gives you one dry run without saving.

Then switch to:

```js
processOnlyOneEntry: false,
saveEntries: true,
```

for full automation.

## Current Script Behavior

The script:
1. opens the diary entries page
2. checks whether a date already exists in the list
3. skips the date if already present
4. clicks `Create`
5. selects internship
6. selects diary date
7. continues to the form
8. fills summary, hours, learnings, and skills
9. saves the entry
10. repeats until the pending dates are finished

## Important Notes

- This script is built for the VTU Internyet portal UI.
- If the portal structure changes, selectors may need updates.
- The script assumes Chrome is already logged in.
- It does not handle login automatically.
- It skips dates already visible on the diary entries page to avoid duplicate entries.
