const { chromium } = require('playwright');

/*
========================================
Internship Diary Automation
========================================

How to use:
1. Install Node.js.
2. In this folder, run: npm install playwright
3. Start Chrome with remote debugging:
   "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe" --remote-debugging-port=9222 --user-data-dir="C:\\temp\\diary-debug-profile"
4. Log into the portal manually in that Chrome window.
5. Open the Internship Diary Entries page manually.
6. Update the CONFIG section below.
7. Paste diary rows into PASTED_LOG_DATA from Excel, Google Sheets, or any chat.
8. Run: node internship_diary_playwright.js

Expected pasted row format:
11 Apr 2026<TAB>Saturday<TAB>08:00<TAB>16:00<TAB>8 hrs<TAB>Project Name<TAB>Task Done<TAB>Status<TAB>Hours<TAB>Custom Work Summary<TAB>Custom Learnings<TAB>HTML, CSS, JavaScript

Only Date, Project Name, and Task Done are required by the script.
Everything after Task Done is optional.
*/

// ========================
// CONFIG
// ========================
const CONFIG = {
  debugEndpoint: 'http://127.0.0.1:9222',
  entriesUrl: 'https://vtu.internyet.in/dashboard/student/diary-entries',
  internshipName: 'REPLACE WITH INTERNSHIP NAME',
  lastFilledDate: '2026-04-10',
  hoursWorked: '8',
  saveEntries: true,
  processOnlyOneEntry: false,
  skipSundays: false,
  skipCompletedRows: false,
  skills: ['HTML', 'CSS', 'JavaScript', 'React', 'Android Studio', 'UX Design'],
};

// Paste rows copied from Excel / Sheets / chat here.
const PASTED_LOG_DATA = `
11 Apr 2026	Saturday	08:00	16:00	8 hrs	Project Name	Task Done	In Process	8	Custom work summary (optional)	Custom learnings (optional)	HTML, CSS, JavaScript
`.trim();

const SUMMARY_PATTERNS = [
  'Worked on {project}, focusing on {task}. Implemented the required updates using {tools} and validated the changes within the current workflow.',
  'Contributed to {project} by handling {task}. Applied {tools} to refine the implementation and improve the overall user-facing experience.',
  'Executed development tasks for {project}, specifically {task}. Used {tools} to complete the changes and align the feature with the project requirements.',
  "Supported the progress of {project} through {task}. Leveraged {tools} to implement, review, and stabilize the day's deliverables.",
];

const LEARNING_PATTERNS = [
  'Improved understanding of {concepts} while working with {tools}. Gained practical exposure to implementation, debugging, and UI refinement.',
  'Strengthened knowledge of {concepts} through hands-on work in {tools}. Learned how to approach feature updates with better structure and consistency.',
  'Developed practical skills in {concepts} by using {tools}. Built confidence in executing tasks, validating changes, and maintaining code quality.',
  'Learned key concepts related to {concepts} while applying {tools}. Enhanced problem-solving and implementation accuracy during the task.',
];

function log(message) {
  console.log(message);
}

function normalizeSpace(value) {
  return String(value || '').replace(/\s+/g, ' ').trim();
}

function parseIsoDate(value) {
  const [year, month, day] = value.split('-').map(Number);
  return new Date(year, month - 1, day);
}

function parseDisplayDate(value) {
  const [dayText, monthText, yearText] = value.trim().split(/\s+/);
  const monthMap = {
    Jan: 0,
    Feb: 1,
    Mar: 2,
    Apr: 3,
    May: 4,
    Jun: 5,
    Jul: 6,
    Aug: 7,
    Sep: 8,
    Oct: 9,
    Nov: 10,
    Dec: 11,
  };
  return new Date(Number(yearText), monthMap[monthText], Number(dayText));
}

function formatIsoDate(d) {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

function humanizeTask(taskText) {
  const cleaned = normalizeSpace(taskText).replace(/\.$/, '');
  const replacements = {
    'made small changes in the frontend': 'implementing targeted frontend refinements',
    'developed the color theme page': 'developing the Color Theme page',
    'designed the color theme page in figma': 'designing the Color Theme page in Figma',
    'how to implement razor pay to app': 'researching and planning Razorpay integration for the application',
  };

  const lowered = cleaned.toLowerCase();
  for (const [source, target] of Object.entries(replacements)) {
    if (lowered.includes(source)) {
      return target;
    }
  }

  return cleaned ? cleaned[0].toLowerCase() + cleaned.slice(1) : 'executing assigned development tasks';
}

function detectTools(taskText) {
  const lowered = taskText.toLowerCase();
  const tools = [];
  const keywordMap = {
    figma: 'Figma',
    react: 'React',
    frontend: 'frontend components',
    ui: 'UI components',
    color: 'design tokens and styling',
    billing: 'web application modules',
    razor: 'Razorpay integration',
    payment: 'payment workflow integration',
    android: 'Android Studio',
  };

  for (const [keyword, label] of Object.entries(keywordMap)) {
    if (lowered.includes(keyword) && !tools.includes(label)) {
      tools.push(label);
    }
  }

  return tools.length ? tools.slice(0, 3).join(', ') : 'modern web development tools';
}

function detectConcepts(taskText) {
  const lowered = taskText.toLowerCase();
  const concepts = [];
  const conceptMap = {
    color: 'UI consistency and visual design implementation',
    figma: 'design-to-development workflow',
    frontend: 'frontend enhancement practices',
    react: 'component-based UI development',
    billing: 'feature refinement in business applications',
    razor: 'payment gateway integration concepts',
    payment: 'payment flow implementation',
    changes: 'incremental feature improvement',
  };

  for (const [keyword, label] of Object.entries(conceptMap)) {
    if (lowered.includes(keyword) && !concepts.includes(label)) {
      concepts.push(label);
    }
  }

  return concepts.length ? concepts.slice(0, 2).join(', ') : 'feature implementation and debugging practices';
}

function generateWorkSummary(row, index) {
  const template = SUMMARY_PATTERNS[index % SUMMARY_PATTERNS.length];
  return template
    .replace('{project}', row.project || 'the assigned internship project')
    .replace('{task}', humanizeTask(row.taskDone || row.rawText))
    .replace('{tools}', detectTools(row.rawText));
}

function generateLearnings(row, index) {
  const template = LEARNING_PATTERNS[index % LEARNING_PATTERNS.length];
  return template
    .replace('{concepts}', detectConcepts(row.rawText))
    .replace('{tools}', detectTools(row.rawText));
}

function parseSkills(value) {
  return String(value || '')
    .split(',')
    .map((skill) => normalizeSpace(skill))
    .filter(Boolean);
}

function loadRows(rawData) {
  const result = new Map();
  for (const rawLine of rawData.split(/\r?\n/)) {
    const parts = rawLine.split('\t').map((part) => part.trim());
    if (!parts[0]) continue;

    const parsedDate = parseDisplayDate(parts[0]);
    const project = parts[5] || '';
    const taskDone = parts[6] || '';
    const status = parts[7] || '';
    const hoursWorked = parts[8] || '';
    const customWorkSummary = parts[9] || '';
    const customLearnings = parts[10] || '';
    const customSkills = parseSkills(parts[11] || '');

    if (!project && !taskDone) continue;

    result.set(formatIsoDate(parsedDate), {
      entryDate: parsedDate,
      project,
      taskDone,
      rawText: normalizeSpace(`${project} ${taskDone}`),
      status,
      hoursWorked,
      customWorkSummary,
      customLearnings,
      customSkills,
    });
  }
  return result;
}

function getValidDates(lastFilledDate) {
  const dates = [];
  const current = parseIsoDate(lastFilledDate);
  current.setDate(current.getDate() + 1);

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  while (current <= today) {
    if (!CONFIG.skipSundays || current.getDay() !== 0) {
      dates.push(new Date(current));
    }
    current.setDate(current.getDate() + 1);
  }
  return dates;
}

function buildDatePatterns(targetDate) {
  const yyyy = targetDate.getFullYear();
  const mm = String(targetDate.getMonth() + 1).padStart(2, '0');
  const dd = String(targetDate.getDate()).padStart(2, '0');
  const monthShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][targetDate.getMonth()];
  const monthFull = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December',
  ][targetDate.getMonth()];
  const dayNumber = targetDate.getDate();

  return [
    `${yyyy}-${mm}-${dd}`,
    `${dd}/${mm}/${yyyy}`,
    `${dd}-${mm}-${yyyy}`,
    `${dd} ${monthShort} ${yyyy}`,
    `${dayNumber} ${monthShort} ${yyyy}`,
    `${dd} ${monthFull} ${yyyy}`,
    `${dayNumber} ${monthFull} ${yyyy}`,
  ];
}

function buildDayAriaLabel(targetDate) {
  const weekday = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][targetDate.getDay()];
  const month = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December',
  ][targetDate.getMonth()];
  const day = targetDate.getDate();
  const year = targetDate.getFullYear();

  let suffix = 'th';
  if (day % 10 === 1 && day % 100 !== 11) suffix = 'st';
  if (day % 10 === 2 && day % 100 !== 12) suffix = 'nd';
  if (day % 10 === 3 && day % 100 !== 13) suffix = 'rd';

  return `${weekday}, ${month} ${day}${suffix}, ${year}`;
}

async function connectPage() {
  const browser = await chromium.connectOverCDP(CONFIG.debugEndpoint);
  let page = null;

  for (const context of browser.contexts()) {
    for (const candidate of context.pages()) {
      if (candidate.url().includes('vtu.internyet.in')) {
        page = candidate;
        break;
      }
    }
  }

  if (!page) {
    throw new Error('No VTU portal tab found. Open the portal in the debug Chrome window first.');
  }

  await page.bringToFront();
  return { browser, page };
}

async function ensureEntriesPage(page) {
  await page.goto(CONFIG.entriesUrl, { waitUntil: 'domcontentloaded', timeout: 30000 });
  await page.waitForTimeout(1500);
}

async function entryExistsForDate(page, targetDate) {
  const bodyText = await page.locator('body').innerText();
  return buildDatePatterns(targetDate).some((pattern) => bodyText.includes(pattern));
}

async function clickCreate(page) {
  await page.locator('button, a, [role="button"]').filter({ hasText: /create/i }).first().click({ timeout: 10000 });
  await page.waitForURL(/student-diary/, { timeout: 10000 });
  await page.waitForTimeout(1000);
  log('Clicked Create');
}

async function selectInternship(page) {
  await page.locator('button[role="combobox"]').first().click({ timeout: 10000 });
  await page.locator('[role="option"]').filter({ hasText: new RegExp(CONFIG.internshipName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').split('\\u2014').join('|')) }).first().click({ timeout: 10000 });
  await page.waitForTimeout(250);
  log(`Selected ${CONFIG.internshipName}`);
}

async function pickDiaryDate(page, targetDate) {
  await page.locator('button').filter({ hasText: /pick a date/i }).first().click({ timeout: 10000 });
  const dialog = page.locator('[role="dialog"]').first();
  await dialog.waitFor({ state: 'visible', timeout: 10000 });

  const dialogSelects = dialog.locator('select');
  await dialogSelects.nth(0).selectOption(String(targetDate.getMonth()));
  await dialogSelects.nth(1).selectOption(String(targetDate.getFullYear()));

  const ariaLabel = buildDayAriaLabel(targetDate);
  const clicked = await page.evaluate((targetAria) => {
    const button = Array.from(document.querySelectorAll('button')).find((candidate) => candidate.getAttribute('aria-label') === targetAria);
    if (!button) return false;
    button.click();
    return true;
  }, ariaLabel);

  if (!clicked) {
    throw new Error(`Could not select date button: ${ariaLabel}`);
  }

  await page.waitForTimeout(300);
  log(`Selected date ${formatIsoDate(targetDate)}`);
}

async function continueToDetails(page) {
  const continueButton = page.getByRole('button', { name: /^continue$/i });
  if (await continueButton.isDisabled()) {
    throw new Error('Continue button is disabled after selecting internship and date.');
  }
  await continueButton.click({ timeout: 10000 });
  await page.waitForURL(/create-diary-entry/, { timeout: 10000 });
  await page.waitForTimeout(1000);
  log('Opened diary entry details form');
}

async function fillSkills(page, skills) {
  const input = page.locator('#react-select-2-input');
  for (const skill of skills) {
    await input.fill(skill);
    await page.waitForTimeout(200);
    await input.press('Enter');
    await page.waitForTimeout(100);
    log(`Selected skill: ${skill}`);
  }
}

async function fillForm(page, row, index) {
  const workSummary = row.customWorkSummary || generateWorkSummary(row, index);
  const learnings = row.customLearnings || generateLearnings(row, index);
  const hoursWorked = row.hoursWorked || CONFIG.hoursWorked;
  const skills = row.customSkills.length ? row.customSkills : CONFIG.skills;

  await page.locator('textarea[name="description"]').fill(workSummary);
  log('Filled Work Summary');

  await page.locator('input[type="number"]').fill(hoursWorked);
  log('Filled Hours Worked');

  await page.locator('textarea[name="learnings"]').fill(learnings);
  log('Filled Learnings / Outcomes');

  await fillSkills(page, skills);
}

async function saveForm(page) {
  if (!CONFIG.saveEntries) {
    log('Dry run mode: skipping Save click.');
    return;
  }

  await page.getByRole('button', { name: /^save$/i }).click({ timeout: 10000 });
  await page.waitForTimeout(2500);
  log('Saved successfully');
}

async function retryOnce(action, context) {
  for (let attempt = 1; attempt <= 2; attempt += 1) {
    try {
      await action();
      return true;
    } catch (error) {
      log(`${context} failed on attempt ${attempt}: ${error.message}`);
      if (attempt === 2) return false;
    }
  }
  return false;
}

function validateConfig() {
  if (!CONFIG.internshipName || CONFIG.internshipName === 'REPLACE WITH INTERNSHIP NAME') {
    throw new Error('Update CONFIG.internshipName before running the script.');
  }
  if (!PASTED_LOG_DATA || PASTED_LOG_DATA.includes('Project Name\tTask Done')) {
    throw new Error('Replace the sample PASTED_LOG_DATA with real rows before running the script.');
  }
}

async function main() {
  validateConfig();

  const rows = loadRows(PASTED_LOG_DATA);
  let datesToProcess = getValidDates(CONFIG.lastFilledDate)
    .map(formatIsoDate)
    .filter((entryDate) => rows.has(entryDate))
    .filter((entryDate) => !CONFIG.skipCompletedRows || rows.get(entryDate).status.toLowerCase() !== 'completed');

  if (CONFIG.processOnlyOneEntry) {
    datesToProcess = datesToProcess.slice(0, 1);
  }

  if (!datesToProcess.length) {
    log('No pending diary dates found to process.');
    return;
  }

  const { browser, page } = await connectPage();
  try {
    log('Browser ready. Attached to the live portal session.');

    for (let index = 0; index < datesToProcess.length; index += 1) {
      const entryDateIso = datesToProcess[index];
      const row = rows.get(entryDateIso);
      const targetDate = row.entryDate;

      await ensureEntriesPage(page);

      if (await entryExistsForDate(page, targetDate)) {
        log(`Skipping ${entryDateIso} because an existing diary row is already visible on the entries page.`);
        continue;
      }

      log(`Filling entry for ${entryDateIso}`);

      const success = await retryOnce(async () => {
        await clickCreate(page);
        await selectInternship(page);
        await pickDiaryDate(page, targetDate);
        await continueToDetails(page);
        await fillForm(page, row, index);
        await saveForm(page);
      }, `Entry for ${entryDateIso}`);

      if (!success) {
        log(`Skipping ${entryDateIso} after retry failure`);
      }
    }
  } finally {
    await browser.close();
  }
}

main().catch((error) => {
  console.error(error.message || error);
  process.exit(1);
});
