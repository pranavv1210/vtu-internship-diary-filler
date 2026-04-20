from __future__ import annotations

import random
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Callable, Dict, Iterable, List, Optional

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver import ChromeOptions
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


# =========================
# Configurable Variables
# =========================
EXCEL_FILE_PATH = r"c:\Users\Pranav\Desktop\automation\internship_logs.xlsx"
LAST_FILLED_DATE = "2026-04-10"
INTERNSHIP_NAME = "Data Scientist Intern \u2014 Plum Berry"
SKILLS = ["HTML", "CSS", "JavaScript", "React", "Android Studio", "UX Design"]
HOURS_WORKED = "8"
USE_PASTED_DATA = True
PROCESS_ONLY_ONE_ENTRY = True

PASTED_LOG_DATA = """
11 Apr 2026	Saturday	08:00	16:00	8 hrs	Designing Color Theme Page	Developed the Color Theme Page	In Process
12 Apr 2026	Sunday						
13 Apr 2026	Monday	07:00	15:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	Completed
14 Apr 2026	Tuesday	09:30	17:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	In Process
15 Apr 2026	Wednesday	09:00	17:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	In Process
16 Apr 2026	Thursday	08:00	16:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	In Process
17 Apr 2026	Friday	07:00	15:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	In Process
18 Apr 2026	Saturday	07:00	15:00	8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	Completed
19 Apr 2026	Sunday						
20 Apr 2026	Monday	08:00		-8 hrs	Working on version 2 of Billing Software	Made small changes in the frontend of the Billing Software	Completed
""".strip()

# If you already opened Chrome with remote debugging enabled and are logged in,
# the script will attach to that session instead of launching a new browser.
USE_EXISTING_CHROME_SESSION = True
CHROME_DEBUGGER_ADDRESS = "127.0.0.1:9222"

# Optional if you want Selenium to launch Chrome itself.
CHROMEDRIVER_PATH: Optional[str] = None

# Wait tuning
DEFAULT_WAIT_SECONDS = 20
SHORT_DELAY_SECONDS = 0.6
UI_STABILITY_DELAY_SECONDS = 0.4
DEMO_MODE = False
ACTION_DELAY_SECONDS = 0.1


@dataclass(frozen=True)
class DiaryRow:
    entry_date: date
    project: str
    task_done: str
    raw_text: str
    status: str = ""


SELECTORS: Dict[str, List[str]] = {
    "create_button": [
        "//button[contains(normalize-space(.), 'Create')]",
        "//button[normalize-space()='Create']",
        "//a[contains(normalize-space(.), 'Create')]",
        "//*[self::button or self::a or @role='button'][contains(normalize-space(.), 'Create')]",
        "//span[normalize-space()='Create']/ancestor::button[1]",
        "[data-testid='create-button']",
    ],
    "internship_dropdown": [
        "//label[contains(., 'Internship')]/following::*[@role='combobox'][1]",
        "//input[@placeholder='Select internship']",
        "[data-testid='internship-select']",
    ],
    "date_input": [
        "//input[@placeholder='Pick a Date']",
        "//label[contains(., 'Date')]/following::input[1]",
        "//input[contains(@placeholder, 'date') or contains(@placeholder, 'Date')]",
        "[data-testid='date-picker'] input",
    ],
    "continue_button": [
        "//button[normalize-space()='Continue']",
        "//span[normalize-space()='Continue']/ancestor::button[1]",
        "[data-testid='continue-button']",
    ],
    "work_summary": [
        "//label[contains(., 'Work Summary')]/following::textarea[1]",
        "//textarea[contains(@placeholder, 'Work Summary')]",
        "[name='workSummary']",
    ],
    "hours_worked": [
        "//label[contains(., 'Hours Worked')]/following::input[1]",
        "//input[contains(@placeholder, 'Hours')]",
        "[name='hoursWorked']",
    ],
    "learnings": [
        "//label[contains(., 'Learnings') or contains(., 'Outcomes')]/following::textarea[1]",
        "//textarea[contains(@placeholder, 'Learning') or contains(@placeholder, 'Outcome')]",
        "[name='learnings']",
    ],
    "skills_dropdown": [
        "//label[contains(., 'Skills')]/following::*[@role='combobox'][1]",
        "//input[contains(@placeholder, 'Skill')]/ancestor::*[@role='combobox'][1]",
        "[data-testid='skills-select']",
    ],
    "skills_search_input": [
        "//input[@role='combobox']",
        "//div[contains(@class, 'select')]//input",
        "input[type='text']",
    ],
    "save_button": [
        "//button[normalize-space()='Save']",
        "//span[normalize-space()='Save']/ancestor::button[1]",
        "[data-testid='save-button']",
    ],
    "success_toast": [
        "//*[contains(text(), 'Saved successfully')]",
        "//*[contains(text(), 'successfully saved')]",
        "//*[contains(@class, 'toast') and contains(., 'success')]",
    ],
}


SUMMARY_PATTERNS = [
    "Worked on {project}, focusing on {task}. Implemented the required updates using {tools} and validated the changes within the current workflow.",
    "Contributed to {project} by handling {task}. Applied {tools} to refine the implementation and improve the overall user-facing experience.",
    "Executed development tasks for {project}, specifically {task}. Used {tools} to complete the changes and align the feature with the project requirements.",
    "Supported the progress of {project} through {task}. Leveraged {tools} to implement, review, and stabilize the day's deliverables.",
]

LEARNING_PATTERNS = [
    "Improved understanding of {concepts} while working with {tools}. Gained practical exposure to implementation, debugging, and UI refinement.",
    "Strengthened knowledge of {concepts} through hands-on work in {tools}. Learned how to approach feature updates with better structure and consistency.",
    "Developed practical skills in {concepts} by using {tools}. Built confidence in executing tasks, validating changes, and maintaining code quality.",
    "Learned key concepts related to {concepts} while applying {tools}. Enhanced problem-solving and implementation accuracy during the task.",
]


def log(message: str) -> None:
    print(message, flush=True)


def parse_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def random_pause(min_seconds: float = 0.2, max_seconds: float = 0.8) -> None:
    time.sleep(random.uniform(min_seconds, max_seconds))


def visible_pause(seconds: Optional[float] = None) -> None:
    delay = ACTION_DELAY_SECONDS if seconds is None else seconds
    if DEMO_MODE and delay > 0:
        time.sleep(delay)


def sanitize_text(value: object) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()


def normalize_space(value: str) -> str:
    return " ".join(value.split())


def infer_column(df: pd.DataFrame, candidates: Iterable[str]) -> Optional[str]:
    normalized_columns = {column.lower().strip(): column for column in df.columns}
    for candidate in candidates:
        direct_match = normalized_columns.get(candidate.lower().strip())
        if direct_match:
            return direct_match

    for column in df.columns:
        lowered = column.lower().strip()
        if any(candidate.lower().strip() in lowered for candidate in candidates):
            return column
    return None


def load_excel_rows(file_path: str) -> Dict[date, DiaryRow]:
    df = pd.read_excel(file_path)
    date_col = infer_column(df, ["date"])
    project_col = infer_column(df, ["project", "module", "feature", "work area"])
    task_col = infer_column(df, ["work description", "task done", "task", "description"])

    if not date_col or not task_col:
        raise ValueError(
            "Excel must contain a date column and a task/work description column."
        )

    data: Dict[date, DiaryRow] = {}
    for _, row in df.iterrows():
        raw_date = row[date_col]
        if pd.isna(raw_date):
            continue

        parsed_date = pd.to_datetime(raw_date).date()
        project = sanitize_text(row[project_col]) if project_col else ""
        task_done = sanitize_text(row[task_col])
        combined = normalize_space(f"{project} {task_done}".strip())

        if not task_done and not project:
            continue

        data[parsed_date] = DiaryRow(
            entry_date=parsed_date,
            project=project,
            task_done=task_done,
            raw_text=combined,
        )

    return data


def load_pasted_rows(raw_data: str) -> Dict[date, DiaryRow]:
    data: Dict[date, DiaryRow] = {}

    for raw_line in raw_data.splitlines():
        line = raw_line.rstrip()
        if not line:
            continue

        parts = [part.strip() for part in line.split("\t")]
        if not parts:
            continue

        parsed_date = datetime.strptime(parts[0], "%d %b %Y").date()
        project = parts[5] if len(parts) > 5 else ""
        task_done = parts[6] if len(parts) > 6 else ""
        status = parts[7] if len(parts) > 7 else ""
        combined = normalize_space(f"{project} {task_done}".strip())

        if not project and not task_done:
            continue

        data[parsed_date] = DiaryRow(
            entry_date=parsed_date,
            project=project,
            task_done=task_done,
            raw_text=combined,
            status=status,
        )

    return data


def get_valid_dates(last_filled_date: str, end_date: Optional[date] = None) -> List[date]:
    start = parse_date(last_filled_date) + timedelta(days=1)
    end = end_date or date.today()
    valid_dates: List[date] = []

    current = start
    while current <= end:
        if current.weekday() != 6:
            valid_dates.append(current)
        current += timedelta(days=1)
    return valid_dates


def detect_tools(task_text: str) -> str:
    lowered = task_text.lower()
    tools: List[str] = []

    keyword_map = {
        "figma": "Figma",
        "react": "React",
        "frontend": "frontend components",
        "ui": "UI components",
        "color": "design tokens and styling",
        "billing": "web application modules",
        "razor": "Razorpay integration",
        "payment": "payment workflow integration",
        "android": "Android Studio",
    }

    for keyword, label in keyword_map.items():
        if keyword in lowered and label not in tools:
            tools.append(label)

    if not tools:
        tools = ["modern web development tools"]

    return ", ".join(tools[:3])


def detect_concepts(task_text: str) -> str:
    lowered = task_text.lower()
    concepts: List[str] = []

    concept_map = {
        "color": "UI consistency and visual design implementation",
        "figma": "design-to-development workflow",
        "frontend": "frontend enhancement practices",
        "react": "component-based UI development",
        "billing": "feature refinement in business applications",
        "razor": "payment gateway integration concepts",
        "payment": "payment flow implementation",
        "changes": "incremental feature improvement",
    }

    for keyword, concept in concept_map.items():
        if keyword in lowered and concept not in concepts:
            concepts.append(concept)

    if not concepts:
        concepts = ["feature implementation and debugging practices"]

    return ", ".join(concepts[:2])


def humanize_task(task_text: str) -> str:
    cleaned = normalize_space(task_text).rstrip(".")
    replacements = {
        "made small changes in the frontend of the billing software": "implementing targeted frontend refinements in the billing software",
        "new bill page color changes": "updating the New Bill page styling and color behavior",
        "how to implement razor pay to app": "researching and planning Razorpay integration for the application",
        "designed the color theme page in figma": "designing the color theme page in Figma",
        "developed the color theme page": "developing the Color Theme page",
    }

    lowered = cleaned.lower()
    for source, target in replacements.items():
        if source in lowered:
            return target

    if cleaned:
        return cleaned[0].lower() + cleaned[1:]
    return "executing assigned development tasks"


def generate_work_summary(row: DiaryRow, index: int) -> str:
    project = row.project or "the assigned internship project"
    task = humanize_task(row.task_done or row.raw_text)
    tools = detect_tools(row.raw_text)
    template = SUMMARY_PATTERNS[index % len(SUMMARY_PATTERNS)]
    summary = template.format(project=project, task=task, tools=tools)
    return normalize_space(summary)


def generate_learnings(row: DiaryRow, index: int) -> str:
    tools = detect_tools(row.raw_text)
    concepts = detect_concepts(row.raw_text)
    template = LEARNING_PATTERNS[index % len(LEARNING_PATTERNS)]
    learning = template.format(concepts=concepts, tools=tools)
    return normalize_space(learning)


def build_driver() -> WebDriver:
    options = ChromeOptions()
    options.add_argument("--start-maximized")

    if USE_EXISTING_CHROME_SESSION:
        options.debugger_address = CHROME_DEBUGGER_ADDRESS
        return webdriver.Chrome(options=options)

    service = Service(CHROMEDRIVER_PATH) if CHROMEDRIVER_PATH else Service()
    return webdriver.Chrome(service=service, options=options)


def wait_for_document_ready(driver: WebDriver, timeout: int = DEFAULT_WAIT_SECONDS) -> None:
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )


def is_xpath(selector: str) -> bool:
    return selector.startswith("//")


def wait_for_element(
    driver: WebDriver,
    selectors: List[str],
    condition: Callable,
    timeout: int = DEFAULT_WAIT_SECONDS,
):
    last_error: Optional[Exception] = None
    for selector in selectors:
        by = By.XPATH if is_xpath(selector) else By.CSS_SELECTOR
        try:
            return WebDriverWait(driver, timeout).until(condition((by, selector)))
        except Exception as exc:  # noqa: BLE001
            last_error = exc
    if last_error:
        raise TimeoutException(
            f"Unable to locate element with selectors: {selectors}"
        ) from last_error
    raise TimeoutException("No selectors were provided.")


def focus_browser(driver: WebDriver) -> None:
    driver.switch_to.window(driver.current_window_handle)
    driver.maximize_window()
    driver.execute_script("window.focus();")


def highlight_element(driver: WebDriver, element, color: str = "#ff7a18") -> None:
    original_style = element.get_attribute("style") or ""
    highlight_style = (
        f"{original_style}; outline: 3px solid {color}; "
        "outline-offset: 2px; background-color: rgba(255, 235, 59, 0.12);"
    )
    driver.execute_script("arguments[0].setAttribute('style', arguments[1]);", element, highlight_style)
    visible_pause(0.6)
    driver.execute_script("arguments[0].setAttribute('style', arguments[1]);", element, original_style)


def click_element(driver: WebDriver, selectors: List[str], label: str) -> None:
    focus_browser(driver)
    try:
        element = wait_for_element(driver, selectors, EC.element_to_be_clickable)
    except Exception:
        if label.lower() == "create":
            element = find_clickable_by_text(driver, "Create")
        else:
            raise
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    highlight_element(driver, element, "#ff7a18")
    visible_pause()
    try:
        ActionChains(driver).move_to_element(element).pause(0.3).click().perform()
    except WebDriverException:
        driver.execute_script("arguments[0].click();", element)
    log(f"Clicked {label}")
    visible_pause(SHORT_DELAY_SECONDS)


def find_clickable_by_text(driver: WebDriver, text: str):
    script = """
    const target = arguments[0].trim().toLowerCase();
    const nodes = Array.from(document.querySelectorAll('button, a, [role="button"], input[type="button"], input[type="submit"], div, span'));
    const visible = nodes.filter((node) => {
      const rect = node.getBoundingClientRect();
      const style = window.getComputedStyle(node);
      return rect.width > 0 && rect.height > 0 && style.visibility !== 'hidden' && style.display !== 'none';
    });

    for (const node of visible) {
      const textContent = (node.innerText || node.textContent || node.value || '').replace(/\\s+/g, ' ').trim().toLowerCase();
      if (textContent === target || textContent.includes(target)) {
        return node;
      }
    }
    return null;
    """
    element = driver.execute_script(script, text)
    if element is None:
        raise TimeoutException(f"Unable to find clickable element by visible text: {text}")
    return element


def clear_and_type(
    driver: WebDriver,
    selectors: List[str],
    value: str,
    label: str,
    press_enter: bool = False,
) -> None:
    focus_browser(driver)
    element = wait_for_element(driver, selectors, EC.visibility_of_element_located)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    highlight_element(driver, element, "#2f80ed")
    visible_pause()
    element.click()
    element.send_keys(Keys.CONTROL, "a")
    element.send_keys(Keys.DELETE)
    if DEMO_MODE:
        for character in value:
            element.send_keys(character)
            time.sleep(0.01)
    else:
        element.send_keys(value)
    if press_enter:
        visible_pause(SHORT_DELAY_SECONDS)
        element.send_keys(Keys.ENTER)
    log(f"Filled {label}")
    visible_pause(SHORT_DELAY_SECONDS)


def pick_dropdown_value(driver: WebDriver, field_key: str, value: str) -> None:
    focus_browser(driver)
    element = wait_for_element(driver, SELECTORS[field_key], EC.visibility_of_element_located)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    highlight_element(driver, element, "#ff7a18")

    current_text = normalize_space(element.text or element.get_attribute("value") or "")
    if value.lower() in current_text.lower():
        log(f"{field_key} already selected: {current_text}")
        visible_pause(SHORT_DELAY_SECONDS)
        return

    try:
        ActionChains(driver).move_to_element(element).pause(0.3).click().perform()
    except WebDriverException:
        driver.execute_script("arguments[0].click();", element)
    log(f"Clicked {field_key}")
    visible_pause(SHORT_DELAY_SECONDS)

    search_input = find_optional_search_input(driver)
    if search_input is not None:
        highlight_element(driver, search_input, "#2f80ed")
        search_input.send_keys(Keys.CONTROL, "a")
        search_input.send_keys(Keys.DELETE)
        if DEMO_MODE:
            for character in value:
                search_input.send_keys(character)
                time.sleep(0.01)
        else:
            search_input.send_keys(value)

    option = find_option_by_text(driver, value)
    highlight_element(driver, option, "#27ae60")
    try:
        ActionChains(driver).move_to_element(option).pause(0.2).click().perform()
    except WebDriverException:
        driver.execute_script("arguments[0].click();", option)
    log(f"Selected {value}")
    visible_pause(SHORT_DELAY_SECONDS)


def ensure_internship_selected(driver: WebDriver, internship_name: str) -> None:
    element = wait_for_element(driver, SELECTORS["internship_dropdown"], EC.visibility_of_element_located)
    current_text = normalize_space(
        element.text
        or element.get_attribute("value")
        or element.get_attribute("aria-label")
        or driver.execute_script("return arguments[0].innerText || arguments[0].textContent || '';", element)
    )
    if internship_name.lower() in current_text.lower():
        log(f"internship already selected: {current_text}")
        return
    pick_dropdown_value(driver, "internship_dropdown", internship_name)


def find_optional_search_input(driver: WebDriver):
    for selector in SELECTORS["skills_search_input"]:
        by = By.XPATH if is_xpath(selector) else By.CSS_SELECTOR
        elements = driver.find_elements(by, selector)
        for element in elements:
            try:
                if element.is_displayed() and element.is_enabled():
                    return element
            except Exception:  # noqa: BLE001
                continue
    return None


def find_option_by_text(driver: WebDriver, value: str):
    option_xpath = (
        f"//*[(@role='option' or self::li or self::div or self::span)"
        f"[normalize-space()='{value}' or contains(normalize-space(), '{value}')]]"
    )
    try:
        return wait_for_element(driver, [option_xpath], EC.element_to_be_clickable, timeout=5)
    except Exception:
        return find_clickable_by_text(driver, value)


def find_date_input(driver: WebDriver):
    script = """
    const candidates = Array.from(document.querySelectorAll('input'));
    const visible = candidates.filter((node) => {
      const rect = node.getBoundingClientRect();
      const style = window.getComputedStyle(node);
      return rect.width > 0 && rect.height > 0 && style.visibility !== 'hidden' && style.display !== 'none';
    });

    for (const node of visible) {
      const placeholder = (node.getAttribute('placeholder') || '').trim().toLowerCase();
      const aria = (node.getAttribute('aria-label') || '').trim().toLowerCase();
      const name = (node.getAttribute('name') || '').trim().toLowerCase();
      if (
        placeholder === 'pick a date' ||
        placeholder.includes('date') ||
        aria.includes('date') ||
        name.includes('date')
      ) {
        return node;
      }
    }
    return null;
    """
    element = driver.execute_script(script)
    if element is None:
        raise TimeoutException("Unable to find the visible diary date input.")
    return element


def set_input_value_with_events(driver: WebDriver, element, value: str) -> None:
    driver.execute_script(
        """
        const input = arguments[0];
        const value = arguments[1];
        input.removeAttribute('readonly');
        input.focus();
        const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
        descriptor.set.call(input, value);
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
        input.dispatchEvent(new KeyboardEvent('keyup', { key: 'Enter', bubbles: true }));
        input.blur();
        """,
        element,
        value,
    )


def fill_skills(driver: WebDriver, skills: List[str]) -> None:
    click_element(driver, SELECTORS["skills_dropdown"], "skills dropdown")
    for skill in skills:
        search_input = wait_for_element(
            driver,
            SELECTORS["skills_search_input"],
            EC.visibility_of_element_located,
        )
        search_input.send_keys(Keys.CONTROL, "a")
        search_input.send_keys(Keys.DELETE)
        if DEMO_MODE:
            for character in skill:
                search_input.send_keys(character)
                time.sleep(0.01)
        else:
            search_input.send_keys(skill)

        option_xpath = (
            f"//*[(@role='option' or self::li or self::div)"
            f"[normalize-space()='{skill}' or contains(normalize-space(), '{skill}')]]"
        )
        option = wait_for_element(driver, [option_xpath], EC.element_to_be_clickable)
        highlight_element(driver, option, "#27ae60")
        try:
            ActionChains(driver).move_to_element(option).pause(0.2).click().perform()
        except WebDriverException:
            driver.execute_script("arguments[0].click();", option)
        log(f"Skill selected: {skill}")
        visible_pause(SHORT_DELAY_SECONDS)

    search_input = wait_for_element(
        driver,
        SELECTORS["skills_search_input"],
        EC.visibility_of_element_located,
    )
    search_input.send_keys(Keys.ESCAPE)
    visible_pause(SHORT_DELAY_SECONDS)


def set_date_value(driver: WebDriver, target_date: date) -> None:
    focus_browser(driver)
    element = find_date_input(driver)
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    highlight_element(driver, element, "#2f80ed")

    formatted_for_input = target_date.strftime("%d/%m/%Y")
    try:
        element.click()
    except Exception:  # noqa: BLE001
        driver.execute_script("arguments[0].click();", element)

    try:
        element.send_keys(Keys.CONTROL, "a")
        element.send_keys(Keys.DELETE)
        element.send_keys(formatted_for_input)
        element.send_keys(Keys.ENTER)
    except Exception:  # noqa: BLE001
        set_input_value_with_events(driver, element, formatted_for_input)

    log(f"Filled date: {formatted_for_input}")
    time.sleep(0.2)


def wait_for_save_completion(driver: WebDriver) -> None:
    try:
        wait_for_element(driver, SELECTORS["success_toast"], EC.visibility_of_element_located, timeout=10)
    except Exception:  # noqa: BLE001
        wait_for_document_ready(driver, timeout=15)
        time.sleep(UI_STABILITY_DELAY_SECONDS)


def retry_once(action: Callable[[], None], context: str) -> bool:
    for attempt in range(2):
        try:
            action()
            return True
        except Exception as exc:  # noqa: BLE001
            log(f"{context} failed on attempt {attempt + 1}: {exc}")
            time.sleep(2)
    return False


def build_date_patterns(target_date: date) -> List[str]:
    day_no_zero = str(int(target_date.strftime("%d")))
    month_short = target_date.strftime("%b")
    month_full = target_date.strftime("%B")
    year = target_date.strftime("%Y")

    patterns = [
        target_date.strftime("%d/%m/%Y"),
        target_date.strftime("%d-%m-%Y"),
        target_date.strftime("%Y-%m-%d"),
        target_date.strftime("%d %b %Y"),
        target_date.strftime("%d %B %Y"),
        f"{day_no_zero} {month_short} {year}",
        f"{day_no_zero} {month_full} {year}",
        target_date.strftime("%d %b, %Y"),
        target_date.strftime("%d %B, %Y"),
    ]
    return list(dict.fromkeys(patterns))


def entry_exists_for_date(driver: WebDriver, target_date: date) -> bool:
    page_text = driver.find_element(By.TAG_NAME, "body").text
    for pattern in build_date_patterns(target_date):
        if pattern in page_text:
            log(f"Existing entry detected for {target_date.isoformat()} using page text match: {pattern}")
            return True

    for pattern in build_date_patterns(target_date):
        xpath = f"//*[contains(normalize-space(), '{pattern}')]"
        matches = driver.find_elements(By.XPATH, xpath)
        if matches:
            log(f"Existing entry detected for {target_date.isoformat()} using element match: {pattern}")
            return True

    return False


def open_create_form(driver: WebDriver, entry_date: date) -> None:
    click_element(driver, SELECTORS["create_button"], "Create")
    ensure_internship_selected(driver, INTERNSHIP_NAME)
    set_date_value(driver, entry_date)
    click_element(driver, SELECTORS["continue_button"], "Continue")
    wait_for_document_ready(driver)
    time.sleep(UI_STABILITY_DELAY_SECONDS)


def fill_form(driver: WebDriver, row: DiaryRow, index: int) -> None:
    work_summary = generate_work_summary(row, index)
    learnings = generate_learnings(row, index)

    clear_and_type(driver, SELECTORS["work_summary"], work_summary, "Work Summary")
    clear_and_type(driver, SELECTORS["hours_worked"], HOURS_WORKED, "Hours Worked")
    clear_and_type(driver, SELECTORS["learnings"], learnings, "Learnings / Outcomes")
    fill_skills(driver, SKILLS)
    click_element(driver, SELECTORS["save_button"], "Save")
    wait_for_save_completion(driver)


def validate_runtime_inputs(excel_rows: Dict[date, DiaryRow], dates_to_process: List[date]) -> List[date]:
    available_dates = []
    for entry_date in dates_to_process:
        if entry_date not in excel_rows:
            log(f"Skipping {entry_date.isoformat()} because no Excel data was found for that date.")
            continue
        row = excel_rows[entry_date]
        if row.status.strip().lower() == "completed":
            log(f"Skipping {entry_date.isoformat()} because pasted status is Completed.")
            continue
        available_dates.append(entry_date)
    return available_dates


def main() -> int:
    try:
        excel_rows = load_pasted_rows(PASTED_LOG_DATA) if USE_PASTED_DATA else load_excel_rows(EXCEL_FILE_PATH)
    except Exception as exc:  # noqa: BLE001
        source_name = "pasted data" if USE_PASTED_DATA else "Excel file"
        log(f"Failed to read {source_name}: {exc}")
        return 1

    dates_to_process = get_valid_dates(LAST_FILLED_DATE, date.today())
    dates_to_process = validate_runtime_inputs(excel_rows, dates_to_process)

    if not dates_to_process:
        log("No pending diary dates found to process.")
        return 0

    try:
        driver = build_driver()
    except Exception as exc:  # noqa: BLE001
        log(f"Failed to start or attach Chrome: {exc}")
        return 1

    try:
        wait_for_document_ready(driver)
        log("Browser ready. Make sure the Internship Diary page is open before processing starts.")
        time.sleep(2)

        if PROCESS_ONLY_ONE_ENTRY:
            dates_to_process = dates_to_process[:1]

        for index, entry_date in enumerate(dates_to_process):
            row = excel_rows[entry_date]
            log(f"Filling entry for {entry_date.isoformat()}")

            if entry_exists_for_date(driver, entry_date):
                log(f"Skipping {entry_date.isoformat()} because an existing diary row is already visible on the page.")
                continue

            def process_single_entry() -> None:
                open_create_form(driver, entry_date)
                fill_form(driver, row, index)

            success = retry_once(process_single_entry, f"Entry for {entry_date.isoformat()}")
            if success:
                log("Saved successfully")
                time.sleep(UI_STABILITY_DELAY_SECONDS)
            else:
                log(f"Skipping {entry_date.isoformat()} after retry failure")

        log("Diary automation completed.")
        return 0
    finally:
        if not USE_EXISTING_CHROME_SESSION:
            driver.quit()


if __name__ == "__main__":
    sys.exit(main())
