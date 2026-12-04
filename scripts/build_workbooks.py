#!/usr/bin/env python3
"""Build the Russian and English ADHD Focus workbook templates.

The workbook is formula-first and macro-free. The Today sheet contains a
preallocated occurrence ledger; its checkbox cells are the canonical completion
inputs, while the other sheets derive status and analytics from that ledger.
"""

from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

ROOT = Path(__file__).resolve().parents[1]

# Capacity deliberately stays within Google Sheets' comfortable limits while
# giving each recurring template a five-year schedule runway.
TASK_SLOTS = 200
PROJECT_SLOTS = 30
REPEAT_SLOTS = 20
REPEAT_HORIZON = 1826  # five years, including leap years

TASK_HEADER_ROW = 7
TASK_FIRST_ROW = 8
PROJECT_HEADER_ROW = 7
PROJECT_FIRST_ROW = 8
REPEAT_HEADER_ROW = 7
REPEAT_FIRST_ROW = 8
TODAY_HEADER_ROW = 23
TODAY_FIRST_ROW = TODAY_HEADER_ROW + 1
DUMP_FIRST_ROW = 7
DUMP_ROWS = 12


PALETTE = {
    "navy": "#172B4D",
    "ink": "#26364A",
    "teal": "#20A99A",
    "teal_dark": "#147D75",
    "mint": "#E7F7F3",
    "blue": "#EAF3FF",
    "blue_ink": "#1F5B9B",
    "violet": "#F0ECFF",
    "coral": "#FCE9E4",
    "amber": "#FFF4D6",
    "gray": "#F2F4F7",
    "gray_mid": "#D8DEE8",
    "gray_dark": "#667085",
    "white": "#FFFFFF",
    "canvas": "#F7F9FC",
    "green": "#DDF4E5",
    "green_ink": "#17663A",
    "red_ink": "#A33A32",
    "purple_ink": "#6547A6",
}

LANG = {
    "ru": {
        "file": "ADHD_Focus_RU.xlsx",
        "sheets": ["Сегодня", "Все задачи", "Проекты", "Повторяющиеся", "Аналитика", "Настройки"],
        "product": "ADHD Фокус — Умный трекер задач",
        "subtitle": "Система, которая работает с твоим мозгом, а не против него",
        "tagline": "Не нужно сделать всё. Выбери одно посильное действие.",
        "input_note": "Голубые ячейки — ввод. Серые — расчёты. DEMO-строки можно заменить или очистить, не удаляя строки.",
        "today_title": "СЕГОДНЯ",
        "date": "Дата",
        "energy": "Энергия сегодня",
        "energy_rank": "Ранг энергии",
        "energy_prompt": "Выбери уровень энергии, который доступен сегодня.",
        "energy_note": "Ранг энергии: 1 — низкая потребность, 2 — средняя, 3 — высокая. Выбранный уровень включает задачи своего ранга и ниже.",
        "minutes_title": "Минуты",
        "minutes_prompt": "Оценка в минутах (1–600).",
        "progress": "Прогресс дня",
        "done_today": "Сделано сегодня",
        "open_today": "Подходит сейчас",
        "top3": "ТРИ ФОКУСА — не больше трёх",
        "top_id": "ID задачи",
        "focus_labels": ["Фокус 1", "Фокус 2", "Фокус 3"],
        "choose_task": "Выбери задачу по ID",
        "duplicate": "Повтор в топ-3",
        "not_today": "Пока не подходит энергии/дате",
        "just_start": "ПРОСТО НАЧНИ",
        "just_start_none": "Подходящей задачи нет — уменьши шаг или выбери другую энергию.",
        "motivation_zero": "Один маленький шаг — уже хороший старт.",
        "motivation_half": "Ты двигаешься. Достаточно следующего шага.",
        "motivation_near": "Ты ближе, чем кажется. Продолжай в своём темпе.",
        "motivation_done": "Ты появился для себя сегодня. Это считается.",
        "motivation": "Мягкое напоминание",
        "stamp_warning": "Галочки с пустой датой выполнения",
        "stamp_help": "После галочки внеси дату в «Выполнено» один раз (Ctrl+; в Excel/Sheets). Это сохраняет честную аналитику.",
        "filter_help": "Список ниже — журнал с редактируемыми галочками. Фильтр «Показывать сегодня?» = TRUE; после смены даты/энергии или галочки при необходимости нажми «Повторно применить фильтр».",
        "brain_dump": "БЫСТРЫЙ BRAIN DUMP",
        "brain_dump_help": "Выгрузи мысль сюда. Разбор и перенос в задачи — вручную.",
        "thought": "Мысль / задача",
        "captured": "Записано",
        "related_task": "TaskID",
        "processed": "Разобрано?",
        "dump_open": "Не разобрано",
        "dump_sample": "Записаться к стоматологу",
        "task_sheet_title": "ВСЕ ЗАДАЧИ",
        "task_sheet_note": "Каждый ID — постоянный слот. Заполняй следующую пустую строку; не удаляй ID. Завершение отмечается в журнале на листе «Сегодня».",
        "project_sheet_title": "ПРОЕКТЫ",
        "project_sheet_note": "Прогресс считается по обычным задачам; повторы не мешают завершить проект.",
        "repeat_sheet_title": "ПОВТОРЯЮЩИЕСЯ ЗАДАЧИ",
        "repeat_sheet_note": "Для задачи выбери TaskID, включи шаблон и задай ритм. Вхождения на 5 лет вперёд заранее подготовлены в журнале «Сегодня».",
        "repeat_limit_note": "Лимит шаблонов: 20. Изменение правила не переносит старые галочки на новую дату — проверь будущие вхождения после правки.",
        "analytics_title": "АНАЛИТИКА",
        "analytics_note": "История строится по дате «Выполнено». Если галочка стоит, а дата пустая, задача не попадёт в недельные/месячные итоги.",
        "settings_title": "НАСТРОЙКИ",
        "settings_note": "Редактируй списки здесь; выпадающие меню в других листах связаны с этими справочниками.",
        "task_headers": ["TaskID", "Задача", "ProjectID", "Категория", "Приоритет", "Энергия нужна", "Оценка, мин", "Плановая дата", "Дедлайн", "Этап", "RepeatID", "Выполнена?", "Выполнено", "Эффективная дата", "Ранг энергии", "Статус", "Дней просрочки", "Следующий повтор", "Выполнено всего", "Заметки"],
        "project_headers": ["ProjectID", "Проект", "Статус проекта", "Начало", "Целевая дата", "Обычных задач", "Готово", "Осталось", "Прогресс", "Повторов активно"],
        "repeat_headers": ["RepeatID", "TaskID", "Активно?", "Ритм", "Каждые N", "День недели", "Ранг дня", "День месяца", "Начало", "До даты", "Следующее вхождение", "Последнее выполнение", "За 30 дней", "Покрытие до", "Проверка горизонта", "Связанный слот", "Предупреждение"],
        "occ_headers": ["OccurrenceID", "TaskID", "Задача", "Проект", "Категория", "Приоритет", "Энергия", "Оценка, мин", "Дата вхождения", "Этап", "Тип", "Готово?", "Выполнено", "Ранг энергии", "Показывать сегодня?", "Статус", "RepeatID", "№ повтора", "StartScore", "Нужна дата выполнения?"],
        "energy_labels": ["Низкая", "Средняя", "Высокая"],
        "priority_labels": ["P1", "P2", "P3"],
        "stage_labels": ["Входящие", "Готова", "Ожидание", "Отменена"],
        "stage_next": "Готова",
        "stage_inbox": "Входящие",
        "stage_waiting": "Ожидание",
        "stage_cancelled": "Отменена",
        "status_done": "Готово",
        "status_today": "Сегодня",
        "status_planned": "Запланирована",
        "status_carried": "Мягко перенесена",
        "status_waiting": "Ожидание",
        "status_cancelled": "Отменена",
        "status_inbox": "Входящие",
        "status_no_date": "Без даты",
        "status_repeating": "Повторяется",
        "status_paused": "Повтор на паузе",
        "status_setup": "Проверь шаблон повтора",
        "status_repeat_due": "К выполнению",
        "status_repeat_future": "Будущее вхождение",
        "type_oneoff": "Обычная",
        "type_repeat": "Повтор",
        "freq_labels": ["Ежедневно", "Еженедельно", "Ежемесячно"],
        "weekdays": ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота", "Воскресенье"],
        "categories": ["Работа", "Дом", "Здоровье", "Администрирование", "Личное"],
        "project_statuses": ["Активен", "На паузе", "Завершён"],
        "project_names": ["Мягкий старт", "Забота о себе"],
        "category_headers": ["Уровень энергии", "Ранг", "Приоритет", "Ранг", "Этап", "Ранг", "Категория", "Частота", "День недели", "Ранг дня", "Статус проекта", "Пример цвета"],
        "analytics_kpis": ["Выполнено на этой неделе", "Выполнено в этом месяце", "Выполнено за 30 дней", "Осталось на сегодня", "Галочек без даты", "Задач в ожидании"],
        "chart_daily": "Выполнено за день — 30 дней",
        "chart_category": "Выполнено по категориям — этот месяц",
        "chart_day": "Дата",
        "category_label": "Категория",
        "legend_input": "ВВОД",
        "legend_formula": "ФОРМУЛА",
        "chart_count": "Выполнено",
        "chart_minutes": "Оценка времени, мин",
        "empty_category": "Без категории",
        "demo": "DEMO",
        "demo_tasks": [
            ("T-0001", "[DEMO] Ответить на одно важное письмо", "P-001", "Работа", "P1", "Низкая", 10, "today", "", "Готова", ""),
            ("T-0002", "[DEMO] Разобрать одну небольшую бумагу", "P-001", "Администрирование", "P2", "Средняя", 15, "today", "", "Готова", ""),
            ("T-0003", "[DEMO] Подготовить первый абзац", "P-001", "Работа", "P1", "Высокая", 25, "today", "", "Готова", ""),
            ("T-0004", "[DEMO] Подготовить короткий список покупок", "P-002", "Личное", "P3", "Низкая", 5, "tomorrow", "", "Готова", ""),
            ("T-0005", "[DEMO] Небольшая ежедневная разминка", "P-002", "Здоровье", "P2", "Низкая", 5, "", "", "Готова", "R-001"),
            ("T-0006", "[DEMO] Пример задачи без даты", "P-001", "Личное", "P3", "Средняя", 10, "", "", "Входящие", ""),
        ],
        "demo_repeat": ("R-001", "T-0005", True, "Ежедневно", 1, "Понедельник", "", "", "today", ""),
        "demo_thought": "Записаться к стоматологу",
        "demo_project_description": ["Короткие рабочие шаги", "Небольшие действия для себя"],
        "week_start": "Неделя начинается в понедельник",
        "analytics_status_waiting": "Ожидание",
        "repeat_duplicate": "Этот TaskID уже связан с повтором",
        "repeat_missing": "Выбери существующую задачу",
        "repeat_rule_warning": "Проверь частоту, день недели и дату начала",
        "repeat_horizon_warning": "Проверь горизонт (5 лет)",
        "repeat_no_horizon": "Нет будущих вхождений — проверь правило",
    },
    "en": {
        "file": "ADHD_Focus_EN.xlsx",
        "sheets": ["Today", "All Tasks", "Projects", "Recurring", "Analytics", "Settings"],
        "product": "ADHD Focus — Smart Task Tracker",
        "subtitle": "Built for ADHD brains. Not against them.",
        "tagline": "You do not have to do everything. Choose one doable action.",
        "input_note": "Blue cells are inputs. Gray cells are calculated. Replace or clear DEMO entries; do not delete rows.",
        "today_title": "TODAY",
        "date": "Date",
        "energy": "Energy today",
        "energy_rank": "Energy rank",
        "energy_prompt": "Choose the energy you have available today.",
        "energy_note": "Energy ranks: 1 = low effort, 2 = medium effort, 3 = high effort. The selected level includes its rank and below.",
        "minutes_title": "Minutes",
        "minutes_prompt": "Estimate in minutes (1–600).",
        "progress": "Day progress",
        "done_today": "Done today",
        "open_today": "Ready now",
        "top3": "THREE FOCUS ITEMS — no more than three",
        "top_id": "Task ID",
        "focus_labels": ["Focus 1", "Focus 2", "Focus 3"],
        "choose_task": "Choose a task by ID",
        "duplicate": "Duplicate focus item",
        "not_today": "Not eligible by energy/date",
        "just_start": "JUST START",
        "just_start_none": "Nothing fits right now — shrink a step or choose a different energy level.",
        "motivation_zero": "One small step is a good start.",
        "motivation_half": "You are moving. The next step is enough.",
        "motivation_near": "You are closer than it feels. Keep your own pace.",
        "motivation_done": "You showed up for yourself today. That counts.",
        "motivation": "Gentle reminder",
        "stamp_warning": "Checked items missing a completion date",
        "stamp_help": "After checking Done, enter the date once in Completed on (Ctrl+; in Excel/Sheets) to keep analytics accurate.",
        "filter_help": "The list below is a live ledger with editable checkboxes. Filter Show today? = TRUE; reapply the filter after changing the date/energy or a checkbox if needed.",
        "brain_dump": "QUICK BRAIN DUMP",
        "brain_dump_help": "Drop a thought here. Review and promote it to a task manually.",
        "thought": "Thought / task",
        "captured": "Captured",
        "related_task": "TaskID",
        "processed": "Processed?",
        "dump_open": "Unprocessed",
        "dump_sample": "Book a dentist appointment",
        "task_sheet_title": "ALL TASKS",
        "task_sheet_note": "Each ID is a permanent slot. Fill the next empty row; do not delete IDs. Mark completion in the ledger on Today.",
        "project_sheet_title": "PROJECTS",
        "project_sheet_note": "Progress counts one-off tasks; recurring tasks do not block project completion.",
        "repeat_sheet_title": "RECURRING TASKS",
        "repeat_sheet_note": "Choose a TaskID, enable the template, and set a rhythm. Occurrences for the next five years are preallocated in the Today ledger.",
        "repeat_limit_note": "Template limit: 20. Changing a rule does not move old checkmarks to a new date—review future occurrences after editing.",
        "analytics_title": "ANALYTICS",
        "analytics_note": "History uses Completed on. A checked item with a blank date will not appear in week/month totals.",
        "settings_title": "SETTINGS",
        "settings_note": "Edit lists here; dropdowns on other sheets use these reference lists.",
        "task_headers": ["TaskID", "Task", "ProjectID", "Category", "Priority", "Energy needed", "Estimate, min", "Planned date", "Due date", "Stage", "RepeatID", "Done?", "Completed on", "Effective date", "Energy rank", "Status", "Days late", "Next repeat", "Completed total", "Notes"],
        "project_headers": ["ProjectID", "Project", "Project status", "Start", "Target date", "One-off tasks", "Done", "Open", "Progress", "Active repeats"],
        "repeat_headers": ["RepeatID", "TaskID", "Active?", "Frequency", "Every N", "Weekday", "Weekday rank", "Day of month", "Start date", "End date", "Next occurrence", "Last completed", "Last 30 days", "Coverage through", "Horizon check", "Linked slot", "Warning"],
        "occ_headers": ["OccurrenceID", "TaskID", "Task", "Project", "Category", "Priority", "Energy", "Estimate, min", "Occurrence date", "Stage", "Type", "Done?", "Completed on", "Energy rank", "Show today?", "Status", "RepeatID", "Repeat #", "StartScore", "Completion date needed?"],
        "energy_labels": ["Low", "Medium", "High"],
        "priority_labels": ["P1", "P2", "P3"],
        "stage_labels": ["Inbox", "Next", "Waiting", "Cancelled"],
        "stage_next": "Next",
        "stage_inbox": "Inbox",
        "stage_waiting": "Waiting",
        "stage_cancelled": "Cancelled",
        "status_done": "Done",
        "status_today": "Today",
        "status_planned": "Planned",
        "status_carried": "Gently carried forward",
        "status_waiting": "Waiting",
        "status_cancelled": "Cancelled",
        "status_inbox": "Inbox",
        "status_no_date": "No date",
        "status_repeating": "Repeating",
        "status_paused": "Repeat paused",
        "status_setup": "Check repeat setup",
        "status_repeat_due": "Ready to do",
        "status_repeat_future": "Future occurrence",
        "type_oneoff": "One-off",
        "type_repeat": "Recurring",
        "freq_labels": ["Daily", "Weekly", "Monthly"],
        "weekdays": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
        "categories": ["Work", "Home", "Health", "Admin", "Personal"],
        "project_statuses": ["Active", "Paused", "Done"],
        "project_names": ["Gentle start", "Personal care"],
        "category_headers": ["Energy level", "Rank", "Priority", "Rank", "Stage", "Rank", "Category", "Frequency", "Weekday", "Weekday rank", "Project status", "Color example"],
        "analytics_kpis": ["Completed this week", "Completed this month", "Completed in 30 days", "Left for today", "Checked without date", "Waiting tasks"],
        "chart_daily": "Completions per day — last 30 days",
        "chart_category": "Completions by category — this month",
        "chart_day": "Date",
        "category_label": "Category",
        "legend_input": "INPUT",
        "legend_formula": "FORMULA",
        "chart_count": "Completed",
        "chart_minutes": "Estimated time, min",
        "empty_category": "No category",
        "demo": "DEMO",
        "demo_tasks": [
            ("T-0001", "[DEMO] Reply to one important email", "P-001", "Work", "P1", "Low", 10, "today", "", "Next", ""),
            ("T-0002", "[DEMO] Sort one small piece of paperwork", "P-001", "Admin", "P2", "Medium", 15, "today", "", "Next", ""),
            ("T-0003", "[DEMO] Draft the opening paragraph", "P-001", "Work", "P1", "High", 25, "today", "", "Next", ""),
            ("T-0004", "[DEMO] Make a short grocery list", "P-002", "Personal", "P3", "Low", 5, "tomorrow", "", "Next", ""),
            ("T-0005", "[DEMO] Take a short daily stretch break", "P-002", "Health", "P2", "Low", 5, "", "", "Next", "R-001"),
            ("T-0006", "[DEMO] Example task with no date", "P-001", "Personal", "P3", "Medium", 10, "", "", "Inbox", ""),
        ],
        "demo_repeat": ("R-001", "T-0005", True, "Daily", 1, "Monday", "", "", "today", ""),
        "demo_thought": "Book a dentist appointment",
        "demo_project_description": ["Small work steps", "Small steps for self-care"],
        "week_start": "Weeks start on Monday",
        "analytics_status_waiting": "Waiting",
        "repeat_duplicate": "This TaskID is already linked to a repeat",
        "repeat_missing": "Choose an existing task",
        "repeat_rule_warning": "Check frequency, weekday, and start date",
        "repeat_horizon_warning": "Review the five-year horizon",
        "repeat_no_horizon": "No future occurrence—check the rule",
    },
}


def date_to_excel(value: date) -> int:
    """Convert a date to the standard Excel 1900 date serial."""
    return (datetime(value.year, value.month, value.day) - datetime(1899, 12, 30)).days


def qsheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def xstr(value: str) -> str:
    return '"' + value.replace('"', '""') + '"'


def col_range(sheet: str, col: int, first_row: int, last_row: int) -> str:
    letter = xl_col_to_name(col - 1)
    return f"{qsheet(sheet)}!${letter}${first_row}:${letter}${last_row}"


def cell_ref(sheet: str, col: int, row: int) -> str:
    letter = xl_col_to_name(col - 1)
    return f"{qsheet(sheet)}!${letter}${row}"


def range_abs(col: int, first_row: int, last_row: int) -> str:
    letter = xl_col_to_name(col - 1)
    return f"${letter}${first_row}:${letter}${last_row}"


def write_formula(ws, row0: int, col0: int, formula: str, cell_format=None, cached: Any = ""):
    """Write an Excel formula and a useful cached value for non-Excel previews."""
    ws.write_formula(row0, col0, formula, cell_format, cached)


def fmt_date_for(lang: str) -> str:
    return "dd.mm.yyyy" if lang == "ru" else "mmm d, yyyy"


def repeat_occurrence_date(freq: str, start: date, every: int, weekday_rank: int, day_of_month: int, instance: int) -> date | None:
    every = max(1, every or 1)
    if freq == "daily":
        return start + timedelta(days=(instance - 1) * every)
    if freq == "weekly":
        first = start + timedelta(days=(weekday_rank - start.isoweekday()) % 7)
        return first + timedelta(days=7 * every * (instance - 1))
    if freq == "monthly":
        month_index = (start.year * 12 + (start.month - 1)) + every * (instance - 1)
        year, month0 = divmod(month_index, 12)
        month = month0 + 1
        if month == 12:
            next_month = date(year + 1, 1, 1)
        else:
            next_month = date(year, month + 1, 1)
        last_day = (next_month - timedelta(days=1)).day
        target_day = day_of_month or start.day
        return date(year, month, min(target_day, last_day))
    return None


def sample_data(lang: str, today: date) -> tuple[dict[str, dict[str, Any]], dict[str, Any], dict[str, Any]]:
    L = LANG[lang]
    tasks: dict[str, dict[str, Any]] = {}
    for item in L["demo_tasks"]:
        tid, title, pid, category, priority, energy, est, plan, due, stage, repeat_id = item
        if plan == "today":
            planned = today
        elif plan == "tomorrow":
            planned = today + timedelta(days=1)
        else:
            planned = None
        if due == "today":
            due_date = today
        elif due == "tomorrow":
            due_date = today + timedelta(days=1)
        else:
            due_date = None
        tasks[tid] = {
            "title": title,
            "project": pid,
            "category": category,
            "priority": priority,
            "energy": energy,
            "estimate": est,
            "planned": planned,
            "due": due_date,
            "stage": stage,
            "repeat_id": repeat_id,
            "notes": "Replace this demo row" if lang == "en" else "Заменить эту строку-пример",
        }
    repeat = {
        "id": "R-001",
        "task_id": "T-0005",
        "active": True,
        "frequency": "daily",
        "interval": 1,
        "weekday_rank": 1,
        "day_of_month": 0,
        "start": today,
        "end": None,
    }
    projects = {
        "P-001": {"name": L["project_names"][0], "status": L["project_statuses"][0]},
        "P-002": {"name": L["project_names"][1], "status": L["project_statuses"][0]},
    }
    return tasks, repeat, projects


def make_formats(workbook, lang: str):
    fmt = {}
    fmt["title"] = workbook.add_format({"bold": True, "font_size": 22, "font_color": PALETTE["white"], "bg_color": PALETTE["navy"], "valign": "vcenter", "align": "left"})
    fmt["subtitle"] = workbook.add_format({"font_size": 11, "font_color": PALETTE["white"], "bg_color": PALETTE["navy"], "valign": "vcenter", "text_wrap": True})
    fmt["banner"] = workbook.add_format({"font_size": 9, "font_color": PALETTE["ink"], "bg_color": PALETTE["mint"], "text_wrap": True, "valign": "vcenter"})
    fmt["section"] = workbook.add_format({"bold": True, "font_size": 11, "font_color": PALETTE["white"], "bg_color": PALETTE["teal_dark"], "valign": "vcenter"})
    fmt["header"] = workbook.add_format({"bold": True, "font_color": PALETTE["white"], "bg_color": PALETTE["navy"], "border": 0, "text_wrap": True, "valign": "vcenter", "align": "center"})
    fmt["input"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "border": 1, "border_color": "#D7E6F7", "valign": "vcenter"})
    fmt["input_text"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "border": 1, "border_color": "#D7E6F7", "valign": "vcenter", "text_wrap": True})
    fmt["input_date"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "border": 1, "border_color": "#D7E6F7", "num_format": fmt_date_for(lang), "align": "center"})
    fmt["formula"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": "#E4E7EC", "valign": "vcenter"})
    fmt["formula_date"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": "#E4E7EC", "num_format": fmt_date_for(lang), "align": "center"})
    fmt["formula_num"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": "#E4E7EC", "num_format": "0.0"})
    fmt["formula_pct"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": "#E4E7EC", "num_format": "0%"})
    fmt["id"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["gray_dark"], "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E4E7EC"})
    fmt["metric_label"] = workbook.add_format({"bold": True, "font_color": PALETTE["gray_dark"], "font_size": 9, "bg_color": PALETTE["canvas"], "align": "left", "valign": "vcenter"})
    fmt["metric_value"] = workbook.add_format({"bold": True, "font_color": PALETTE["navy"], "font_size": 16, "bg_color": PALETTE["canvas"], "align": "left", "valign": "vcenter", "num_format": "0"})
    fmt["metric_pct"] = workbook.add_format({"bold": True, "font_color": PALETTE["teal_dark"], "font_size": 16, "bg_color": PALETTE["canvas"], "align": "left", "valign": "vcenter", "num_format": "0%"})
    fmt["input_big"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "bold": True, "font_size": 11, "border": 1, "border_color": "#D7E6F7", "align": "center", "valign": "vcenter"})
    fmt["focus_card"] = workbook.add_format({"bold": True, "font_size": 11, "font_color": PALETTE["navy"], "bg_color": PALETTE["mint"], "border": 1, "border_color": "#B7E5D9", "text_wrap": True, "valign": "vcenter"})
    fmt["tip"] = workbook.add_format({"font_color": PALETTE["ink"], "bg_color": PALETTE["violet"], "text_wrap": True, "valign": "vcenter", "border": 1, "border_color": "#DED5FC"})
    fmt["warning"] = workbook.add_format({"font_color": PALETTE["red_ink"], "bg_color": PALETTE["coral"], "text_wrap": True, "valign": "vcenter"})
    fmt["warning_input"] = workbook.add_format({"font_color": PALETTE["ink"], "bg_color": PALETTE["amber"], "text_wrap": True, "valign": "vcenter", "border": 1, "border_color": "#F2D58C"})
    fmt["good"] = workbook.add_format({"font_color": PALETTE["green_ink"], "bg_color": PALETTE["green"], "valign": "vcenter"})
    fmt["small"] = workbook.add_format({"font_size": 9, "font_color": PALETTE["gray_dark"], "text_wrap": True, "valign": "vcenter"})
    fmt["small_center"] = workbook.add_format({"font_size": 9, "font_color": PALETTE["gray_dark"], "align": "center", "valign": "vcenter"})
    fmt["table_text"] = workbook.add_format({"font_color": PALETTE["ink"], "valign": "vcenter"})
    fmt["table_date"] = workbook.add_format({"font_color": PALETTE["ink"], "num_format": fmt_date_for(lang), "align": "center"})
    fmt["table_number"] = workbook.add_format({"font_color": PALETTE["ink"], "num_format": "0", "align": "center"})
    fmt["checkbox"] = workbook.add_format({"align": "center", "valign": "vcenter", "bg_color": PALETTE["blue"]})
    fmt["checkbox"].set_checkbox()
    fmt["checkbox_formula"] = workbook.add_format({"align": "center", "valign": "vcenter", "bg_color": PALETTE["gray"]})
    fmt["checkbox_formula"].set_checkbox()
    fmt["legend_input"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "border": 1, "border_color": "#D7E6F7", "align": "center"})
    fmt["legend_formula"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": "#E4E7EC", "align": "center"})
    fmt["chart_header"] = workbook.add_format({"bold": True, "font_color": PALETTE["navy"], "font_size": 12})
    fmt["settings_key"] = workbook.add_format({"bold": True, "bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "border": 1, "border_color": PALETTE["gray_mid"]})
    fmt["settings_value"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "border": 1, "border_color": "#D7E6F7"})
    fmt["settings_num"] = workbook.add_format({"bg_color": PALETTE["gray"], "font_color": PALETTE["ink"], "align": "center", "border": 1, "border_color": PALETTE["gray_mid"], "num_format": "0"})
    fmt["today_date"] = workbook.add_format({"bold": True, "font_color": PALETTE["navy"], "bg_color": PALETTE["canvas"], "num_format": fmt_date_for(lang), "align": "center", "font_size": 12})
    fmt["today_energy"] = workbook.add_format({"bold": True, "font_color": PALETTE["blue_ink"], "bg_color": PALETTE["blue"], "align": "center", "border": 1, "border_color": "#D7E6F7"})
    fmt["motivation"] = workbook.add_format({"bold": True, "font_color": PALETTE["teal_dark"], "bg_color": PALETTE["mint"], "font_size": 11, "text_wrap": True, "valign": "vcenter"})
    fmt["top3_label"] = workbook.add_format({"bold": True, "font_color": PALETTE["gray_dark"], "bg_color": PALETTE["canvas"], "align": "center", "valign": "vcenter"})
    fmt["dump_input"] = workbook.add_format({"bg_color": PALETTE["blue"], "font_color": PALETTE["blue_ink"], "text_wrap": True, "valign": "vcenter", "border": 1, "border_color": "#D7E6F7"})
    fmt["legend_title"] = workbook.add_format({"bold": True, "font_color": PALETTE["ink"], "bg_color": PALETTE["canvas"]})
    fmt["hidden"] = workbook.add_format({"font_color": PALETTE["gray"]})
    return fmt


def write_settings(wb, ws, L, F):
    ws.hide_gridlines(2)
    ws.set_tab_color(PALETTE["gray_dark"])
    ws.set_zoom(95)
    ws.set_column("A:A", 21)
    ws.set_column("B:B", 10)
    ws.set_column("C:C", 3)
    ws.set_column("D:D", 17)
    ws.set_column("E:E", 10)
    ws.set_column("F:F", 3)
    ws.set_column("G:G", 18)
    ws.set_column("H:H", 10)
    ws.set_column("I:I", 22)
    ws.set_column("J:J", 18)
    ws.set_column("K:K", 3)
    ws.set_column("L:L", 22)
    ws.set_column("M:M", 12)
    ws.set_column("N:N", 21)
    ws.set_column("O:O", 12)
    ws.set_column("P:P", 3)
    ws.set_column("Q:Q", 24)
    ws.set_column("R:R", 42)
    ws.merge_range("A1:R1", L["settings_title"], F["title"])
    ws.merge_range("A2:R2", L["settings_note"], F["subtitle"])
    headers = L["category_headers"]
    # Energy map.
    ws.write("A7", headers[0], F["header"])
    ws.write("B7", headers[1], F["header"])
    for i, (label, rank) in enumerate(zip(L["energy_labels"], [1, 2, 3]), start=8):
        ws.write(i - 1, 0, label, F["settings_value"])
        ws.write_number(i - 1, 1, rank, F["settings_num"])
    # Priority map.
    ws.write("D7", headers[2], F["header"])
    ws.write("E7", headers[3], F["header"])
    for i, (label, rank) in enumerate(zip(L["priority_labels"], [1, 2, 3]), start=8):
        ws.write(i - 1, 3, label, F["settings_value"])
        ws.write_number(i - 1, 4, rank, F["settings_num"])
    # Workflow stages.
    ws.write("G7", headers[4], F["header"])
    ws.write("H7", headers[5], F["header"])
    for i, (label, rank) in enumerate(zip(L["stage_labels"], [1, 2, 3, 4]), start=8):
        ws.write(i - 1, 6, label, F["settings_value"])
        ws.write_number(i - 1, 7, rank, F["settings_num"])
    # Categories.
    ws.write("I7", headers[6], F["header"])
    for i, label in enumerate(L["categories"], start=8):
        ws.write(i - 1, 8, label, F["settings_value"])
    # Frequency choices.
    ws.write("J7", headers[7], F["header"])
    for i, label in enumerate(L["freq_labels"], start=8):
        ws.write(i - 1, 9, label, F["settings_value"])
    # Weekday map.
    ws.write("L7", headers[8], F["header"])
    ws.write("M7", headers[9], F["header"])
    for i, (day_label, rank) in enumerate(zip(L["weekdays"], range(1, 8)), start=8):
        ws.write(i - 1, 11, day_label, F["settings_value"])
        ws.write_number(i - 1, 12, rank, F["settings_num"])
    # Project status options.
    ws.write("N7", headers[10], F["header"])
    for i, label in enumerate(L["project_statuses"], start=8):
        ws.write(i - 1, 13, label, F["settings_value"])
    # Guide and color legend.
    ws.merge_range("Q7:R7", L["input_note"], F["banner"])
    ws.write("Q9", L["legend_input"], F["legend_input"])
    ws.write("R9", L["legend_formula"], F["legend_formula"])
    ws.merge_range("Q11:R11", L["week_start"], F["tip"])
    ws.merge_range("Q13:R15", L["energy_note"], F["small"])
    ws.freeze_panes(7, 0)
    ws.set_landscape()
    ws.fit_to_pages(1, 1)
    # Defined ranges used by data validation.
    settings_name = L["sheets"][5]
    wb.define_name("EnergyOptions", f"={qsheet(settings_name)}!$A$8:$A$10")
    wb.define_name("PriorityOptions", f"={qsheet(settings_name)}!$D$8:$D$10")
    wb.define_name("StageOptions", f"={qsheet(settings_name)}!$G$8:$G$11")
    wb.define_name("CategoryOptions", f"={qsheet(settings_name)}!$I$8:$I$27")
    wb.define_name("FrequencyOptions", f"={qsheet(settings_name)}!$J$8:$J$10")
    wb.define_name("WeekdayOptions", f"={qsheet(settings_name)}!$L$8:$L$14")
    wb.define_name("ProjectStatusOptions", f"={qsheet(settings_name)}!$N$8:$N$10")


def make_workbook(lang: str) -> Path:
    L = LANG[lang]
    today_date = date.today()
    tasks, demo_repeat, projects = sample_data(lang, today_date)
    out_path = ROOT / L["file"]
    wb = xlsxwriter.Workbook(out_path.as_posix())
    wb.set_properties({
        "title": L["product"],
        "subject": "ADHD-friendly task planning template",
        "author": "ADHD Focus",
        "comments": "Formula-first workbook. See QUICKSTART.md for setup and limitations.",
    })
    wb.set_calc_mode("auto")
    sheet_names = L["sheets"]
    today_name, tasks_name, projects_name, repeats_name, analytics_name, settings_name = sheet_names
    sh_today = wb.add_worksheet(today_name)
    sh_tasks = wb.add_worksheet(tasks_name)
    sh_projects = wb.add_worksheet(projects_name)
    sh_repeats = wb.add_worksheet(repeats_name)
    sh_analytics = wb.add_worksheet(analytics_name)
    sh_settings = wb.add_worksheet(settings_name)
    F = make_formats(wb, lang)

    # Shared range endpoints.
    task_last = TASK_FIRST_ROW + TASK_SLOTS - 1
    project_last = PROJECT_FIRST_ROW + PROJECT_SLOTS - 1
    repeat_last = REPEAT_FIRST_ROW + REPEAT_SLOTS - 1
    occ_oneoff_first = TODAY_FIRST_ROW
    occ_oneoff_last = occ_oneoff_first + TASK_SLOTS - 1
    occ_repeat_first = occ_oneoff_last + 1
    occ_last = occ_repeat_first + REPEAT_SLOTS * REPEAT_HORIZON - 1
    today_excel_col_first = 1

    # Core sheets and the input/reference lists.
    write_settings(wb, sh_settings, L, F)
    wb.define_name("ProjectIDs", f"={qsheet(projects_name)}!$A${PROJECT_FIRST_ROW}:$A${project_last}")
    wb.define_name("TaskIDs", f"={qsheet(tasks_name)}!$A${TASK_FIRST_ROW}:$A${task_last}")
    wb.define_name("RepeatIDs", f"={qsheet(repeats_name)}!$A${REPEAT_FIRST_ROW}:$A${repeat_last}")

    # ----- Projects sheet -----
    sh_projects.hide_gridlines(2)
    sh_projects.set_tab_color(PALETTE["teal"])
    sh_projects.set_zoom(90)
    sh_projects.set_column("A:A", 14)
    sh_projects.set_column("B:B", 29)
    sh_projects.set_column("C:C", 17)
    sh_projects.set_column("D:E", 16)
    sh_projects.set_column("F:H", 15)
    sh_projects.set_column("I:I", 14)
    sh_projects.set_column("J:J", 18)
    sh_projects.merge_range("A1:J1", L["project_sheet_title"], F["title"])
    sh_projects.merge_range("A2:J2", L["project_sheet_note"], F["subtitle"])
    sh_projects.merge_range("A3:J3", L["input_note"], F["banner"])
    for c, label in enumerate(L["project_headers"]):
        sh_projects.write(PROJECT_HEADER_ROW - 1, c, label, F["header"])
    for idx in range(PROJECT_SLOTS):
        row = PROJECT_FIRST_ROW + idx
        pid = f"P-{idx + 1:03d}"
        demo = projects.get(pid)
        sh_projects.write(row - 1, 0, pid, F["id"])
        sh_projects.write(row - 1, 1, demo["name"] if demo else "", F["input_text"])
        sh_projects.write(row - 1, 2, demo["status"] if demo else "", F["input"])
        sh_projects.write_blank(row - 1, 3, None, F["input_date"])
        sh_projects.write_blank(row - 1, 4, None, F["input_date"])
        # F: regular tasks in this project (exclude blank task names and repeats).
        formula_f = f'=IF(B{row}="","",COUNTIFS({col_range(tasks_name, 3, TASK_FIRST_ROW, task_last)},$A{row},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>",{col_range(tasks_name, 11, TASK_FIRST_ROW, task_last)},"",{col_range(tasks_name, 16, TASK_FIRST_ROW, task_last)},"<>{L["status_cancelled"]}"))'
        formula_g = f'=IF(B{row}="","",COUNTIFS({col_range(tasks_name, 3, TASK_FIRST_ROW, task_last)},$A{row},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>",{col_range(tasks_name, 11, TASK_FIRST_ROW, task_last)},"",{col_range(tasks_name, 16, TASK_FIRST_ROW, task_last)},{xstr(L["status_done"])}))'
        formula_h = f'=IF(B{row}="","",MAX(0,F{row}-G{row}))'
        formula_i = f'=IFERROR(G{row}/F{row},0)'
        formula_j = f'=IF(B{row}="","",COUNTIFS({col_range(tasks_name, 3, TASK_FIRST_ROW, task_last)},$A{row},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>",{col_range(tasks_name, 11, TASK_FIRST_ROW, task_last)},"<>",{col_range(tasks_name, 16, TASK_FIRST_ROW, task_last)},{xstr(L["status_repeating"])}))'
        project_tasks = [t for t in tasks.values() if t["project"] == pid and not t["repeat_id"]]
        done_count = 0
        cached_count = len(project_tasks)
        sh_projects.write_formula(row - 1, 5, formula_f, F["formula_num"], cached_count if demo else "")
        sh_projects.write_formula(row - 1, 6, formula_g, F["formula_num"], done_count if demo else "")
        sh_projects.write_formula(row - 1, 7, formula_h, F["formula_num"], cached_count - done_count if demo else "")
        sh_projects.write_formula(row - 1, 8, formula_i, F["formula_pct"], 0 if demo else "")
        repeat_count = sum(1 for t in tasks.values() if t["project"] == pid and t["repeat_id"])
        sh_projects.write_formula(row - 1, 9, formula_j, F["formula_num"], repeat_count if demo else "")
    sh_projects.autofilter(PROJECT_HEADER_ROW - 1, 0, project_last - 1, len(L["project_headers"]) - 1)
    sh_projects.freeze_panes(PROJECT_FIRST_ROW - 1, 0)
    sh_projects.data_validation(f"C{PROJECT_FIRST_ROW}:C{project_last}", {"validate": "list", "source": "=ProjectStatusOptions"})
    sh_projects.conditional_format(f"I{PROJECT_FIRST_ROW}:I{project_last}", {"type": "data_bar", "bar_color": PALETTE["teal"], "bar_solid": True})

    # ----- All Tasks sheet -----
    sh_tasks.hide_gridlines(2)
    sh_tasks.set_tab_color(PALETTE["blue_ink"])
    sh_tasks.set_zoom(85)
    task_widths = [13, 36, 14, 19, 12, 17, 14, 16, 16, 17, 14, 13, 17, 17, 13, 22, 15, 18, 16, 36]
    for i, width in enumerate(task_widths):
        sh_tasks.set_column(i, i, width)
    sh_tasks.merge_range("A1:T1", L["task_sheet_title"], F["title"])
    sh_tasks.merge_range("A2:T2", L["task_sheet_note"], F["subtitle"])
    sh_tasks.merge_range("A3:T3", L["input_note"], F["banner"])
    for c, label in enumerate(L["task_headers"]):
        sh_tasks.write(TASK_HEADER_ROW - 1, c, label, F["header"])
    # Stable, reserved task IDs are intentionally values (not ROW()-based formulas).
    task_id_by_row: dict[int, str] = {}
    for idx in range(TASK_SLOTS):
        row = TASK_FIRST_ROW + idx
        tid = f"T-{idx + 1:04d}"
        task_id_by_row[row] = tid
        demo = tasks.get(tid)
        sh_tasks.write(row - 1, 0, tid, F["id"])
        if demo:
            sh_tasks.write(row - 1, 1, demo["title"], F["input_text"])
            sh_tasks.write(row - 1, 2, demo["project"], F["input"])
            sh_tasks.write(row - 1, 3, demo["category"], F["input"])
            sh_tasks.write(row - 1, 4, demo["priority"], F["input"])
            sh_tasks.write(row - 1, 5, demo["energy"], F["input"])
            sh_tasks.write_number(row - 1, 6, demo["estimate"], F["input"])
            if demo["planned"] == today_date:
                sh_tasks.write_formula(row - 1, 7, "=TODAY()", F["input_date"], date_to_excel(today_date))
            elif demo["planned"] == today_date + timedelta(days=1):
                sh_tasks.write_formula(row - 1, 7, "=TODAY()+1", F["input_date"], date_to_excel(today_date + timedelta(days=1)))
            else:
                sh_tasks.write_blank(row - 1, 7, None, F["input_date"])
            if demo["due"] == today_date:
                sh_tasks.write_formula(row - 1, 8, "=TODAY()", F["input_date"], date_to_excel(today_date))
            elif demo["due"] == today_date + timedelta(days=1):
                sh_tasks.write_formula(row - 1, 8, "=TODAY()+1", F["input_date"], date_to_excel(today_date + timedelta(days=1)))
            else:
                sh_tasks.write_blank(row - 1, 8, None, F["input_date"])
            sh_tasks.write(row - 1, 9, demo["stage"], F["input"])
            sh_tasks.write_blank(row - 1, 10, None, F["formula"])
            sh_tasks.write_blank(row - 1, 11, None, F["formula"])
            sh_tasks.write_blank(row - 1, 12, None, F["formula_date"])
            notes = demo["notes"]
            sh_tasks.write(row - 1, 19, notes, F["input_text"])
        else:
            for c in [1, 2, 3, 4, 5, 9, 19]:
                sh_tasks.write_blank(row - 1, c, None, F["input_text"] if c in (1, 19) else F["input"])
            sh_tasks.write_blank(row - 1, 6, None, F["input"])
            sh_tasks.write_blank(row - 1, 7, None, F["input_date"])
            sh_tasks.write_blank(row - 1, 8, None, F["input_date"])
            for c, form in [(10, F["formula"]), (11, F["formula"]), (12, F["formula_date"])]:
                sh_tasks.write_blank(row - 1, c, None, form)

        # K (RepeatID) is discovered from Recurring.TaskID, not duplicated as input.
        repeat_id_formula = f'=IF($B{row}="","",IFERROR(INDEX({col_range(repeats_name, 1, REPEAT_FIRST_ROW, repeat_last)},MATCH($A{row},{col_range(repeats_name, 2, REPEAT_FIRST_ROW, repeat_last)},0)),""))'
        # L: one-off Done is read from the checkbox in the Today occurrence ledger.
        done_formula = f'=IF($B{row}="","",IF($K{row}<>"","",IFERROR(INDEX({col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)},MATCH($A{row}&"|ONCE",{col_range(today_name, 1, TODAY_FIRST_ROW, occ_last)},0)),FALSE)))'
        # M: actual completion date, manual input on Today and stable thereafter.
        repeat_done_count = f'COUNTIFS({col_range(today_name, 2, TODAY_FIRST_ROW, occ_last)},$A{row},{col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)},TRUE,{col_range(today_name, 13, TODAY_FIRST_ROW, occ_last)},">0")'
        repeat_last_done = f'MAXIFS({col_range(today_name, 13, TODAY_FIRST_ROW, occ_last)},{col_range(today_name, 2, TODAY_FIRST_ROW, occ_last)},$A{row},{col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)},TRUE)'
        oneoff_date = f'IFERROR(INDEX({col_range(today_name, 13, TODAY_FIRST_ROW, occ_last)},MATCH($A{row}&"|ONCE",{col_range(today_name, 1, TODAY_FIRST_ROW, occ_last)},0)),"")'
        completed_date_formula = f'=IF($B{row}="","",IF($K{row}<>"",IF({repeat_done_count}=0,"",{repeat_last_done}),{oneoff_date}))'
        effective_formula = f'=IF($B{row}="","",IF(AND($H{row}<>"",$I{row}<>""),MIN($H{row},$I{row}),IF($H{row}<>"",$H{row},$I{row})))'
        energy_rank_formula = f'=IF($B{row}="","",IFERROR(INDEX({col_range(settings_name, 2, 8, 10)},MATCH($F{row},{col_range(settings_name, 1, 8, 10)},0)),0))'
        stage_next = xstr(L["stage_next"])
        stage_inbox = xstr(L["stage_inbox"])
        stage_waiting = xstr(L["stage_waiting"])
        stage_cancelled = xstr(L["stage_cancelled"])
        status_done = xstr(L["status_done"])
        status_today = xstr(L["status_today"])
        status_planned = xstr(L["status_planned"])
        status_carried = xstr(L["status_carried"])
        status_waiting = xstr(L["status_waiting"])
        status_cancelled = xstr(L["status_cancelled"])
        status_inbox = xstr(L["status_inbox"])
        status_no_date = xstr(L["status_no_date"])
        status_repeating = xstr(L["status_repeating"])
        status_paused = xstr(L["status_paused"])
        status_setup = xstr(L["status_setup"])
        repeat_active = f'IFERROR(INDEX({col_range(repeats_name, 3, REPEAT_FIRST_ROW, repeat_last)},MATCH($K{row},{col_range(repeats_name, 1, REPEAT_FIRST_ROW, repeat_last)},0)),FALSE)'
        auto_status_formula = (
            f'=IF($B{row}="","",IF($J{row}={stage_cancelled},{status_cancelled},'
            f'IF($K{row}<>"",IFERROR(IF({repeat_active}=TRUE,{status_repeating},{status_paused}),{status_setup}),'
            f'IF($L{row}=TRUE,{status_done},IF($J{row}={stage_waiting},{status_waiting},'
            f'IF($J{row}={stage_inbox},{status_inbox},IF($N{row}="",{status_no_date},'
            f'IF($N{row}<TODAY(),{status_carried},IF($N{row}=TODAY(),{status_today},{status_planned})))))))))'
        )
        next_due_formula = f'=IF($K{row}="","",IFERROR(INDEX({col_range(repeats_name, 11, REPEAT_FIRST_ROW, repeat_last)},MATCH($K{row},{col_range(repeats_name, 1, REPEAT_FIRST_ROW, repeat_last)},0)),""))'
        days_late_formula = f'=IF(OR($B{row}="",$J{row}={stage_cancelled},$L{row}=TRUE),0,IF($K{row}<>"",IF($R{row}="",0,MAX(0,TODAY()-$R{row})),IF($I{row}="",0,MAX(0,TODAY()-$I{row}))))'
        completed_count_formula = f'=IF($B{row}="",0,COUNTIFS({col_range(today_name, 2, TODAY_FIRST_ROW, occ_last)},$A{row},{col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)},TRUE))'
        # caches for demo examples
        demo_repeat_obj = demo and demo.get("repeat_id")
        if demo:
            if demo_repeat_obj:
                cached_repeat_id = demo_repeat_obj
                cached_done: Any = ""
                cached_completed: Any = ""
                cached_effective = ""
                cached_rank = L["energy_labels"].index(demo["energy"]) + 1
                cached_status = L["status_repeating"]
                cached_next = today_date if tid == demo_repeat["task_id"] else ""
                cached_late = 0
                cached_done_count = 0
            else:
                cached_repeat_id = ""
                cached_done = False
                cached_completed = ""
                cached_effective = min([d for d in (demo["planned"], demo["due"]) if d], default="")
                cached_rank = L["energy_labels"].index(demo["energy"]) + 1
                if demo["stage"] == L["stage_inbox"]:
                    cached_status = L["status_inbox"]
                elif not cached_effective:
                    cached_status = L["status_no_date"]
                elif cached_effective < today_date:
                    cached_status = L["status_carried"]
                elif cached_effective == today_date:
                    cached_status = L["status_today"]
                else:
                    cached_status = L["status_planned"]
                cached_next = ""
                cached_late = max(0, (today_date - demo["due"]).days) if demo["due"] else 0
                cached_done_count = 0
        else:
            cached_repeat_id = cached_done = cached_completed = cached_effective = cached_rank = cached_status = cached_next = cached_late = cached_done_count = ""
        write_formula(sh_tasks, row - 1, 10, repeat_id_formula, F["formula"], cached_repeat_id)
        write_formula(sh_tasks, row - 1, 11, done_formula, F["formula"], cached_done)
        write_formula(sh_tasks, row - 1, 12, completed_date_formula, F["formula_date"], cached_completed)
        write_formula(sh_tasks, row - 1, 13, effective_formula, F["formula_date"], date_to_excel(cached_effective) if isinstance(cached_effective, date) else cached_effective)
        write_formula(sh_tasks, row - 1, 14, energy_rank_formula, F["formula_num"], cached_rank)
        write_formula(sh_tasks, row - 1, 15, auto_status_formula, F["formula"], cached_status)
        write_formula(sh_tasks, row - 1, 16, days_late_formula, F["formula_num"], cached_late)
        write_formula(sh_tasks, row - 1, 17, next_due_formula, F["formula_date"], date_to_excel(cached_next) if isinstance(cached_next, date) else cached_next)
        write_formula(sh_tasks, row - 1, 18, completed_count_formula, F["formula_num"], cached_done_count)
        if row == TASK_FIRST_ROW:
            sh_tasks.write_comment(row - 1, 0, "Permanent reserved key. Do not edit this ID; clear task inputs to reuse the slot.")
    sh_tasks.autofilter(TASK_HEADER_ROW - 1, 0, task_last - 1, len(L["task_headers"]) - 1)
    sh_tasks.freeze_panes(TASK_FIRST_ROW - 1, 1)
    sh_tasks.data_validation(f"C{TASK_FIRST_ROW}:C{task_last}", {"validate": "list", "source": "=ProjectIDs", "ignore_blank": True})
    sh_tasks.data_validation(f"D{TASK_FIRST_ROW}:D{task_last}", {"validate": "list", "source": "=CategoryOptions", "ignore_blank": True})
    sh_tasks.data_validation(f"E{TASK_FIRST_ROW}:E{task_last}", {"validate": "list", "source": "=PriorityOptions", "ignore_blank": True})
    sh_tasks.data_validation(f"F{TASK_FIRST_ROW}:F{task_last}", {"validate": "list", "source": "=EnergyOptions", "ignore_blank": True})
    sh_tasks.data_validation(f"J{TASK_FIRST_ROW}:J{task_last}", {"validate": "list", "source": "=StageOptions", "ignore_blank": True})
    sh_tasks.data_validation(f"G{TASK_FIRST_ROW}:G{task_last}", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 600, "ignore_blank": True, "input_title": L["minutes_title"], "input_message": L["minutes_prompt"]})
    sh_tasks.conditional_format(f"P{TASK_FIRST_ROW}:P{task_last}", {"type": "text", "criteria": "containing", "value": L["status_carried"], "format": F["warning_input"]})
    sh_tasks.conditional_format(f"P{TASK_FIRST_ROW}:P{task_last}", {"type": "text", "criteria": "containing", "value": L["status_done"], "format": F["good"]})
    sh_tasks.conditional_format(f"Q{TASK_FIRST_ROW}:Q{task_last}", {"type": "cell", "criteria": ">", "value": 0, "format": F["warning_input"]})

    # ----- Recurring sheet -----
    sh_repeats.hide_gridlines(2)
    sh_repeats.set_tab_color(PALETTE["purple_ink"])
    sh_repeats.set_zoom(85)
    repeat_widths = [13, 13, 12, 17, 12, 18, 12, 15, 16, 16, 19, 19, 15, 18, 30, 13, 34]
    for i, width in enumerate(repeat_widths):
        sh_repeats.set_column(i, i, width)
    sh_repeats.merge_range("A1:Q1", L["repeat_sheet_title"], F["title"])
    sh_repeats.merge_range("A2:Q2", L["repeat_sheet_note"], F["subtitle"])
    sh_repeats.merge_range("A3:Q3", L["repeat_limit_note"], F["banner"])
    for c, label in enumerate(L["repeat_headers"]):
        sh_repeats.write(REPEAT_HEADER_ROW - 1, c, label, F["header"])
    freq_daily, freq_weekly, freq_monthly = L["freq_labels"]
    freq_formula_labels = {freq_daily: "daily", freq_weekly: "weekly", freq_monthly: "monthly"}
    repeat_configs: dict[str, dict[str, Any]] = {}
    for idx in range(REPEAT_SLOTS):
        row = REPEAT_FIRST_ROW + idx
        rid = f"R-{idx + 1:03d}"
        if idx == 0:
            rep = demo_repeat
            repeat_configs[rid] = rep
            sh_repeats.write(row - 1, 0, rid, F["id"])
            sh_repeats.write(row - 1, 1, rep["task_id"], F["input"])
            sh_repeats.insert_checkbox(row - 1, 2, True, F["checkbox"])
            sh_repeats.write(row - 1, 3, L["freq_labels"][0], F["input"])
            sh_repeats.write_number(row - 1, 4, 1, F["input"])
            sh_repeats.write(row - 1, 5, L["weekdays"][0], F["input"])
            sh_repeats.write_blank(row - 1, 7, None, F["input"])
            sh_repeats.write_formula(row - 1, 8, "=TODAY()", F["input_date"], date_to_excel(today_date))
            sh_repeats.write_blank(row - 1, 9, None, F["input_date"])
        else:
            repeat_configs[rid] = {"id": rid, "task_id": "", "active": False, "frequency": "daily", "interval": 1, "weekday_rank": 1, "day_of_month": 0, "start": None, "end": None}
            sh_repeats.write(row - 1, 0, rid, F["id"])
            sh_repeats.write_blank(row - 1, 1, None, F["input"])
            sh_repeats.insert_checkbox(row - 1, 2, False, F["checkbox"])
            sh_repeats.write_blank(row - 1, 3, None, F["input"])
            sh_repeats.write_blank(row - 1, 4, None, F["input"])
            sh_repeats.write_blank(row - 1, 5, None, F["input"])
            sh_repeats.write_blank(row - 1, 7, None, F["input"])
            sh_repeats.write_blank(row - 1, 8, None, F["input_date"])
            sh_repeats.write_blank(row - 1, 9, None, F["input_date"])
        # G weekday rank; P fixed reserved template slot; Q validation warning.
        weekday_rank_formula = f'=IF(F{row}="","",IFERROR(INDEX({col_range(settings_name, 13, 8, 14)},MATCH(F{row},{col_range(settings_name, 12, 8, 14)},0)),""))'
        task_slot_formula = f'=IF(B{row}="","",IFERROR(MATCH(B{row},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0),""))'
        task_title_at_repeat = f'IFERROR(ISBLANK(INDEX({col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},MATCH(B{row},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0))),TRUE)'
        duplicate_formula = (
            f'=IF(B{row}="","",IF({task_title_at_repeat},{xstr(L["repeat_missing"])},'
            f'IF(COUNTIF({col_range(repeats_name, 2, REPEAT_FIRST_ROW, repeat_last)},B{row})>1,{xstr(L["repeat_duplicate"])},'
            f'IF(C{row}<>TRUE,"",IF(OR(D{row}="",I{row}="",AND(D{row}={xstr(L["freq_labels"][1])},F{row}=""),AND(J{row}<>"",J{row}<I{row})),{xstr(L["repeat_rule_warning"])},"")))))'
        )
        # Next due is the earliest unfinished generated occurrence for this RepeatID.
        next_due_count = f'COUNTIFS({col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 12, occ_repeat_first, occ_last)},FALSE,{col_range(today_name, 9, occ_repeat_first, occ_last)},">0")'
        next_due_min = f'MINIFS({col_range(today_name, 9, occ_repeat_first, occ_last)},{col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 12, occ_repeat_first, occ_last)},FALSE,{col_range(today_name, 9, occ_repeat_first, occ_last)},">0")'
        next_due_formula = f'=IF(OR($A{row}="",$C{row}<>TRUE,$B{row}=""),"",IF({next_due_count}=0,"",{next_due_min}))'
        last_done_count = f'COUNTIFS({col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 12, occ_repeat_first, occ_last)},TRUE,{col_range(today_name, 13, occ_repeat_first, occ_last)},">0")'
        last_done_max = f'MAXIFS({col_range(today_name, 13, occ_repeat_first, occ_last)},{col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 12, occ_repeat_first, occ_last)},TRUE)'
        last_done_formula = f'=IF({last_done_count}=0,"",{last_done_max})'
        last30_formula = f'=COUNTIFS({col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 12, occ_repeat_first, occ_last)},TRUE,{col_range(today_name, 13, occ_repeat_first, occ_last)},">="&TODAY()-29,{col_range(today_name, 13, occ_repeat_first, occ_last)},"<"&TODAY()+1)'
        coverage_count = f'COUNTIFS({col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row},{col_range(today_name, 9, occ_repeat_first, occ_last)},">0")'
        coverage_max = f'MAXIFS({col_range(today_name, 9, occ_repeat_first, occ_last)},{col_range(today_name, 17, occ_repeat_first, occ_last)},$A{row})'
        coverage_formula = f'=IF({coverage_count}=0,"",{coverage_max})'
        horizon_formula = f'=IF(OR($A{row}="",$C{row}<>TRUE,$J{row}<>""),"",IF($N{row}="",{xstr(L["repeat_no_horizon"])},IF($N{row}<TODAY()+90,{xstr(L["repeat_horizon_warning"] )},"")))'
        rep_demo = repeat_configs[rid]
        write_formula(sh_repeats, row - 1, 6, weekday_rank_formula, F["formula_num"], rep_demo.get("weekday_rank", "") if idx == 0 else "")
        write_formula(sh_repeats, row - 1, 10, next_due_formula, F["formula_date"], date_to_excel(today_date) if idx == 0 else "")
        write_formula(sh_repeats, row - 1, 11, last_done_formula, F["formula_date"], "")
        write_formula(sh_repeats, row - 1, 12, last30_formula, F["formula_num"], 0 if idx == 0 else "")
        repeat_last_date = repeat_occurrence_date("daily", today_date, 1, 1, 0, REPEAT_HORIZON) if idx == 0 else None
        write_formula(sh_repeats, row - 1, 13, coverage_formula, F["formula_date"], date_to_excel(repeat_last_date) if repeat_last_date else "")
        write_formula(sh_repeats, row - 1, 14, horizon_formula, F["formula"], "")
        write_formula(sh_repeats, row - 1, 15, task_slot_formula, F["formula_num"], 5 if idx == 0 else "")
        write_formula(sh_repeats, row - 1, 16, duplicate_formula, F["warning"], "")
    sh_repeats.autofilter(REPEAT_HEADER_ROW - 1, 0, repeat_last - 1, len(L["repeat_headers"]) - 1)
    sh_repeats.freeze_panes(REPEAT_FIRST_ROW - 1, 2)
    sh_repeats.data_validation(f"B{REPEAT_FIRST_ROW}:B{repeat_last}", {"validate": "list", "source": "=TaskIDs", "ignore_blank": True})
    sh_repeats.data_validation(f"D{REPEAT_FIRST_ROW}:D{repeat_last}", {"validate": "list", "source": "=FrequencyOptions", "ignore_blank": True})
    sh_repeats.data_validation(f"E{REPEAT_FIRST_ROW}:E{repeat_last}", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 365, "ignore_blank": True})
    sh_repeats.data_validation(f"F{REPEAT_FIRST_ROW}:F{repeat_last}", {"validate": "list", "source": "=WeekdayOptions", "ignore_blank": True})
    sh_repeats.data_validation(f"H{REPEAT_FIRST_ROW}:H{repeat_last}", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 31, "ignore_blank": True})
    sh_repeats.conditional_format(f"O{REPEAT_FIRST_ROW}:O{repeat_last}", {"type": "text", "criteria": "containing", "value": L["repeat_horizon_warning"], "format": F["warning_input"]})

    # ----- Today dashboard and occurrence ledger -----
    sh_today.hide_gridlines(2)
    sh_today.set_tab_color(PALETTE["teal"])
    sh_today.set_zoom(85)
    sh_today.set_default_row(22)
    widths = [16, 14, 36, 22, 20, 12, 16, 15, 16, 17, 14, 10, 16, 14, 17, 22, 13, 11, 14, 23]
    for i, width in enumerate(widths):
        sh_today.set_column(i, i, width)
    sh_today.merge_range("A1:T1", L["product"], F["title"])
    sh_today.merge_range("A2:T2", L["subtitle"], F["subtitle"])
    sh_today.merge_range("A3:T3", L["input_note"], F["banner"])
    sh_today.write("A4", L["date"], F["metric_label"])
    write_formula(sh_today, 3, 1, "=TODAY()", F["today_date"], date_to_excel(today_date))
    sh_today.write("C4", L["energy"], F["metric_label"])
    sh_today.write("D4", L["energy_labels"][1], F["today_energy"])
    sh_today.data_validation("D4", {"validate": "list", "source": "=EnergyOptions", "input_title": L["energy"], "input_message": L["energy_prompt"]})
    sh_today.write("E4", L["energy_rank"], F["metric_label"])
    energy_rank_today_formula = f'=IFERROR(INDEX({col_range(settings_name, 2, 8, 10)},MATCH($D$4,{col_range(settings_name, 1, 8, 10)},0)),2)'
    write_formula(sh_today, 3, 5, energy_rank_today_formula, F["metric_value"], 2)
    sh_today.write("G4", L["progress"], F["metric_label"])
    done_today_formula = f'=COUNTIFS({col_range(today_name, 13, TODAY_FIRST_ROW, occ_last)},TODAY(),{col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)},TRUE)'
    open_today_formula = f'=COUNTIF({col_range(today_name, 15, TODAY_FIRST_ROW, occ_last)},TRUE)'
    progress_formula = f'=IFERROR(J4/(J4+L4),0)'
    write_formula(sh_today, 3, 7, progress_formula, F["metric_pct"], 0)
    sh_today.write("I4", L["done_today"], F["metric_label"])
    write_formula(sh_today, 3, 9, done_today_formula, F["metric_value"], 0)
    sh_today.write("K4", L["open_today"], F["metric_label"])
    demo_open_count = 0
    for d in tasks.values():
        if d["repeat_id"]:
            if d["energy"] in L["energy_labels"][:2] and d["stage"] == L["stage_next"]:
                demo_open_count += 1
        else:
            eff = min([x for x in (d["planned"], d["due"]) if x], default=None)
            if eff and eff <= today_date and d["stage"] == L["stage_next"] and L["energy_labels"].index(d["energy"]) + 1 <= 2:
                demo_open_count += 1
    write_formula(sh_today, 3, 11, open_today_formula, F["metric_value"], demo_open_count)
    sh_today.conditional_format("H4", {"type": "data_bar", "bar_color": PALETTE["teal"], "bar_solid": True, "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1})
    sh_today.merge_range("A6:L6", L["top3"], F["section"])
    # Three fixed focus slots; selection cells are input, names/eligibility are formulas.
    top_ids = ["T-0001", "T-0002", "T-0005"]
    for idx in range(3):
        row1 = 7 + idx
        row0 = row1 - 1
        sh_today.write(row0, 0, L["focus_labels"][idx], F["top3_label"])
        sh_today.write(row0, 1, top_ids[idx], F["input_big"])
        title_formula = f'=IF(OR($B{row1}="",COUNTIFS({col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},$B{row1},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>")=0),"",IFERROR(INDEX({col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},MATCH($B{row1},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0)),""))'
        title_cached = tasks.get(top_ids[idx], {}).get("title", "")
        write_formula(sh_today, row0, 2, title_formula, F["focus_card"], title_cached)
        eligible_formula = f'=IF($B{row1}="","",IF(COUNTIFS({col_range(today_name, 2, TODAY_FIRST_ROW, occ_last)},$B{row1},{col_range(today_name, 15, TODAY_FIRST_ROW, occ_last)},TRUE)=0,{xstr(L["not_today"])},""))'
        warn_formula = f'=IF($B{row1}="","",IF(COUNTIF($B$7:$B$9,$B{row1})>1,{xstr(L["duplicate"])},IF(COUNTIFS({col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},$B{row1},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>")=0,{xstr(L["choose_task"])},IF(COUNTIFS({col_range(today_name, 2, TODAY_FIRST_ROW, occ_last)},$B{row1},{col_range(today_name, 15, TODAY_FIRST_ROW, occ_last)},TRUE)=0,{xstr(L["not_today"])},""))))'
        write_formula(sh_today, row0, 6, warn_formula, F["warning"], "")
        sh_today.data_validation(f"B{row1}", {"validate": "list", "source": "=TaskIDs", "ignore_blank": True})
    sh_today.merge_range("A11:L11", L["just_start"], F["section"])
    score_range = col_range(today_name, 19, TODAY_FIRST_ROW, occ_last)
    show_range = col_range(today_name, 15, TODAY_FIRST_ROW, occ_last)
    title_range = col_range(today_name, 3, TODAY_FIRST_ROW, occ_last)
    start_formula = f'=IF(COUNTIF({show_range},TRUE)=0,{xstr(L["just_start_none"])},"→ "&INDEX({title_range},MATCH(MINIFS({score_range},{show_range},TRUE),{score_range},0)))'
    # Provide a cached suggestion based on the sample data (low energy, shortest estimate).
    start_candidates = []
    for tid, d in tasks.items():
        if d["repeat_id"]:
            if d["stage"] == L["stage_next"] and d["energy"] in L["energy_labels"][:2]:
                start_candidates.append((L["energy_labels"].index(d["energy"]) + 1, d["estimate"], L["priority_labels"].index(d["priority"]) + 1, d["title"]))
        else:
            effective = min([x for x in (d["planned"], d["due"]) if x], default=None)
            if effective and effective <= today_date and d["stage"] == L["stage_next"] and L["energy_labels"].index(d["energy"]) + 1 <= 2:
                start_candidates.append((L["energy_labels"].index(d["energy"]) + 1, d["estimate"], L["priority_labels"].index(d["priority"]) + 1, d["title"]))
    cached_start = "→ " + min(start_candidates)[3] if start_candidates else L["just_start_none"]
    sh_today.merge_range("A12:L13", "", F["focus_card"])
    write_formula(sh_today, 11, 0, start_formula, F["focus_card"], cached_start)
    sh_today.write("A15", L["stamp_warning"], F["metric_label"])
    missing_stamps_formula = f'=COUNTIF({col_range(today_name, 20, TODAY_FIRST_ROW, occ_last)},TRUE)'
    write_formula(sh_today, 14, 1, missing_stamps_formula, F["warning_input"], 0)
    sh_today.merge_range("A16:L16", L["stamp_help"], F["tip"])
    # Progress messages.
    motivation_formula = f'=IF(H4=0,{xstr(L["motivation_zero"])},IF(H4<0.5,{xstr(L["motivation_half"])},IF(H4<1,{xstr(L["motivation_near"])},{xstr(L["motivation_done"])})))'
    sh_today.write("A17", L["motivation"], F["metric_label"])
    write_formula(sh_today, 16, 1, motivation_formula, F["motivation"], L["motivation_zero"])
    sh_today.merge_range("A19:T20", L["filter_help"], F["tip"])

    # Brain Dump entry table on the main sheet.
    sh_today.merge_range("N4:T4", L["brain_dump"], F["section"])
    sh_today.merge_range("N5:T5", L["brain_dump_help"], F["small"])
    dump_headers = [L["thought"], "Category", L["captured"], L["related_task"], L["processed"]]
    for i, label in enumerate(dump_headers, start=13):
        sh_today.write(5, i, label, F["header"])
    sh_today.set_column("N:N", 34)
    sh_today.set_column("O:O", 18)
    sh_today.set_column("P:P", 15)
    sh_today.set_column("Q:Q", 13)
    sh_today.set_column("R:R", 13)
    sh_today.set_column("S:T", 13, None, {"hidden": True})
    for idx in range(DUMP_ROWS):
        row1 = DUMP_FIRST_ROW + idx
        row0 = row1 - 1
        if idx == 0:
            sh_today.write(row0, 13, L["demo_thought"], F["dump_input"])
            sh_today.write(row0, 14, L["categories"][2], F["input"])
            sh_today.write_datetime(row0, 15, datetime(today_date.year, today_date.month, today_date.day), F["input_date"])
            sh_today.write_blank(row0, 16, None, F["input"])
            sh_today.insert_checkbox(row0, 17, False, F["checkbox"])
        else:
            sh_today.write_blank(row0, 13, None, F["dump_input"])
            sh_today.write_blank(row0, 14, None, F["input"])
            sh_today.write_blank(row0, 15, None, F["input_date"])
            sh_today.write_blank(row0, 16, None, F["input"])
            sh_today.insert_checkbox(row0, 17, False, F["checkbox"])
    sh_today.data_validation(f"O{DUMP_FIRST_ROW}:O{DUMP_FIRST_ROW + DUMP_ROWS - 1}", {"validate": "list", "source": "=CategoryOptions", "ignore_blank": True})
    sh_today.data_validation(f"Q{DUMP_FIRST_ROW}:Q{DUMP_FIRST_ROW + DUMP_ROWS - 1}", {"validate": "list", "source": "=TaskIDs", "ignore_blank": True})
    dump_count_row = DUMP_FIRST_ROW + DUMP_ROWS + 1
    sh_today.write(dump_count_row - 1, 13, L["dump_open"], F["metric_label"])
    dump_count_formula = f'=COUNTIFS($N${DUMP_FIRST_ROW}:$N${DUMP_FIRST_ROW + DUMP_ROWS - 1},"<>",$R${DUMP_FIRST_ROW}:$R${DUMP_FIRST_ROW + DUMP_ROWS - 1},FALSE)'
    write_formula(sh_today, dump_count_row - 1, 14, dump_count_formula, F["metric_value"], 1)

    # Main occurrence ledger header and all fixed occurrence rows.
    for c, label in enumerate(L["occ_headers"]):
        sh_today.write(TODAY_HEADER_ROW - 1, c, label, F["header"])
    # Lookup formulas and caches are written for one-off rows first.
    energy_rank_lookup = lambda energy_cell: f'IFERROR(INDEX({col_range(settings_name, 2, 8, 10)},MATCH({energy_cell},{col_range(settings_name, 1, 8, 10)},0)),0)'
    for idx in range(TASK_SLOTS):
        row = occ_oneoff_first + idx
        tid = f"T-{idx + 1:04d}"
        demo = tasks.get(tid)
        task_match = f'MATCH({xstr(tid)},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0)'
        task_title_lookup = f'INDEX({col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},{task_match})'
        task_title_is_blank = f'ISBLANK({task_title_lookup})'
        occid_formula = f'=IF({task_title_is_blank},"",{xstr(tid + "|ONCE")})'
        task_id_formula = f'=IF({task_title_is_blank},"",{xstr(tid)})'
        fields = {
            2: (f'=IF($B{row}="","",{task_title_lookup})', demo["title"] if demo else "", F["formula"]),
            3: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 3, TASK_FIRST_ROW, task_last)},{task_match}))', demo["project"] if demo else "", F["formula"]),
            4: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 4, TASK_FIRST_ROW, task_last)},{task_match}))', demo["category"] if demo else "", F["formula"]),
            5: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 5, TASK_FIRST_ROW, task_last)},{task_match}))', demo["priority"] if demo else "", F["formula"]),
            6: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 6, TASK_FIRST_ROW, task_last)},{task_match}))', demo["energy"] if demo else "", F["formula"]),
            7: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 7, TASK_FIRST_ROW, task_last)},{task_match}))', demo["estimate"] if demo else "", F["formula_num"]),
            8: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 14, TASK_FIRST_ROW, task_last)},{task_match}))', date_to_excel(min([x for x in (demo["planned"], demo["due"]) if x], default=today_date)) if demo and (demo["planned"] or demo["due"]) else "", F["formula_date"]),
            9: (f'=IF($B{row}="", "",INDEX({col_range(tasks_name, 10, TASK_FIRST_ROW, task_last)},{task_match}))', demo["stage"] if demo else "", F["formula"]),
            10: (f'=IF($A{row}="","",{xstr(L["type_oneoff"])})', L["type_oneoff"] if demo and not demo["repeat_id"] else "", F["formula"]),
            13: (f'=IF($B{row}="", "",{energy_rank_lookup(f"INDEX({col_range(tasks_name, 6, TASK_FIRST_ROW, task_last)},{task_match})")})', L["energy_labels"].index(demo["energy"]) + 1 if demo else "", F["formula_num"]),
            16: (f'=IF($B{row}="","","")', "", F["formula"]),
            17: ('=""', "", F["formula"]),
        }
        # A and B must be available to downstream formulas before display fields.
        write_formula(sh_today, row - 1, 0, occid_formula, F["formula"], (tid + "|ONCE") if demo and not demo["repeat_id"] else "")
        write_formula(sh_today, row - 1, 1, task_id_formula, F["formula"], tid if demo else "")
        for col0, (formula, cached, form) in fields.items():
            write_formula(sh_today, row - 1, col0, formula, form, cached)
        # Done checkbox and completion date are the canonical inputs for this occurrence.
        sh_today.insert_checkbox(row - 1, 11, False, F["checkbox"])
        sh_today.write_blank(row - 1, 12, None, F["input_date"])
        # Show-today calculation: strict energy threshold and soft carry-forward.
        show_formula = (
            f'=AND($A{row}<>"",$L{row}<>TRUE,$J{row}={xstr(L["stage_next"])},$I{row}<>"",'
            f'$I{row}<=TODAY(),$N{row}<=$F$4,$K{row}={xstr(L["type_oneoff"])})'
        )
        show_cache = bool(demo and not demo["repeat_id"] and demo["stage"] == L["stage_next"] and min([x for x in (demo["planned"], demo["due"]) if x], default=None) and min([x for x in (demo["planned"], demo["due"]) if x], default=None) <= today_date and L["energy_labels"].index(demo["energy"]) + 1 <= 2)
        write_formula(sh_today, row - 1, 14, show_formula, F["formula"], show_cache)
        # State and score.
        state_formula = f'=IF($A{row}="","",IF($L{row}=TRUE,IF($M{row}="",{xstr(L["status_done"] + " — " + L["stamp_warning"])},{xstr(L["status_done"])}),IF($J{row}={xstr(L["stage_cancelled"])},{xstr(L["status_cancelled"])},IF($J{row}={xstr(L["stage_waiting"])},{xstr(L["status_waiting"])},IF($I{row}="",{xstr(L["status_no_date"])},IF($I{row}<TODAY(),{xstr(L["status_carried"])},IF($I{row}=TODAY(),{xstr(L["status_today"])},{xstr(L["status_planned"])})))))))'
        state_cache = (L["status_today"] if demo and min([x for x in (demo["planned"], demo["due"]) if x], default=None) == today_date else L["status_planned"]) if demo and not demo["repeat_id"] else ""
        write_formula(sh_today, row - 1, 15, state_formula, F["formula"], state_cache)
        repeatid_formula = '=""'
        write_formula(sh_today, row - 1, 16, repeatid_formula, F["formula"], "")
        write_formula(sh_today, row - 1, 17, '=""', F["formula_num"], "")
        score_formula = f'=IF($O{row},$N{row}*1000000+$H{row}*1000+IF($F{row}={xstr(L["priority_labels"][0])},1,IF($F{row}={xstr(L["priority_labels"][1])},2,3))*10+ROW()/1000000,"")'
        score_cache = (L["energy_labels"].index(demo["energy"]) + 1) * 1000000 + demo["estimate"] * 1000 + (L["priority_labels"].index(demo["priority"]) + 1) * 10 + row / 1000000 if show_cache and demo else ""
        write_formula(sh_today, row - 1, 18, score_formula, F["formula_num"], score_cache)
        stamp_formula = f'=AND($A{row}<>"",$L{row}=TRUE,$M{row}="")'
        write_formula(sh_today, row - 1, 19, stamp_formula, F["formula"], False)

    # Formula construction for recurring occurrence blocks.
    repeat_id_col = 17
    for ridx in range(REPEAT_SLOTS):
        repeat_id = f"R-{ridx + 1:03d}"
        config = repeat_configs.get(repeat_id, {})
        for instance in range(1, REPEAT_HORIZON + 1):
            row = occ_repeat_first + ridx * REPEAT_HORIZON + (instance - 1)
            rep_match = f'MATCH({xstr(repeat_id)},{col_range(repeats_name, 1, REPEAT_FIRST_ROW, repeat_last)},0)'
            rep_active = f'INDEX({col_range(repeats_name, 3, REPEAT_FIRST_ROW, repeat_last)},{rep_match})'
            rep_taskid = f'INDEX({col_range(repeats_name, 2, REPEAT_FIRST_ROW, repeat_last)},{rep_match})'
            rep_frequency = f'INDEX({col_range(repeats_name, 4, REPEAT_FIRST_ROW, repeat_last)},{rep_match})'
            rep_every = f'MAX(1,IFERROR(INDEX({col_range(repeats_name, 5, REPEAT_FIRST_ROW, repeat_last)},{rep_match}),1))'
            rep_weekday = f'IFERROR(INDEX({col_range(repeats_name, 7, REPEAT_FIRST_ROW, repeat_last)},{rep_match}),1)'
            rep_dom = f'IFERROR(INDEX({col_range(repeats_name, 8, REPEAT_FIRST_ROW, repeat_last)},{rep_match}),0)'
            rep_start = f'INDEX({col_range(repeats_name, 9, REPEAT_FIRST_ROW, repeat_last)},{rep_match})'
            rep_end = f'INDEX({col_range(repeats_name, 10, REPEAT_FIRST_ROW, repeat_last)},{rep_match})'
            rep_end_blank = f'ISBLANK(INDEX({col_range(repeats_name, 10, REPEAT_FIRST_ROW, repeat_last)},{rep_match}))'
            repeat_task_valid = f'IFERROR(NOT(ISBLANK(INDEX({col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},MATCH({rep_taskid},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0)))),FALSE)'
            repeat_id_formula = f'=IF(AND({rep_active}=TRUE,{repeat_task_valid}),{xstr(repeat_id)},"")'
            task_id_formula = f'=IF($Q{row}="","",{rep_taskid})'
            # Recurrence dates: daily interval, one weekday every N weeks, or monthly day.
            cycle = f'EDATE({rep_start},({instance}-1)*{rep_every})'
            monthly_day = f'MIN(IF({rep_dom}=0,DAY({rep_start}),{rep_dom}),DAY(EOMONTH({cycle},0)))'
            monthly_date = f'DATE(YEAR({cycle}),MONTH({cycle}),{monthly_day})'
            weekly_date = f'{rep_start}+MOD({rep_weekday}-WEEKDAY({rep_start},2),7)+7*{rep_every}*({instance}-1)'
            daily_date = f'{rep_start}+({instance}-1)*{rep_every}'
            candidate_date = f'IF({rep_frequency}={xstr(L["freq_labels"][0])},{daily_date},IF({rep_frequency}={xstr(L["freq_labels"][1])},IF({rep_weekday}="","",{weekly_date}),IF({rep_frequency}={xstr(L["freq_labels"][2])},{monthly_date},"")))'
            schedule_formula = f'=IF(OR($Q{row}="",NOT(ISNUMBER({rep_start})),{rep_start}<=0),"",IF({candidate_date}="","",IF(OR({rep_end_blank},{candidate_date}<={rep_end}),{candidate_date},"")))'
            # Meta data comes from the task master by stable TaskID, so sorting a source sheet is safe.
            task_match = f'MATCH($B{row},{col_range(tasks_name, 1, TASK_FIRST_ROW, task_last)},0)'
            task_lookup = lambda c: f'INDEX({col_range(tasks_name, c, TASK_FIRST_ROW, task_last)},{task_match})'
            occ_id_formula = f'=IF(OR($B{row}="",$I{row}=""),"",$Q{row}&"|"&TEXT($R{row},"0000"))'
            formula_map = {
                0: (occ_id_formula, "", F["formula"]),
                1: (task_id_formula, config.get("task_id", "") if config.get("active") else "", F["formula"]),
                2: (f'=IF($B{row}="","",{task_lookup(2)})', tasks.get(config.get("task_id", ""), {}).get("title", "") if config.get("active") else "", F["formula"]),
                3: (f'=IF($B{row}="","",{task_lookup(3)})', tasks.get(config.get("task_id", ""), {}).get("project", "") if config.get("active") else "", F["formula"]),
                4: (f'=IF($B{row}="","",{task_lookup(4)})', tasks.get(config.get("task_id", ""), {}).get("category", "") if config.get("active") else "", F["formula"]),
                5: (f'=IF($B{row}="","",{task_lookup(5)})', tasks.get(config.get("task_id", ""), {}).get("priority", "") if config.get("active") else "", F["formula"]),
                6: (f'=IF($B{row}="","",{task_lookup(6)})', tasks.get(config.get("task_id", ""), {}).get("energy", "") if config.get("active") else "", F["formula"]),
                7: (f'=IF($B{row}="","",{task_lookup(7)})', tasks.get(config.get("task_id", ""), {}).get("estimate", "") if config.get("active") else "", F["formula_num"]),
                8: (schedule_formula, "", F["formula_date"]),
                9: (f'=IF($B{row}="","",{task_lookup(10)})', tasks.get(config.get("task_id", ""), {}).get("stage", "") if config.get("active") else "", F["formula"]),
                10: (f'=IF($A{row}="","",{xstr(L["type_repeat"])})', L["type_repeat"] if config.get("active") else "", F["formula"]),
                13: (f'=IF($B{row}="","",{task_lookup(15)})', L["energy_labels"].index(tasks.get(config.get("task_id", ""), {}).get("energy", L["energy_labels"][0])) + 1 if config.get("active") else "", F["formula_num"]),
            }
            # For the demo repeat, populate cached date/name only on valid scheduled dates.
            cached_date = None
            if config.get("active"):
                cached_date = repeat_occurrence_date(config["frequency"], config["start"], config["interval"], config["weekday_rank"], config["day_of_month"], instance)
                if config.get("end") and cached_date and cached_date > config["end"]:
                    cached_date = None
            # Correct cached occurrence ID after the schedule date is known.
            cached_occid = f"{repeat_id}|{instance:04d}" if cached_date and config.get("active") else ""
            for col0, (formula, cached, form) in formula_map.items():
                if col0 == 0:
                    cached = cached_occid
                elif col0 == 8:
                    cached = date_to_excel(cached_date) if cached_date else ""
                write_formula(sh_today, row - 1, col0, formula, form, cached)
            # K (type) formula above depends on A, which depends on I; all are non-circular.
            sh_today.insert_checkbox(row - 1, 11, False, F["checkbox"])
            sh_today.write_blank(row - 1, 12, None, F["input_date"])
            # N (energy rank) is a task lookup; O is visible only for the next due occurrence.
            repeat_next_ref = cell_ref(repeats_name, 11, REPEAT_FIRST_ROW + ridx)
            show_formula = (
                f'=AND($A{row}<>"",$L{row}<>TRUE,$J{row}={xstr(L["stage_next"])},$I{row}<>"",'
                f'$I{row}<=TODAY(),$N{row}<=$F$4,$I{row}={repeat_next_ref})'
            )
            is_next_demo = bool(config.get("active") and instance == 1 and cached_date == today_date)
            show_cache = is_next_demo and tasks.get(config.get("task_id", ""), {}).get("energy") in L["energy_labels"][:2]
            write_formula(sh_today, row - 1, 14, show_formula, F["formula"], show_cache)
            state_formula = f'=IF($A{row}="","",IF($L{row}=TRUE,IF($M{row}="",{xstr(L["status_done"] + " — " + L["stamp_warning"])},{xstr(L["status_done"])}),IF($I{row}<TODAY(),{xstr(L["status_carried"])},IF($I{row}=TODAY(),{xstr(L["status_repeat_due"])},{xstr(L["status_repeat_future"])}))))'
            state_cache = L["status_repeat_due"] if cached_date == today_date and config.get("active") else (L["status_repeat_future"] if cached_date else "")
            write_formula(sh_today, row - 1, 15, state_formula, F["formula"], state_cache)
            write_formula(sh_today, row - 1, 16, repeat_id_formula, F["formula"], repeat_id if config.get("active") else "")
            sh_today.write_number(row - 1, 17, instance, F["id"])
            score_formula = f'=IF($O{row},$N{row}*1000000+$H{row}*1000+IF($F{row}={xstr(L["priority_labels"][0])},1,IF($F{row}={xstr(L["priority_labels"][1])},2,3))*10+ROW()/1000000,"")'
            score_cache = (L["energy_labels"].index(tasks[config["task_id"]]["energy"]) + 1) * 1000000 + tasks[config["task_id"]]["estimate"] * 1000 + (L["priority_labels"].index(tasks[config["task_id"]]["priority"]) + 1) * 10 + row / 1000000 if show_cache else ""
            write_formula(sh_today, row - 1, 18, score_formula, F["formula_num"], score_cache)
            write_formula(sh_today, row - 1, 19, f'=AND($A{row}<>"",$L{row}=TRUE,$M{row}="")', F["formula"], False)

    # Ledger filter and visual cues. The user can reapply the filter after a date,
    # energy or checkbox edit if the spreadsheet app does not refresh formula filters.
    sh_today.autofilter(TODAY_HEADER_ROW - 1, 0, occ_last - 1, len(L["occ_headers"]) - 1)
    sh_today.filter_column(14, "x == TRUE")
    sh_today.freeze_panes(TODAY_HEADER_ROW - 1, 2)
    sh_today.set_row(TODAY_HEADER_ROW - 1, 38)
    sh_today.conditional_format(f"A{TODAY_FIRST_ROW}:T{occ_last}", {"type": "formula", "criteria": f"=$O{TODAY_FIRST_ROW}=TRUE", "format": F["good"]})
    sh_today.conditional_format(f"T{TODAY_FIRST_ROW}:T{occ_last}", {"type": "cell", "criteria": "==", "value": True, "format": F["warning_input"]})
    sh_today.conditional_format(f"I{TODAY_FIRST_ROW}:I{occ_last}", {"type": "formula", "criteria": f'=AND($I{TODAY_FIRST_ROW}<TODAY(),$I{TODAY_FIRST_ROW}<>"",$L{TODAY_FIRST_ROW}<>TRUE)', "format": F["warning_input"]})
    sh_today.conditional_format(f"L{TODAY_FIRST_ROW}:L{occ_last}", {"type": "cell", "criteria": "==", "value": True, "format": F["good"]})
    sh_today.freeze_panes(TODAY_HEADER_ROW, 2)
    sh_today.set_landscape()
    sh_today.fit_to_pages(1, 0)
    sh_today.print_area(0, 0, TODAY_HEADER_ROW + 24, 19)

    # ----- Analytics sheet -----
    sh_analytics.hide_gridlines(2)
    sh_analytics.set_tab_color(PALETTE["coral"])
    sh_analytics.set_zoom(90)
    sh_analytics.set_column("A:A", 18)
    sh_analytics.set_column("B:D", 20)
    sh_analytics.set_column("E:E", 4)
    sh_analytics.set_column("F:L", 16)
    sh_analytics.merge_range("A1:L1", L["analytics_title"], F["title"])
    sh_analytics.merge_range("A2:L2", L["analytics_note"], F["subtitle"])
    # KPI rows.
    log_done = col_range(today_name, 12, TODAY_FIRST_ROW, occ_last)
    log_completed = col_range(today_name, 13, TODAY_FIRST_ROW, occ_last)
    log_estimate = col_range(today_name, 8, TODAY_FIRST_ROW, occ_last)
    log_category = col_range(today_name, 5, TODAY_FIRST_ROW, occ_last)
    log_energy = col_range(today_name, 7, TODAY_FIRST_ROW, occ_last)
    log_show = col_range(today_name, 15, TODAY_FIRST_ROW, occ_last)
    week_start_formula = "TODAY()-WEEKDAY(TODAY(),2)+1"
    month_start_formula = "EOMONTH(TODAY(),-1)+1"
    month_end_formula = "EOMONTH(TODAY(),0)+1"
    kpi_formulas = [
        f'=COUNTIFS({log_completed},">="&{week_start_formula},{log_completed},"<"&{week_start_formula}+7,{log_done},TRUE)',
        f'=COUNTIFS({log_completed},">="&{month_start_formula},{log_completed},"<"&{month_end_formula},{log_done},TRUE)',
        f'=COUNTIFS({log_completed},">="&TODAY()-29,{log_completed},"<"&TODAY()+1,{log_done},TRUE)',
        f'=COUNTIF({log_show},TRUE)',
        f'=COUNTIF({col_range(today_name, 20, TODAY_FIRST_ROW, occ_last)},TRUE)',
        f'=COUNTIFS({col_range(tasks_name, 10, TASK_FIRST_ROW, task_last)},{xstr(L["stage_waiting"])},{col_range(tasks_name, 2, TASK_FIRST_ROW, task_last)},"<>")',
    ]
    for i, label in enumerate(L["analytics_kpis"]):
        col = (i % 3) * 4
        row0 = 3 + (i // 3) * 3
        sh_analytics.merge_range(row0, col, row0, col + 2, label, F["metric_label"])
        write_formula(sh_analytics, row0 + 1, col, kpi_formulas[i], F["metric_value"], 0)
    # 30-day trend table.
    sh_analytics.write("A10", L["chart_day"], F["header"])
    sh_analytics.write("B10", L["chart_count"], F["header"])
    sh_analytics.write("C10", L["chart_minutes"], F["header"])
    for idx in range(30):
        row = 11 + idx
        date_formula = f'=TODAY()-{29-idx}'
        write_formula(sh_analytics, row - 1, 0, date_formula, F["formula_date"], date_to_excel(today_date - timedelta(days=29 - idx)))
        count_formula = f'=COUNTIFS({log_completed},">="&A{row},{log_completed},"<"&A{row}+1,{log_done},TRUE)'
        mins_formula = f'=SUMIFS({log_estimate},{log_completed},">="&A{row},{log_completed},"<"&A{row}+1,{log_done},TRUE)'
        write_formula(sh_analytics, row - 1, 1, count_formula, F["formula_num"], 0)
        write_formula(sh_analytics, row - 1, 2, mins_formula, F["formula_num"], 0)
    # Current-month category and energy tables.
    sh_analytics.write("A44", L["chart_category"], F["chart_header"])
    sh_analytics.write("A45", L["category_label"], F["header"])
    sh_analytics.write("B45", L["chart_count"], F["header"])
    for idx, category in enumerate(L["categories"], start=46):
        settings_row = 8 + idx - 46
        sh_analytics.write(idx - 1, 0, category, F["table_text"])
        formula = f'=COUNTIFS({log_category},$A{idx},{log_completed},">="&{month_start_formula},{log_completed},"<"&{month_end_formula},{log_done},TRUE)'
        write_formula(sh_analytics, idx - 1, 1, formula, F["formula_num"], 0)
    sh_analytics.write("D45", L["energy"], F["header"])
    sh_analytics.write("E45", L["chart_count"], F["header"])
    for idx, energy in enumerate(L["energy_labels"], start=46):
        sh_analytics.write(idx - 1, 3, energy, F["table_text"])
        formula = f'=COUNTIFS({log_energy},$D{idx},{log_completed},">="&{month_start_formula},{log_completed},"<"&{month_end_formula},{log_done},TRUE)'
        write_formula(sh_analytics, idx - 1, 4, formula, F["formula_num"], 0)
    # Charts.
    daily_chart = wb.add_chart({"type": "line"})
    daily_chart.add_series({
        "name": L["chart_count"],
        "categories": [analytics_name, 10, 0, 39, 0],
        "values": [analytics_name, 10, 1, 39, 1],
        "line": {"color": PALETTE["teal"], "width": 2.25},
        "marker": {"type": "circle", "size": 4, "border": {"color": PALETTE["teal_dark"]}, "fill": {"color": PALETTE["teal"]}},
    })
    daily_chart.set_title({"name": L["chart_daily"], "name_font": {"color": PALETTE["navy"], "size": 12}})
    daily_chart.set_legend({"none": True})
    daily_chart.set_y_axis({"min": 0, "major_gridlines": {"visible": True, "line": {"color": "#E5EAF2"}}})
    daily_chart.set_x_axis({"date_axis": True, "num_format": "dd.mm" if lang == "ru" else "mmm d", "label_position": "low"})
    daily_chart.set_size({"width": 700, "height": 300})
    sh_analytics.insert_chart("F10", daily_chart)
    cat_chart = wb.add_chart({"type": "column"})
    cat_chart.add_series({
        "name": L["chart_count"],
        "categories": [analytics_name, 45, 0, 49, 0],
        "values": [analytics_name, 45, 1, 49, 1],
        "fill": {"color": PALETTE["teal"]},
        "border": {"none": True},
    })
    cat_chart.set_title({"name": L["chart_category"]})
    cat_chart.set_legend({"none": True})
    cat_chart.set_y_axis({"min": 0, "major_gridlines": {"visible": True, "line": {"color": "#E5EAF2"}}})
    cat_chart.set_size({"width": 520, "height": 270})
    sh_analytics.insert_chart("F29", cat_chart)
    sh_analytics.freeze_panes(3, 0)

    # Add input comments and workbook navigation defaults.
    sh_today.activate()
    sh_today.select()
    sh_today.set_top_left_cell("A1")
    sh_tasks.set_top_left_cell("A1")
    sh_projects.set_top_left_cell("A1")
    sh_repeats.set_top_left_cell("A1")
    sh_analytics.set_top_left_cell("A1")
    sh_settings.set_top_left_cell("A1")

    # Save and return. XlsxWriter writes modern in-cell Excel checkbox controls;
    # formulas depend only on their underlying TRUE/FALSE values.
    wb.close()
    return out_path


def main() -> None:
    print(f"Building with XlsxWriter {xlsxwriter.__version__}; recurring horizon={REPEAT_HORIZON} occurrences/template")
    for language in ("ru", "en"):
        out = make_workbook(language)
        print(f"Wrote {out.relative_to(ROOT)} ({out.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
