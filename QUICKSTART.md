# Quick start / Быстрый старт

## Русский

1. Откройте `ADHD_Focus_RU.xlsx` и начните с листа **Сегодня**. В книге есть помеченные `[DEMO]` примеры — замените их или очистите поля ввода.
2. Голубые ячейки — ввод, серые — формулы. Не удаляйте строки и фиксированные ID: пустые слоты можно использовать повторно.
3. На листе **Все задачи** заполните название, проект, категорию, приоритет, требуемую энергию и оценку в минутах. Для показа на сегодня установите этап **Готова** и задайте плановую дату или дедлайн. У задачи уже есть постоянный `TaskID`.
4. На листе **Сегодня** выберите доступную энергию и заполните до трёх ID фокуса. Журнал вхождений ниже — рабочий список с галочками; в фильтре **Показывать сегодня?** оставьте `TRUE`. Просроченное показывается мягко и не меняет исходную дату.
5. После отметки галочкой один раз внесите фактическую дату в столбец **Выполнено**. Так недельная/месячная аналитика остаётся точной. На большинстве клавиатур текущую дату можно вставить как значение сочетанием `Ctrl+;` (на Mac в Google Sheets — `⌘+;`).
6. Для повтора на листе **Повторяющиеся** выберите `TaskID`, включите шаблон, задайте частоту, интервал и дату начала. Поддерживаются ежедневные, еженедельные (один день недели) и ежемесячные повторы. Следующее незавершённое вхождение появится в сегодняшнем журнале автоматически.
7. В **Brain Dump** можно быстро записать мысль. Создание задачи из записи — вручную: заполните свободный слот на листе «Все задачи», укажите TaskID в Brain Dump и отметьте «Разобрано?».
8. Если после смены даты, уровня энергии или галочки список не обновился, заново примените фильтр к колонке **Показывать сегодня?**. В Excel это может потребоваться, потому что фильтры не всегда автоматически повторно вычисляются после изменения формул.

**Вместимость шаблона:** 200 слотов задач, 30 проектов, 20 шаблонов повторов и до 1 826 вхождений на шаблон (примерно пять лет). На листе «Повторяющиеся» есть предупреждение о приближении конца горизонта.

### Google Sheets

Формулы используют базовые функции Excel 365/Google Sheets. Современные Excel-галочки при импорте могут отображаться как `TRUE/FALSE`. Если так произошло, выделите столбец **Готово?** на листе «Сегодня» и выберите **Вставка → Флажок**; оставьте логические значения `TRUE/FALSE`. Аналогично можно включить флажки для Brain Dump и поля «Активно?» на листе повторов.

---

## English

1. Open `ADHD_Focus_EN.xlsx` and start on **Today**. The workbook contains `[DEMO]` examples—replace them or clear their input cells.
2. Blue cells are inputs; gray cells are formulas. Do not delete rows or fixed IDs. Reuse empty slots instead.
3. On **All Tasks**, enter the title, project, category, priority, energy needed, and estimate in minutes. Set the stage to **Next** and add a planned date or due date to surface a task today. Each row already has a permanent `TaskID`.
4. On **Today**, choose your available energy and fill up to three focus IDs. The occurrence ledger below is the live checkbox list; leave the **Show today?** filter set to `TRUE`. Overdue work is shown gently without changing its original date.
5. After checking Done, enter the actual date once in **Completed on**. This keeps weekly/monthly analytics accurate. On most keyboards, `Ctrl+;` inserts the current date as a value (`⌘+;` on Mac in Google Sheets).
6. To create a repeat, choose a `TaskID` on **Recurring**, enable the template, and set its frequency, interval, and start date. Daily, weekly (one weekday), and monthly rules are supported. The next unfinished occurrence appears in the Today ledger automatically.
7. Use **Brain Dump** for quick capture. Promoting an item to a task is manual: fill an empty slot on **All Tasks**, enter its TaskID in Brain Dump, then mark it processed.
8. If the list does not refresh after changing the date, energy, or a checkbox, reapply the filter on **Show today?**. Excel may not automatically reapply filters when formula results change.

**Template capacity:** 200 task slots, 30 projects, 20 repeat templates, and up to 1,826 occurrences per template (about five years). The Recurring sheet warns when the horizon is getting close.

### Google Sheets

Formulas use standard Excel 365/Google Sheets functions. Modern Excel checkboxes may import as `TRUE/FALSE` values. If so, select the **Done?** column on Today and choose **Insert → Checkbox**, keeping the underlying values boolean. The same can be done for Brain Dump and the **Active?** column on Recurring.
