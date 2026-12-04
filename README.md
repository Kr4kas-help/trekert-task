# ADHD Focus — Smart Task Tracker

Готовые книги Excel / Ready-to-use Excel workbooks:

- [Скачать обе версии и инструкцию / Download both versions and guide (ZIP)](ADHD_Focus_RU_EN.zip)
- [Русская версия — ADHD_Focus_RU.xlsx](ADHD_Focus_RU.xlsx)
- [English version — ADHD_Focus_EN.xlsx](ADHD_Focus_EN.xlsx)

Для пользователя: [быстрый старт / quick start](QUICKSTART.md). Архитектура, формулы и критерии проверки: [план реализации / implementation plan](IMPLEMENTATION_PLAN.md).

Пересобрать книги после изменения формул или переводов:

```bash
python -m pip install -r requirements.txt
python scripts/build_workbooks.py
```

Книги формульные и без макросов. Галочки на листе «Сегодня» записывают статус в журнал вхождений; для точной аналитики дата выполнения вносится как постоянное значение. После смены фильтров при необходимости нажмите «Повторно применить фильтр».
