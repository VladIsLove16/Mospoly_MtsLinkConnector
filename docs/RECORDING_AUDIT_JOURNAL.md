# Recording automation audit in the existing "МТС Журнал"

This change keeps **the same "МТС Журнал" sheet** used by full-cycle automation.
No second audit sheet is created, and the original five columns stay in place:

| Column | Meaning |
| --- | --- |
| Время | Timestamp of audit observation (a real spreadsheet datetime) |
| ID запуска | Full-cycle ID or the 10-minute poll identifier |
| Этап | Full-cycle stage, `записи`, or `автопроверка` |
| Результат | Started, completed, uploaded, skipped, idle, or error |
| Сообщение | Non-sensitive summary and counts |
| Дата | Real spreadsheet date (Moscow local calendar day) for date-condition filters |
| Тип операции | `Полный цикл`, `Проверка 10 мин`, `Конвертация MP4`, `Загрузка Яндекс` |
| ID записи | MTS record ID, when the entry relates to one record |
| Аккаунт | Account from the recording journal, when available |
| Источник | `расписание`, `автоматизация`, or `МТС/Яндекс` |

New columns are **appended, never inserted into the first five or over pre-existing
custom columns**. Existing data is preserved. When an existing basic filter
covers only the original columns, it is expanded and its column criteria are
restored. Saved Google Sheets filter views are not changed.

## Recorded events

- **Every enabled poll during Moscow business hours**: one row for the
  successful run, idle queue, skipped run due to a busy full cycle, or failure.
  A successful poll includes how many MP4 conversions were checked and
  confirmed, how many new conversions were started, and how many Yandex
  uploads were initiated, checked, and confirmed.
- **One record-specific event on a state transition**: conversion started;
  MP4 first confirmed as completed; Yandex upload request accepted;
  Yandex file first verified by resource type and size.
- **Full-cycle runs**: existing stage start, continuation, success, and error
  records remain in the same sheet.

The event timestamp is when the connector **observed or confirmed** the state,
not an asserted exact server-side completion time. Events are not duplicated
on subsequent confirmation checks of an already completed record.

No OAuth token, temporary download URL, or Yandex operation secret is stored
in the audit. Failure to append an audit row is logged in Apps Script and
**never retries or fails an already successful external API operation**.

## How to filter

Open **МТС Журнал** and use the filter dropdowns on the heading row:

- `Дата` -> date conditions, e.g. **is after** or **is between**
- `Тип операции` -> **Конвертация MP4**, **Загрузка Яндекс**, or **Проверка 10 мин**
- `Результат` -> **готово**, **подтверждено**, **выполнено**, **нет задач**, or **ошибка**
- `ID записи` / `Аккаунт` -> narrow to one recording or owner
- `Источник` -> distinguish scheduler checks from recording events and full cycles

The 10-minute trigger only performs work from **09:00 to 18:00 Europe/Moscow,
Monday–Friday**. The audit deliberately does not flood the journal with
idle checks at night or on weekends. For raw trigger invocation history,
including out-of-hours skips, use **Apps Script -> Executions**.

This logging change does not enable scheduling, public sharing, or automatic
deletion. It is released to TEST Apps Script first and remains separate from
the unfinished historical queue discovery PR #26.

## Run identifiers and production data migrations

New recording scheduler run IDs use **Moscow local time** with millisecond
precision so they can be visually compared with the journal time:

```text
poll-02.11.2026_14-39-05-814
discover-02.11.2026_14-39-05-814
```

The `Время` column is a real spreadsheet timestamp of when the event was
written; the timestamp inside the run ID is when execution started. Seconds
may differ when an operation lasts several seconds.

**Historical IDs are intentionally immutable.** Existing values such as
`poll-2026-11-02T11:39:05.814Z` remain valid correlation keys and do not
need a migration for this display-only change. Full-cycle UUIDs also remain
unchanged. No extra menu action is introduced.

For future changes to stored business data, use a dedicated reviewed,
versioned and idempotent migration script with a dry run, snapshot/backup,
checkpointing, tests and a controlled production execution (not a growing
collection of menu commands). Never run a data backfill during ordinary
10-minute polls, and never rewrite audit IDs merely for presentation.
