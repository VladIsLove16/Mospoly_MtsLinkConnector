# Подключение clasp к GitHub Actions

**Актуальная инструкция по тестовому и рабочему окружению:**
[`DEPLOYMENT.md`](DEPLOYMENT.md).

Теперь предусмотрены две независимые среды:

- `Deploy Apps Script to test` — публикация тестовых исходников из доверенной
  ветки `staging` либо ручной запуск из `staging` / `main`.
- `Deploy Apps Script (manual production release)` — только ручная публикация
  или откат из `main`, с подтверждённым SHA и резервной копией.

Старый одноразовый workflow от 24 октября удалён из активных GitHub Actions;
он остался в истории Git. Автоматическое обновление **рабочего** Apps Script
при `push` в `main` отключено.

Локальный `clasp login` **не создаёт** секреты в GitHub. Владелец должен
настроить `CLASP_TEST_SCRIPT_ID`, `CLASPRC_TEST_JSON` для теста и
`CLASP_SCRIPT_ID`, `CLASPRC_JSON` для рабочего проекта в GitHub Secrets.
Не отправляйте OAuth-файл или токены в чат/репозиторий.

При отсутствии поддержки Environments в тарифе GitHub необходимые значения
допустимо задать в **Repository secrets** и **Repository variables**.
Для рабочего релиза по-прежнему требуется отдельное ручное действие,
совпадающий Git SHA и `CLASP_DEPLOY_ENABLED=true`.
