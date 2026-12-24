# ExchangeReSearch

Класс: A

Прежнее имя - EXRESearcher; настройки и журнал остались в `%APPDATA%\EXRESearcher`. Версия 2 пишется заново: решения - `docs/decisions.md`, проект - `docs/design.md` (обязателен), факты со стенда - `docs/lab-facts.md`. Старая программа есть только под тегом `v1.4.0`.

## Overview
Окно на WPF для разбора фишинга: найти письмо во всех ящиках Exchange 2019 и SE, скопировать в карантин, удалить и доказать, что его нет. Готовы задачи 1-5 раздела 12 проекта: окно, подключение, настройки, журнал, права оператора, клиент EWS, который только читает, поиск на вкладках Incident и Mailbox, список доставки, план удаления и папка инцидента. **Копирования и удаления нет.**

## Quick Start
```powershell
powershell.exe -ExecutionPolicy Bypass -File .\ExchangeReSearch.ps1
Invoke-Pester -Path ./tests/
```

## Architecture

- `ExchangeReSearch.ps1` - проверки запуска (WPF, STA), загрузка файлов, список вкладок.
- `lib/` - без элементов окна:
  - `Remote.ps1` - удалённая сессия и модуль для заданий; `$script:ExchangeCommands` - какие команды берутся из сессии
  - `Connection.ps1`, `AppState.ps1`, `Requests.ps1`, `AsyncRunner.ps1` - подключение, состояние, запросы, задания в runspace
  - `Ews.ps1` - единственный выход к EWS: запросы, сертификат, ожидание занятого сервера, адрес; `MailboxSearch.ps1` - условия, поиск по ящику и по списку ящиков; `Rights.ps1` - Check rights
  - `Tracking.ps1` - кому доставлено, список ящиков; `Workers.ps1` - несколько потоков внутри одного задания; `Incident.ps1` - состояния, тексты и строки таблиц поиска
  - `Journal.ps1` - папка инцидента: права, замок, `journal.jsonl`, файлы с SHA-256; `Plan.ps1` - план, его срок и состояния, чтение инцидента после перезапуска
  - `Settings.ps1` - `settings.json` и журнал оператора; `Csv.ps1` - защита от формул; `Views.ps1` - тексты и таблицы
- `gui/` - `Shell.ps1` (шапка, Problems, Jobs, клавиши), `Tables.ps1`, `Dialogs.ps1`, `Problems.ps1`, `XamlLoader.ps1`, `Search.ps1` (один поиск для Incident и Mailbox: запуск, остановка, журнал, состояние), `Plan.ps1` (шаг Plan, запись инцидента, незаконченные инциденты), `tabs/`, `xaml/`. Цвета, шрифты и высоты - только в `Theme.xaml`.
- Вкладки по порядку: Incident, Mailbox, Export, Cleanup, eDiscovery, Audit, Settings. Export, Cleanup и eDiscovery - `tabs/Planned.ps1`: только XAML, целиком выключенный.

- `scripts/New-OperatorRoleGroup.ps1` - группа ролей операторов и урезанная роль `ExchangeReSearch Server List`, запускает администратор Exchange, окну не нужен.

## Правила

- Только удалённая сессия. Snap-in не загружается никогда: он обходит роли.
- Чего ещё нет, то выключено и говорит об этом словами. Результат не изображается.
- Действие оператора: запись `STARTED` в журнал, действие, запись `OK` или `FAILED`, у поиска ещё `INCOMPLETE` и `STOPPED`. Нет записи - нет действия (`Write-ShellLog`).
- К EWS ходит только `Invoke-EwsRequest`, и только с операциями из `$script:EwsOperations`. Новая операция - решение в `docs/decisions.md` и правка теста.
- Ящик `Checked`, только если каждая папка дочитана до последней страницы и два прохода подряд дали одни и те же папки и письма. Любой другой исход - `NotChecked` с `Kind` и причиной, даже если что-то найдено.
- `Found` - только точные совпадения, `NotExact` - письма с другим MessageId, в котором искомый лишь часть. Действовать можно только над `Found`; ящик с `NotExact` не чистый. Признак `Cut` (заголовок от 255 знаков обрезан): копия и удаление отказываются, пока полный заголовок не сверен.
- План строится только из `Found`; похожее письмо или письмо без `ItemId` отклоняет план целиком. Чего Exchange не сообщил - `not known`, не `no`. План не меняется: другой выбор - новый файл.
- Запись календаря (`Type = Meeting`) - в план, только если её `Organizer` - отправитель найденного приглашения с тем же ключом (`Get-InvitationSender`).
- Находки стареют: у каждой части поиска своё время (`Parts`, `Part`), план - только через `Assert-SearchAge`.
- `INTENT Search` с `again` называет `before`, `PLAN` - `searchResult`: номера записей `RESULT`. Наследовать можно только их.
- Перед каждым использованием плана - `Test-IncidentPlan`; устаревший план не оживает, причина пишется записью `EXPIRED`. SHA-256 - защита от повреждения и правки, не подпись.
- Папка инцидента: `Add-IncidentEntry` с `INTENT` до действия, `RESULT` после. Остальные файлы пишет только `Write-IncidentFile`, один раз. Программа из папки ничего не удаляет; журнал правит только `Repair-IncidentJournal`, и только последнюю строку без перевода строки.
- Новое действие или вид записи - в `$script:IncidentActions` или `$script:IncidentTypes` и в раздел 7 проекта: незнакомое делает инцидент доступным только для просмотра. Формат, который старая версия поймёт неверно, - новый `$script:IncidentFormat`.
- В регулярных выражениях для проверки - `\z`, не `$`: `$` пропускает перевод строки в конце.
- Окно с 5000 писем не стоит дольше 0,5 с: таблицы и счётчики готовит задание, под планом таблицы поиска рисуются позже (`Behind`). Массив байтов не делать `Mandatory`: PowerShell 5.1 проверяет каждый байт.
- Потоки поиска, окно и трекинг делят `New-SearchControl`: менять его счётчики и результаты - только под `Invoke-SearchLocked`. После `Stop` результаты не пишутся.
- Потерянная связь - `Lost` и состояние "остановлен", никогда не "не найдено". Число ящиков в итоге равно числу запрошенных.
- `ItemId` и `FolderId` различаются регистром: хранить в `OrderedDictionary` или `Hashtable` с `Ordinal`, сравнивать через `-ceq`.
- Проверка сертификата - на каждый запрос. `ServicePointManager.ServerCertificateValidationCallback` не трогать.
- `Save-AppSettings` получает только изменённые значения; остальное в файле, в том числе значения 1.4.0, остаётся.
- Обработчики и callbacks не видят локальных переменных функции, которая их добавила: контекст - через `$script:App` или `-State`.
- Скопированный из ExchangeRetry файл имеет в шапке `Copied from ExchangeRetry 0.11.2` и строку `Changed`. Правки, нужные обоим проектам, вносятся сначала там.
- `.ps1` и `.xaml` - только ASCII, код для Windows PowerShell 5.1.

## Configuration
- `EXCHANGE_SERVER` - имя сервера в поле при запуске
- `%APPDATA%\EXRESearcher`: `settings.json`, `operator-log-2.csv`, `incidents\INC-<год>-<номер>`; `operator-log.csv` и `search-audit.csv` версии 1.4.0 только читаются

## Testing
- Pester 5, на Mac (pwsh) и на Windows PowerShell 5.1. Файлы независимы, их можно запускать одновременно.
- Тест не трогает настоящие настройки: после загрузки `lib/Settings.ps1` следующая строка задаёт `$script:AppDataPath` (`Isolation.Tests.ps1`).
- `tests/EwsStandIns.ps1` - сервер TLS на этом компьютере (только loopback) и ящик, который отвечает на `FindFolder`, `FindItem` и `GetItem`.
- `tests/WpfStandIns.ps1` - замены элементов окна; настоящее окно открывают только тесты на Windows.

## Versioning
- Текущая версия: 2.0.0-alpha4 (`ExchangeReSearch.ps1`, заголовок в `gui/xaml/MainWindow.xaml`, `README.md`, этот файл)
