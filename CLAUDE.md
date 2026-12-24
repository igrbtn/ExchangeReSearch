# ExchangeReSearch

Класс: A

Прежнее имя - EXRESearcher; настройки и журнал остались в `%APPDATA%\EXRESearcher`. Версия 2 пишется заново: решения - `docs/decisions.md`, проект - `docs/design.md` (обязателен), факты со стенда - `docs/lab-facts.md`. Старая программа есть только под тегом `v1.4.0`.

## Overview
Окно на WPF для разбора фишинга: найти письмо во всех ящиках Exchange 2019 и SE, скопировать в карантин, удалить и доказать, что его нет. Сейчас готов каркас (задача 1 раздела 12 проекта): подключение, настройки, журнал оператора, Problems и Jobs. **Поиска, копирования и удаления ещё нет.**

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
  - `Settings.ps1` - `settings.json` и журнал оператора; `Csv.ps1` - защита от формул; `Views.ps1` - тексты и таблицы
- `gui/` - `Shell.ps1` (шапка, Problems, Jobs, клавиши), `Tables.ps1`, `Dialogs.ps1`, `Problems.ps1`, `XamlLoader.ps1`, `tabs/`, `xaml/`. Цвета, шрифты и высоты - только в `Theme.xaml`.
- Вкладки по порядку: Incident, Mailbox, Export, Cleanup, eDiscovery, Audit, Settings. Первые пять - `tabs/Planned.ps1`: только XAML, целиком выключенный.

## Правила

- Только удалённая сессия. Snap-in не загружается никогда: он обходит роли.
- Чего ещё нет, то выключено и говорит об этом словами. Результат не изображается.
- Действие оператора: запись `STARTED` в журнал, действие, запись `OK` или `FAILED`. Нет записи - нет действия (`Write-ShellLog`).
- `Save-AppSettings` получает только изменённые значения; остальное в файле, в том числе значения 1.4.0, остаётся.
- Обработчики и callbacks не видят локальных переменных функции, которая их добавила: контекст - через `$script:App` или `-State`.
- Скопированный из ExchangeRetry файл имеет в шапке `Copied from ExchangeRetry 0.11.2` и строку `Changed`. Правки, нужные обоим проектам, вносятся сначала там.
- `.ps1` и `.xaml` - только ASCII, код для Windows PowerShell 5.1.

## Configuration
- `EXCHANGE_SERVER` - имя сервера в поле при запуске
- `%APPDATA%\EXRESearcher`: `settings.json`, `operator-log-2.csv`; `operator-log.csv` и `search-audit.csv` версии 1.4.0 только читаются

## Testing
- Pester 5, на Mac (pwsh) и на Windows PowerShell 5.1. Файлы независимы, их можно запускать одновременно.
- Тест не трогает настоящие настройки: после загрузки `lib/Settings.ps1` следующая строка задаёт `$script:AppDataPath` (`Isolation.Tests.ps1`).
- `tests/WpfStandIns.ps1` - замены элементов окна; настоящее окно открывают только тесты на Windows.

## Versioning
- Текущая версия: 2.0.0-alpha1 (`ExchangeReSearch.ps1`, заголовок в `gui/xaml/MainWindow.xaml`, `README.md`, этот файл)
