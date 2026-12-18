# outlook-local-mcp

Локальный MCP-сервер на Python (протокол **`stdio`**) для безопасного поиска и чтения писем в **Microsoft Outlook** полностью внутри контура компьютера.

- **Ноль сетевых запросов:** сервер не открывает порты, не использует HTTP/Graph API и не отправляет данные в сеть — работает только с локальным клиентом Outlook (`COM` на Windows, `JXA/osascript` на macOS) и общается с ИИ-агентом через `stdin`/`stdout`.
- **Read-only по умолчанию:** доступны только чтение и поиск. Отправка, удаление, перемещение и скачивание вложений отсутствуют в принципе. Черновики (`create_draft`) включаются только явным флагом `OUTLOOK_MCP_ENABLE_DRAFTS=true` и **никогда не отправляются** автоматически.

---

## Меры безопасности

1. **Двухэтапное чтение (Search → Fetch):**
   - `search_emails` и `get_recent_unread` возвращают только лёгкие метаданные (`id`, тема, отправитель, дата, папка, короткий сниппет).
   - `get_email` загружает тело одного конкретного письма с жёстким лимитом длины.
2. **Защита от Prompt Injection:**
   - Все тексты писем оборачиваются в разделители `<untrusted_email_content>...</untrusted_email_content>` (с экранированием попыток закрыть тег) и сопровождаются `security_notice`.
   - Вырезаются невидимые символы (zero-width, BiDi overrides, Unicode Tag Block) и скрытый HTML (`display: none`, `visibility: hidden`, `font-size: 0`, `<script>`, `<style>`, HTML-комментарии).
3. **Редакция секретов (`OUTLOOK_MCP_REDACT_SECRETS=true`):**
   - Автоматически маскирует приватные ключи, `Bearer`-токены, JWT, ключи OpenAI/Anthropic/GitHub/AWS/Slack перед передачей модели.
4. **Безопасная работа с папками и вложениями:**
   - Папки со спамом и удалёнными (`Junk Email`, `Deleted Items`, `Спам`, `Удалённые`) исключены по умолчанию; можно задать жёсткий белый список через `OUTLOOK_MCP_ALLOWED_FOLDERS`.
   - Для вложений возвращаются только метаданные (имя, размер, MIME-тип) — файлы не сохраняются и не открываются.
5. **Защита от инъекций в локальный клиент:**
   - На macOS параметры передаются в `osascript` через JSON-аргумент `argv`, без подстановки строк в код скрипта.
   - Логи пишутся строго в `stderr`, чтобы не повреждать JSON-RPC поток `stdout`.

---

## Базовые MCP-инструменты

| Инструмент | Режим | Описание |
|---|---|---|
| `list_folders` | Read-only | Список разрешённых почтовых папок Outlook и число непрочитанных |
| `search_emails` | Read-only | Поиск писем по ключевому слову, отправителю, папке, периоду (`days`) и статусу прочтения |
| `get_email` | Read-only | Чтение очищенного тела одного письма по `email_id` + метаданные вложений |
| `get_recent_unread` | Read-only | Быстрая выборка последних непрочитанных писем |
| `create_draft` | Opt-in (`OUTLOOK_MCP_ENABLE_DRAFTS=true`) | Сохранение черновика в папке «Черновики» (никогда не отправляет) |

---

## Требования

- **Python 3.10+**
- **Windows:** Classic Microsoft Outlook (`OUTLOOK.EXE`) + пакет `pywin32` (ставится автоматически из `pyproject.toml`). *New Outlook (`olk.exe`) не поддерживает COM.*
- **macOS:** Legacy (Classic) Microsoft Outlook for Mac + разрешение `System Settings → Privacy & Security → Automation`. *New Outlook for Mac не поддерживает AppleScript/JXA.*

---

## Установка

### Через `uv` (рекомендуется)

```bash
uv venv
uv pip install -e .
```

### Через `pip`

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS:
source .venv/bin/activate

pip install -e .
```

---

## Подключение к MCP-клиенту (Claude Desktop / Cursor / VS Code)

### Windows (`claude_desktop_config.json` или `.cursor/mcp.json`)

```json
{
  "mcpServers": {
    "outlook-local": {
      "command": "C:\\path\\to\\project\\.venv\\Scripts\\outlook-local-mcp.exe",
      "env": {
        "OUTLOOK_MCP_MAX_RESULTS": "20",
        "OUTLOOK_MCP_MAX_BODY_CHARS": "8000",
        "OUTLOOK_MCP_DEFAULT_DAYS": "30",
        "OUTLOOK_MCP_REDACT_SECRETS": "true",
        "OUTLOOK_MCP_ENABLE_DRAFTS": "false"
      }
    }
  }
}
```

### macOS (`claude_desktop_config.json` или `.cursor/mcp.json`)

```json
{
  "mcpServers": {
    "outlook-local": {
      "command": "/path/to/project/.venv/bin/outlook-local-mcp",
      "env": {
        "OUTLOOK_MCP_MAX_RESULTS": "20",
        "OUTLOOK_MCP_MAX_BODY_CHARS": "8000",
        "OUTLOOK_MCP_DEFAULT_DAYS": "30",
        "OUTLOOK_MCP_REDACT_SECRETS": "true",
        "OUTLOOK_MCP_ENABLE_DRAFTS": "false"
      }
    }
  }
}
```

---

## Переменные окружения

| Переменная | По умолчанию | Описание |
|---|---|---|
| `OUTLOOK_MCP_MAX_RESULTS` | `20` (макс. `50`) | Максимум писем в одном поиске |
| `OUTLOOK_MCP_MAX_BODY_CHARS` | `8000` (макс. `30000`) | Максимум символов тела письма |
| `OUTLOOK_MCP_DEFAULT_DAYS` | `30` (макс. `3650`) | Глубина поиска в днях по умолчанию |
| `OUTLOOK_MCP_SNIPPET_CHARS` | `200` (макс. `240`) | Длина сниппета в результатах поиска |
| `OUTLOOK_MCP_REDACT_SECRETS` | `true` | Маскировать токены, ключи и JWT |
| `OUTLOOK_MCP_ENABLE_DRAFTS` | `false` | Включить инструмент `create_draft` (только сохранение в черновики) |
| `OUTLOOK_MCP_ALLOWED_FOLDERS` | *(пусто)* | Белый список папок через запятую (например `Inbox,Work`) |
| `OUTLOOK_MCP_EXCLUDED_FOLDERS` | `Junk Email,Deleted Items,...` | Чёрный список папок через запятую |

---

## Тестирование

```bash
uv pip install -e ".[dev]"
.venv/bin/pytest -v
```
