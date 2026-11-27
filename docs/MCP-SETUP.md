# Подключение CB DFT PowerPoint MCP

CB DFT PowerPoint MCP работает с **настольным PowerPoint для Windows** через
COM. Сервер подключается к уже открытому процессу PowerPoint, поэтому PowerPoint
и MCP-сервер должны работать на одном Windows-компьютере.

## 1. Подготовка компьютера

Требования:

- Windows 10/11;
- Microsoft PowerPoint desktop;
- Python 3.11 или новее;
- локальная копия этого репозитория;
- право на использование корпоративного шрифта CB Stem.

Установите шрифты для текущего пользователя:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install-cb-stem.ps1
```

Перезапустите PowerPoint и агент после установки.

Установите Python-пакет и MCP-зависимости:

```powershell
py -3.11 -m pip install -e ".[mcp]"
```

Проверьте ручной запуск:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\start-mcp.ps1
```

STDIO-сервер ожидает команды клиента и при нормальном запуске ничего не печатает.

## 2. Codex CLI и Codex IDE

Из корня репозитория выполните, заменив путь на фактический:

```powershell
codex mcp add cb-dft-powerpoint -- powershell.exe -NoProfile -ExecutionPolicy Bypass -File "C:\path\to\pptx-engine\scripts\start-mcp.ps1"
codex mcp list
```

В IDE можно открыть меню с шестерёнкой, выбрать **MCP servers → Add server**,
выбрать `STDIO` и указать ту же команду. После сохранения перезапустите
расширение. Подключения CLI и IDE используют общую конфигурацию Codex.

Проверка в новом чате:

> Покажи активную презентацию PowerPoint, количество слайдов и доступные
> мастер-макеты. Ничего не изменяй.

## 3. Cursor и другие MCP-совместимые агенты

Пример `.cursor/mcp.json` или пользовательского `mcp.json`:

```json
{
  "mcpServers": {
    "cb-dft-powerpoint": {
      "command": "powershell.exe",
      "args": [
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        "C:\\path\\to\\pptx-engine\\scripts\\start-mcp.ps1"
      ]
    }
  }
}
```

Перезапустите агент и включите сервер в списке доступных инструментов. Для
Claude Desktop, Claude Code и других клиентов используйте тот же STDIO command,
адаптировав только формат их конфигурационного файла.

## 4. ChatGPT Desktop

Локальный вариант можно подключить без публикации сервера:

1. Откройте **Settings → MCP servers**.
2. Выберите **Add server**.
3. Укажите имя `cb-dft-powerpoint` и транспорт `STDIO`.
4. Вставьте команду запуска из раздела выше.
5. Сохраните и нажмите **Restart**.
6. В новом чате введите `/mcp` и убедитесь, что сервер доступен.

Фактическая доступность меню зависит от тарифа и политики рабочего пространства.

## 5. ChatGPT в браузере

Браузерный ChatGPT **не читает локальный `config.toml`/`mcp.json` и не может
самостоятельно запустить STDIO-процесс на компьютере**. Поэтому локальный сервер
в текущем виде нельзя просто добавить в web-интерфейс.

Доступны два пути.

### Вариант A — удалённый MCP-плагин

1. Добавить серверу транспорт Streamable HTTP.
2. Разместить его на доступном по HTTPS хосте.
3. Добавить аутентификацию; для пользовательских данных и write-инструментов
   рекомендуется OAuth 2.1.
4. В ChatGPT открыть **Plugins → Add custom MCP server** и создать плагин.
5. Ограничить доступ личным или рабочим пространством и протестировать безопасный
   read-only инструмент.

Этот вариант не подходит для прямого управления локальным PowerPoint без
дополнительного Windows-исполнителя: COM существует только на компьютере, где
запущен PowerPoint.

### Вариант B — Secure MCP Tunnel

Для внутреннего Windows-компьютера или сервера за firewall можно создать
OpenAI-hosted MCP tunnel endpoint, запустить `tunnel-client` на машине с
PowerPoint и затем подключить tunnel как private custom MCP server в ChatGPT.
Компьютер должен оставаться включённым, PowerPoint — открытым, а tunnel-client —
запущенным. Настройка требует разрешений администратора организации и рабочего
пространства.

До настройки HTTP/tunnel рекомендуемый рабочий вариант — Codex/ChatGPT Desktop
на том же компьютере, где открыт PowerPoint.

## 6. Правила безопасной работы

- Перед изменениями откройте нужную презентацию в PowerPoint.
- Сначала используйте read-only инспекцию и рендер.
- Перед массовыми правками создавайте checkpoint.
- Для слайдовой работы используйте цикл: чистый draft → рендер → одобрение →
  удаление исходника.
- Не запускайте два write-агента одновременно для одной презентации.
- Не публикуйте CB Stem и корпоративные презентации в открытом репозитории.

## Официальные материалы OpenAI

- [Model Context Protocol — ChatGPT Learn](https://learn.chatgpt.com/docs/extend/mcp)
- [Package and distribute plugins](https://developers.openai.com/plugins/build/plugins)
- [Secure MCP Tunnel](https://developers.openai.com/api/docs/guides/secure-mcp-tunnels)
