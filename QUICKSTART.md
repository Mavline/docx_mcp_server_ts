# Быстрый старт docx-mcp-server

## Установка и запуск

```bash
# 1. Перейти в директорию проекта
cd docx_mcp_server_ts

# 2. Установить зависимости (уже установлены)
npm install

# 3. Компилировать TypeScript (уже скомпилировано)
npm run build

# 4. Запустить MCP сервер
npm start

# Или в режиме разработки
npm run dev
```

## Проверка что всё работает

```bash
# Проверить структуру
ls -la dist/                    # Должны быть .js файлы
ls -la node_modules/            # Должны быть зависимости

# Проверить что TypeScript скомпилирован
npm run type-check

# Запустить serer
node dist/index.js              # Должен ждать на stdin
```

## Использование с Claude Code

Добавить в `.claude/config.yaml`:

```yaml
mcpServers:
  docx:
    command: node
    args:
      - /полный/путь/к/docx_mcp_server_ts/dist/index.js
    env:
      LOG_LEVEL: DEBUG
```

## Доступные инструменты

Полностью рабочие:
- `docx.open` - открыть DOCX
- `docx.close` - закрыть документ
- `docx.save` - сохранить DOCX
- `docx.list_parts` - список XML частей
- `docx.part_read` - прочитать часть
- `docx.part_write` - написать часть

Stub (заготовки):
- 22 других инструмента для текста, таблиц, изображений и т.д.

## Архитектура

```
src/ooxml/        - OOXML утилиты (20+ модулей)
src/store/        - Document store + LRU cache
src/mcp/          - MCP инструменты
dist/             - Скомпилированный JavaScript
package.json      - Зависимости (199 пакетов)
```

## Статус

✅ **ГОТОВ К ИСПОЛЬЗОВАНИЮ:**
- TypeScript скомпилирован в JavaScript
- Все зависимости установлены
- Структура проекта полная
- README.md с примерами
- CLAUDE.md для разработчиков

**Следующий шаг:** Интегрировать в Claude Code или другой MCP клиент!
