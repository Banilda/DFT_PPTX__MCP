# pptx-engine

Подключение к агентам и ChatGPT: [docs/MCP-SETUP.md](docs/MCP-SETUP.md).
Шрифты CB Stem и инструкция по установке: [assets/fonts/CB_Stem/README.md](assets/fonts/CB_Stem/README.md).

Дизайн-система: [HTML-каталог](docs/design-system/index.html) и [библиотека иконок](docs/design-system/icons.html). Готовность к распространению: [release checklist](docs/RELEASE-CHECKLIST.md).

## Live PowerPoint MCP

The optional MCP server works with the presentation currently open in desktop
PowerPoint. It attaches to the user's existing PowerPoint process and does not
close it. The first tool set can inspect slides and masters, render slides,
create checkpoint copies, replace text, apply native custom layouts, and safely
edit text or geometry on master/layout shapes. Master edits require a checkpoint
path and create that copy before changing the open presentation. Native master
styling supports explicit fill, line, transparency, font family, font size,
bold/italic, and text color values. Colors can be fixed `#RRGGBB` values or
native Office theme-color identifiers so master objects keep theme linkage.

Custom Layout tools can create, duplicate, rename, and delete layouts. Deleting
a layout used by slides is refused by default. A layout can also be copied
between two presentations that are already open in the same PowerPoint process;
the destination presentation is checkpointed before native Copy/Paste runs.

Layout placeholders can be created with native PowerPoint types such as `title`,
`body`, `object`, `picture`, `chart`, and `table`. Slides can then be created
directly from a Custom Layout and populated by exact placeholder name or semantic
keys (`title`, `body`, `body#2`, and similar). Every operation checkpoints the
active presentation before changing it. `create_custom_layout(clear_shapes=true)`
removes the default placeholders that PowerPoint may add automatically, allowing
a layout to be assembled deterministically from scratch. Failed placeholder
mapping rolls back the newly created slide.

Slide construction tools can add editable text boxes, common AutoShapes, lines
with arrowheads, and local raster/SVG files. Objects are positioned in PowerPoint
points, validated against slide bounds, checkpointed before insertion, and
removed automatically if styling fails. Named slide shapes can also be deleted.

Native editable tables can be created from rectangular data matrices and updated
later when the dimensions match. Table tools support header/body fills, text
colors, font settings, bold headers, and cell-border color/weight. Table data is
included in slide inspection output.

Native editable charts can be created and updated through their embedded Excel
workbooks. Supported chart types are clustered column/bar, line, area, pie, and
doughnut. Tools accept category labels plus named numeric series, and support a
title, legend visibility, and explicit per-series colors. Chart data and series
are included in slide inspection output.

### Built-in typography preset: CB Stem

`cb-stem` is a typography-only preset based on the supplied
`input/CB_Stem.rar` font archive. It uses the real Windows family names
`CB_Stem`, `CB_Stem Medium`, `CB_Stem Light`, and `CB_Stem Extra Light`.

The MCP tools `list_presets` and `inspect_preset` expose its roles and rules.
`apply_typography_preset` applies it to one slide or the whole open presentation
after creating a checkpoint. Text, geometry, colors, and paragraph formatting
are preserved. Existing font sizes are also preserved by default; pass
`change_font_size=true` to standardize title, subtitle, body, caption, and table
sizes. Presentation scope includes masters and custom layouts unless
`include_masters=false` is passed.

The source archive contains no palette, slide master, or custom layouts. Those
parts must be added from a chosen reference PPTX rather than inferred from font
files.

### Full PowerPoint design preset: CB DFT

`cb-dft` is sourced from `input/Гайдлайны ДФТ презентация.pptx`. It records the
native 16:9 canvas, CB theme colors and fonts, grid anchors, ten Custom Layouts,
and curated component-example slides for tables, charts, information blocks,
timelines, and schemes.

`import_design_preset` calls PowerPoint's native `Presentation.Designs.Load`
method. It checkpoints the active presentation, imports the original Slide
Master and all Custom Layouts, and deliberately does not re-layout existing
slides. Use `list_masters` to inspect the imported design and `apply_layout` to
apply a selected layout explicitly.

`recommend_preset_layouts` is a read-only migration assistant for existing
decks. It classifies selected slides from their object types and geometry and
returns the three best matching CB DFT layouts with confidence and reasons.
Recommendations are never applied automatically.

`audit_presentation` performs a read-only quality audit for slide bounds, text
overflow, suspicious text overlaps, CB Stem font usage, CB DFT palette colors,
and title-grid alignment. The report separates errors, warnings, and informational
deviations so automated fixes can be reviewed before they are applied.

`fit_slide_text_frames` fixes confirmed overflow in a reviewed batch. It creates
one checkpoint and only increases the selected shapes' heights to the rendered
text height plus optional padding; text, width, top position, and styling remain
unchanged.

### Slide-by-slide rebuild workflow

Source slides are never redesigned in place. `start_slide_rebuild` creates a
clean slide immediately after the source using a selected native Custom Layout
and tags it with the stable source Slide ID. Build content only on that draft,
render source and draft, and request explicit user approval. Only
`approve_slide_rebuild(user_approved=true)` may delete the linked source slide;
it checkpoints first and refuses unrelated slide pairs. Do not start another
source slide until the current draft is approved or discarded.

### Figma-like design system

`pptx_engine.design_system` unifies semantic components, 12-column composition
presets, and Auto Layout behavior (`hug`, `fill`, `fixed`). Presets include
two/three/four columns, horizontal stacks, comparison, pros/cons, bento,
hero/exhibit, and adaptive KPI grids. Every component and composition has a
stable HTML anchor such as `#component-kpi` or `#composition-three-columns`.

Generate the linked catalog with `write_design_system_catalog(Path(...))`.
MCP exposes `list_composition_presets`, `get_composition_preset`,
`resolve_equal_columns`, and `resolve_grid_row`, so slide builders select a
composition first and calculate bounds from spans rather than hard-coded object
coordinates.

```powershell
python -m pip install -e ".[mcp]"
py -3.11 -m pptx_engine.mcp_server
```

For Codex, register it as a local STDIO server from this repository:

```powershell
codex mcp add pptx-engine -- py -3.11 -m pptx_engine.mcp_server
```

Open PowerPoint and the target presentation before calling the tools. Structural
edits should be preceded by `save_checkpoint`, and affected slides should be
checked with `render_slide` afterwards.

## Кодовый каталог компонентов

Источником правды для генерации служит `pptx_engine.component_registry`, а не демонстрационный PPTX.
Реестр содержит Pydantic-модели входных данных, семантические роли, правила выбора, ограничения
12-колоночной сетки и стратегии переполнения. Машинно-читаемый экспорт создаётся так:

```powershell
$env:PYTHONPATH = "src"
@'
from pathlib import Path
from pptx_engine.component_registry import write_llm_catalog
write_llm_catalog(Path("output/component-registry"))
'@ | py -3.11 -
```

Результат включает `catalog.json`, `schemas.json`, `example-slide-plan.json` и `LLM-GUIDE.md`.
Перед рендерингом каждый `SlidePlan` необходимо проверить через `ComponentRegistry.validate_plan()`.

Локальный Windows-инструмент для точного анализа PowerPoint, выбора трёх эталонных слайдов и пробной замены текста без изменения исходных файлов и геометрии.

## Что реализовано

- рекурсивный поиск `.pptx` в `input`;
- анализ размера презентации, порядка наложения и всех фигур, доступных через `python-pptx`;
- геометрия в EMU и пунктах, заливка, линия, preset-геометрия, adjustment XML, изображения и сырой XML;
- абзацы и отдельные текстовые фрагменты: явные шрифты, размеры, начертания, цвета, выравнивание, интервалы и внутренние отступы;
- явное обозначение неизвестных/унаследованных свойств вместо подстановки значений по умолчанию;
- вычисление эффективных цветов и посимвольных шрифтов через PowerPoint COM с `source=computed`;
- PNG-рендер каждого слайда установленным PowerPoint;
- автономный HTML-отчёт (JSON-параметры рядом с PNG);
- реестр не более чем из трёх эталонных слайдов и назначение ролей объектам;
- редактирование копии эталона через PowerPoint COM, перенос стилей текстовых фрагментов, проверка параметров неизменяемых фигур и предупреждение о переполнении;
- pytest-тесты переносимой части анализатора.

## Требования

- Windows 10/11;
- Python 3.11 или новее;
- установленный настольный Microsoft PowerPoint для PNG, выбора шаблонов и редактирования;
- PowerPoint не должен показывать модальное окно во время автоматизации.

## Установка

```powershell
py -3.11 -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -U pip
python -m pip install -e ".[dev]"
```

## 1. Анализ

Скопируйте презентации (включая возможные подпапки) в `input`, затем выполните:

```powershell
pptx-engine analyze --input input --output output/analysis
```

Для каждой презентации будет создан каталог с:

```text
analysis.json
report.html
previews/
  slide-001.png
  ...
```

Запуск без PowerPoint/рендера для CI:

```powershell
pptx-engine analyze --no-render
```

Каждое OOXML-свойство имеет поля `value`, `source`, `raw` и `note`. `source=unknown` означает, что значение нельзя честно получить как явное свойство через `python-pptx`; оно не заменяется предположением. Для таких мест сохраняется сырой XML и пояснение. При обычном запуске блок `computed` дополняется эффективными значениями из PowerPoint после применения theme/layout/master. С `--no-render` COM-обогащение также отключено.

## 2. Выбор трёх эталонов

Сначала найдите точные имена фигур в `analysis.json` или HTML-отчёте. Затем выберите слайд и назначьте роли:

```powershell
pptx-engine select-template input/deck.pptx 4 template-a `
  --role "Title 1=slide_title" `
  --role "TextBox 7=body_text" `
  --role "Rounded Rectangle 3=background"
```

Допустимые роли:

- `slide_title` — заголовок слайда;
- `card_title` — заголовок карточки;
- `body_text` — основной текст;
- `background` — подложка;
- `decorative_shape` — декоративная фигура;
- `arrow` — стрелка;
- `image` — изображение.

Команда создаёт отдельный `.pptx` только с выбранным слайдом в `output/templates`; исходник открывается только для чтения. Четвёртый новый шаблон реестр не примет. Повторный выбор с тем же идентификатором обновляет соответствующий эталон.

```powershell
pptx-engine list-templates
```

## 3. Пробное редактирование

```powershell
pptx-engine edit template-a "TextBox 7" "Новый текст" output/example.pptx
```

Результаты:

- `output/example.pptx` — отредактированная копия;
- `output/example.png` — PNG результата;
- JSON в консоли с предупреждениями и итогом проверки.

Редактор не использует `shape.text`. Он меняет `TextFrame2.TextRange`, предварительно считывает посимвольные стили и применяет их к новому тексту. Если исходный объект содержит несколько стилей, границы переносятся пропорционально и выдаётся предупреждение: смысловые границы нового текста невозможно угадать. Размер шрифта автоматически не уменьшается. Вертикальное переполнение даёт предупреждение.

Если у размеченного объекта включён PowerPoint AutoSize, операция отклоняется: режим `Shape to fit text` меняет геометрию, а `Text to fit shape` может уменьшить шрифт. Для гарантированной замены выберите фиксированный текстовый объект с отключённым AutoSize.

Перед и после замены сравниваются геометрия, поворот, z-order, видимость, заливка, линия, стрелки и текст всех неизменяемых фигур. Код возврата `2` означает, что инварианты не совпали; файл при этом оставлен для диагностики.

## Тесты

## Декларативная сборка композиций

`plan_composition` связывает данные с адресуемыми слотами дизайн-системы и рассчитывает
геометрию без PowerPoint. `render_composition` применяет тот же план к чистому слайду,
созданному через `start_slide_rebuild`, и создаёт редактируемые нативные фигуры.

```python
request = {
    "composition": "three-columns",
    "title": "Три приоритета",
    "bindings": [
        {
            "slot": "item-1",
            "component": "kpi",
            "data": {"value": "42%", "label": "рост", "size": "l"},
        },
        {
            "slot": "item-2",
            "component": "kpi",
            "data": {"value": "18", "label": "инициатив", "size": "l"},
        },
        {
            "slot": "item-3",
            "component": "kpi",
            "data": {"value": "6", "label": "направлений", "size": "l"},
        },
    ],
}
```

Первый унифицированный набор рендереров включает `kpi`, `thesis`, `list`, `callout` и `image`.
Таблицы и графики пока создаются существующими нативными MCP-командами;
их адаптеры будут подключаться к тому же контракту композиции.

```powershell
pytest
```

Тесты создают временную презентацию с несколькими текстовыми фрагментами и не меняют файлы в `input`.

## Ограничения точности

OOXML хранит многие значения не на фигуре, а в теме, master/layout, placeholder и каскаде стилей. `python-pptx` не предоставляет полный вычисленный каскад. Поэтому анализатор:

- сообщает только явно сохранённые значения как `explicit`;
- отмечает theme color как `theme`, сохраняя идентификатор схемы;
- оставляет неразрешённое значение `null/unknown`, а не подставляет стандарт PowerPoint;
- сохраняет сырой XML фигуры и текстовых элементов для последующего расширения.

Универсального числового «радиуса скругления» для всех preset/custom geometry в PowerPoint нет; сохраняются preset и adjustment list. SmartArt, диаграммы, OLE, эффекты, анимации и сложные соединители пока не нормализуются полностью. PNG является средством визуального сравнения, но не доказательством совпадения: доказательная проверка выполняется по параметрам объектов, а пиксельный diff можно добавить отдельным этапом.

## Структура

```text
src/pptx_engine/
  analyzer.py     # OOXML/python-pptx анализ
  models.py       # Pydantic-схема JSON
  powerpoint.py   # COM и PNG/копирование
  templates.py    # реестр трёх эталонов
  editor.py       # безопасная замена и инварианты
  report.py       # JSON и HTML
  service.py      # пакетный процесс
  cli.py          # командная строка
tests/
input/            # оригиналы, игнорируются Git
output/           # результаты, игнорируются Git
```
