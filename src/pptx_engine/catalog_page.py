from __future__ import annotations

import html
import json
from pathlib import Path
from typing import Any, Iterable

from .icon_library import list_icon_library, write_icon_library


GENERIC_RENDERERS = {"kpi", "thesis", "list", "callout", "image"}
SPECIALIZED_RENDERERS = {"chart"}

DESIGN_TOKENS: dict[str, Any] = {
    "typography": {
        "allowed_text_sizes_pt": [10, 12, 14, 18, 24, 28],
        "caption": {"font": "CB_Stem Light", "size_pt": 10},
        "body": {"font": "CB_Stem Light", "size_pt": 12},
        "emphasis": {"font": "CB_Stem Medium", "size_pt": 14},
        "card_title": {"font": "CB_Stem Medium", "size_pt": 18},
        "section_title": {"font": "CB_Stem Medium", "size_pt": 24},
        "slide_title": {"font": "CB_Stem Medium", "size_pt": 28, "heading_only": True},
    },
    "shape": {"card_radius_pt": 12, "gap_pt": 12, "card_padding_pt": 18},
    "colors": {
        "text": "#20262C",
        "accent": "#007EA6",
        "chart": "#0088BB",
        "surface": "#F1F3F4",
        "muted": "#68737C",
        "highlight": "#FFBB44",
    },
    "chart": {
        "object": "native PowerPoint Chart",
        "editable_data": True,
        "header_rule": "Title and legend use a separate header zone; plot area starts below it",
        "variants": {
            "line": {
                "use_for": "time series and trends",
                "max_series": 4,
                "markers": "show only when individual observations matter",
                "baseline": "do not force zero unless the metric requires it",
            },
            "pie_donut": {
                "use_for": "part-to-whole with one series",
                "max_slices": 5,
                "preferred": "donut",
                "labels": "direct labels; legend only when labels do not fit",
            },
            "horizontal_bar": {
                "use_for": "ranking and long category names",
                "max_categories": 8,
                "order": "descending unless the domain has a natural order",
                "labels": "values at bar ends",
            },
            "stacked_100": {
                "use_for": "part-to-whole distribution across one or more categories",
                "object": "native PowerPoint 100% stacked bar chart",
                "max_segments": 5,
                "labels": "percent values inside segments; category labels below the bar",
                "rule": "never emulate the segmented bar with independent shapes",
            },
        },
    },
    "table": {
        "object": "native PowerPoint Table",
        "header_size_pt": 14,
        "body_size_pt": 12,
        "caption_size_pt": 10,
        "row_height": "hug content; equalize only within the same semantic row",
        "column_width": "fixed for metrics; fill for descriptions",
        "overflow": "continue on a new slide; never shrink body below 12 pt",
        "alignment": "text left; numbers right; short statuses centered",
        "default_variant": "neutral",
        "variants": {
            "neutral": {
                "header": "surface gray with dark text",
                "body": "white rows",
                "border": "1 px light gray cell borders",
                "use_for": "default analytical and reference tables",
            },
            "accent": {
                "header": "accent blue with white text",
                "body": "white rows",
                "border": "1 px light gray cell borders",
                "use_for": "tables whose header needs additional emphasis",
            },
            "zebra": {
                "header": "surface gray with dark text",
                "body": "alternating white and surface-gray rows",
                "border": "optional; keep only when the table is dense",
                "use_for": "long tables where row tracking matters",
            },
        },
    },
    "icons": {
        "source": "guideline slides 35–38",
        "powerpoint_object": "editable grouped vector shapes copied from the guideline",
        "web_preview_format": "cropped PNG atlas; preview only",
        "style": "outline or simple filled; never mix styles in one composition",
        "sizes_pt": [14, 18, 24, 28],
        "default_size_pt": 18,
        "color": "single token color; preserve brand marks unchanged",
        "placement": "fixed square container aligned to the text baseline or card padding",
        "rules": [
            "reuse an approved guideline icon before drawing a new one",
            "preserve the icon aspect ratio",
            "use one icon style and one optical size in the same row",
            "icons support meaning; they do not replace a text label",
        ],
    },
}


DATA_COMPONENTS = (
    ("line-chart", "Линейный график", "Динамика показателя во времени; до четырёх рядов."),
    ("pie-chart", "Круговая / кольцевая диаграмма", "Структура одного целого; не более пяти сегментов."),
    ("horizontal-bar", "Горизонтальный bar chart", "Рейтинг и категории с длинными названиями."),
    ("table-system", "Таблица", "Нативная таблица с hug-строками и fill-колонками."),
    ("icon-system", "Иконки", "Редактируемые векторные группы из гайдлайна, привязанные к токенам."),
)


def _clean(value: str) -> str:
    try:
        repaired = value.encode("cp1251").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return value
    return repaired or value


def _status(component_id: str) -> str:
    if component_id in GENERIC_RENDERERS:
        return "generic"
    if component_id in SPECIALIZED_RENDERERS:
        return "specialized"
    return "planned"


def _composition_preview(item: Any) -> str:
    rows = []
    for row in item.rows:
        slots = "".join(
            f'<div class="slot" style="grid-column:span {slot.span}"><b>{html.escape(slot.id)}</b>'
            f'<small>{slot.width} × {slot.height}</small></div>'
            for slot in row.slots
        )
        rows.append(f'<div class="composition-row">{slots}</div>')
    return "".join(rows)


def _component_preview(component_id: str, category: str) -> str:
    if component_id == "kpi":
        content = '<strong class="metric">282 млн</strong><span>согласий выдано</span>'
    elif component_id in {"chart", "ranked_bar", "waterfall", "survey_distribution", "small_multiples", "scenario_range", "heatmap"}:
        content = '<div class="bars"><i style="height:35%"></i><i style="height:55%"></i><i style="height:78%"></i><i class="hot" style="height:96%"></i></div>'
    elif component_id == "table":
        content = '<div class="mini-table"><b>Показатель</b><b>2026</b><span>Участники</span><span>204</span><span>Сведения</span><span>42</span></div>'
    elif component_id in {"process", "timeline", "action_agenda"}:
        content = '<div class="steps"><i>1</i><hr><i>2</i><hr><i>3</i></div>'
    elif component_id in {"comparison", "matrix", "hierarchy"}:
        content = '<div class="two-up"><span>Вариант A</span><span>Вариант B</span></div>'
    elif component_id in {"image", "map", "logo_set"}:
        content = '<div class="image-demo"><span>visual</span></div>'
    elif component_id in {"quote", "expert_comment"}:
        content = '<blockquote>«Короткая экспертная мысль»</blockquote>'
    elif component_id in {"status", "navigation", "country_set", "source_qr"}:
        content = '<div class="pills"><span>Активно</span><span>План</span><span>Источник</span></div>'
    elif component_id == "list":
        content = '<ul><li>Первый тезис</li><li>Второй тезис</li><li>Третий тезис</li></ul>'
    elif component_id == "callout":
        content = '<div class="callout-demo">Ключевой контекст или ограничение</div>'
    else:
        content = '<strong>Заголовок блока</strong><p>Основной текст сохраняет размер 12 pt и переносится внутри fill-контейнера.</p>'
    return f'<div class="component-preview {html.escape(category)}">{content}</div>'


def _data_preview(component_id: str) -> str:
    if component_id == "line-chart":
        return '<div class="line-demo"><svg viewBox="0 0 280 100" aria-hidden="true"><polyline points="8,82 62,65 116,70 170,32 224,44 272,12"/><circle cx="8" cy="82" r="3"/><circle cx="62" cy="65" r="3"/><circle cx="116" cy="70" r="3"/><circle cx="170" cy="32" r="3"/><circle cx="224" cy="44" r="3"/><circle cx="272" cy="12" r="3"/></svg></div>'
    if component_id == "pie-chart":
        return '<div class="donut-demo"><i></i><div><span><b class="swatch blue"></b>Основное</span><span><b class="swatch yellow"></b>Остальное</span></div></div>'
    if component_id == "horizontal-bar":
        return '<div class="hbars"><span style="width:92%">92</span><span style="width:68%">68</span><span style="width:43%">43</span></div>'
    if component_id == "table-system":
        return '''<div class="table-variants">
        <div><small>neutral · default</small><div class="table-demo neutral"><b>Показатель</b><b>2026</b><b>Δ</b><span>Участники</span><span>204</span><span>+25%</span><span>Сервисы</span><span>42</span><span>+8%</span></div></div>
        <div><small>accent</small><div class="table-demo accent"><b>Показатель</b><b>2026</b><b>Δ</b><span>Участники</span><span>204</span><span>+25%</span><span>Сервисы</span><span>42</span><span>+8%</span></div></div>
        <div><small>zebra</small><div class="table-demo zebra"><b>Показатель</b><b>2026</b><b>Δ</b><span>Участники</span><span>204</span><span>+25%</span><span>Сервисы</span><span>42</span><span>+8%</span></div></div></div>'''
    if component_id == "table-system-legacy":
        return '<div class="table-demo"><b>Показатель</b><b>2026</b><b>Δ</b><span>Участники</span><span>204</span><span>+25%</span><span>Сервисы</span><span>42</span><span>+8%</span></div>'
    return '<div class="icons-demo"><span>✓</span><span>↗</span><span>i</span><span>!</span></div>'


def write_catalog(output_dir: Path, components: Iterable[Any], compositions: Iterable[Any], grid: dict[str, Any]) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    icons = list_icon_library()
    write_icon_library(output_dir)
    components = list(components)
    compositions = list(compositions)
    data = {
        "version": 2,
        "grid": grid,
        "tokens": DESIGN_TOKENS,
        "data_components": [
            {"id": component_id, "name": label, "purpose": description, "href": f"#component-{component_id}"}
            for component_id, label, description in DATA_COMPONENTS
        ],
        "icon_library": {
            "href": "icons.html",
            "manifest": "icon-library.json",
            "icon_count": len(icons),
            "categories": sorted({item["category"] for item in icons}),
            "search_tool": "search_icon_library",
            "insert_tool": "insert_guideline_icon",
        },
        "components": [
            {
                **item.model_dump(mode="json"),
                "purpose": _clean(item.purpose),
                "href": f"#component-{item.id}",
                "render_status": _status(item.id),
            }
            for item in components
        ],
        "compositions": [
            {
                **item.model_dump(mode="json"),
                "name": _clean(item.name),
                "purpose": _clean(item.purpose),
                "adaptive_rule": _clean(item.adaptive_rule),
                "href": item.href,
            }
            for item in compositions
        ],
    }
    (output_dir / "design-system.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    component_cards = "".join(
        f'<article id="component-{item.id}"><a class="anchor" href="#component-{item.id}">#</a>'
        f'<div class="card-head"><h3>{html.escape(item.id)}</h3><span class="status {_status(item.id)}">{_status(item.id)}</span></div>'
        f'{_component_preview(item.id, item.category.value)}<p>{html.escape(_clean(item.purpose))}</p>'
        f'<code>{item.layout.width} × {item.layout.height}; {item.layout.min_columns}–{item.layout.max_columns} columns</code>'
        f'<p><b>Overflow:</b> {html.escape(_clean(item.overflow.action))}</p></article>'
        for item in components
    )
    composition_cards = "".join(
        f'<article class="wide" id="composition-{item.id}"><a class="anchor" href="{item.href}">#</a>'
        f'<h3>{html.escape(_clean(item.name))}</h3><p>{html.escape(_clean(item.purpose))}</p>'
        f'<div class="preview">{_composition_preview(item)}</div><p><b>Adaptive:</b> {html.escape(_clean(item.adaptive_rule))}</p>'
        f'<code>{item.href}</code></article>'
        for item in compositions
    )
    token_cards = "".join(
        f'<article><h3>{html.escape(name)}</h3><pre>{html.escape(json.dumps(value, ensure_ascii=False, indent=2))}</pre></article>'
        for name, value in DESIGN_TOKENS.items()
    )
    data_cards = "".join(
        f'<article id="component-{component_id}"><h3>{label}</h3>{_data_preview(component_id)}<p>{description}</p>'
        f'<code>#{component_id}</code></article>'
        for component_id, label, description in DATA_COMPONENTS
    )
    icon_library_card = (
        '<article class="icon-library-link"><h3>Searchable Icon Library</h3>'
        f'<strong>{len(icons)} редактируемых иконок</strong>'
        '<p>Каждая иконка имеет постоянный ID и deep link. Найдите нужную, скопируйте ссылку и отправьте её агенту.</p>'
        '<a href="icons.html">Открыть библиотеку иконок →</a>'
        '<code>search_icon_library · insert_guideline_icon</code></article>'
    )

    page = f'''<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>CB DFT Design System</title><style>
@font-face{{font-family:CBStem;src:url('assets/CB_Stem-Light.woff2')}}@font-face{{font-family:CBStem;src:url('assets/CB_Stem-Medium.woff2');font-weight:600}}
:root{{--accent:#007ea6;--chart:#0088bb;--surface:#f1f3f4;--text:#20262c;--muted:#68737c;--radius:12px}}*{{box-sizing:border-box}}html{{scroll-behavior:smooth}}body{{margin:0;font:15px/1.45 CBStem,system-ui;color:var(--text);background:#fff}}
header{{padding:40px;background:var(--accent);color:#fff}}header p{{font-size:18px}}nav{{display:flex;gap:18px;flex-wrap:wrap;margin-top:20px}}nav a{{color:#fff}}main{{padding:28px;max-width:1440px;margin:auto}}section{{margin:44px 0}}.grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:16px}}
article{{position:relative;border:1px solid #d9d9d9;border-radius:var(--radius);padding:18px;background:#fff}}article.wide{{grid-column:span 2}}.anchor{{position:absolute;right:12px;top:8px;color:var(--accent);text-decoration:none}}.card-head{{display:flex;align-items:center;justify-content:space-between;gap:8px}}
.status{{font-size:11px;border-radius:999px;padding:3px 8px}}.status.generic{{background:#e8f3f6;color:#007ea6}}.status.specialized{{background:#fff3d7;color:#8a5a00}}.status.planned{{background:#f1f3f4;color:#68737c}}
.preview{{padding:12px;background:var(--surface);border-radius:var(--radius);display:grid;gap:8px}}.composition-row{{display:grid;grid-template-columns:repeat(12,1fr);gap:6px}}.slot{{min-height:58px;padding:10px;background:#fff;border:1px solid #b8dce8;border-radius:8px;display:flex;flex-direction:column}}small,code{{color:var(--muted)}}
.component-preview{{height:128px;background:var(--surface);border-radius:var(--radius);padding:16px;display:flex;flex-direction:column;justify-content:center;gap:8px;overflow:hidden}}.metric{{font-size:32px;color:var(--accent)}}.bars{{height:90px;display:flex;align-items:flex-end;gap:14px;border-bottom:1px solid #bfc7cb;padding:0 12px}}.bars i{{display:block;flex:1;background:var(--chart)}}.bars .hot{{background:#ffbb44}}.mini-table{{display:grid;grid-template-columns:1fr 70px;gap:4px 14px}}.steps,.two-up,.pills{{display:flex;align-items:center;gap:8px}}.steps i{{display:grid;place-items:center;width:28px;height:28px;border-radius:50%;background:var(--accent);color:#fff}}.steps hr{{flex:1;border:0;border-top:2px solid #b8dce8}}.two-up span{{flex:1;background:#fff;padding:18px;border-radius:8px}}.image-demo{{height:100%;display:grid;place-items:center;background:linear-gradient(135deg,#d9eef4,#fff)}}.pills span{{background:#fff;border-radius:999px;padding:8px 10px}}blockquote{{font-size:18px;margin:0}}.callout-demo{{border-left:4px solid var(--accent);padding:12px;background:#fff}}
.line-demo,.donut-demo,.hbars,.table-demo,.icons-demo{{height:128px;background:var(--surface);border-radius:var(--radius);padding:16px}}.line-demo svg{{width:100%;height:100%;overflow:visible}}.line-demo polyline{{fill:none;stroke:var(--chart);stroke-width:5;stroke-linecap:round;stroke-linejoin:round}}.line-demo circle{{fill:#fff;stroke:var(--chart);stroke-width:3}}.donut-demo{{display:flex;align-items:center;gap:24px}}.donut-demo>i{{width:88px;height:88px;border-radius:50%;background:conic-gradient(var(--chart) 0 72%,#ffbb44 72%);position:relative}}.donut-demo>i:after{{content:'';position:absolute;inset:22px;border-radius:50%;background:var(--surface)}}.donut-demo div{{display:grid;gap:8px}}.swatch{{display:inline-block;width:10px;height:10px;margin-right:7px}}.swatch.blue{{background:var(--chart)}}.swatch.yellow{{background:#ffbb44}}.hbars{{display:grid;align-content:center;gap:10px}}.hbars span{{display:block;background:var(--chart);color:#fff;text-align:right;padding:5px 8px;border-radius:4px}}.table-demo{{display:grid;grid-template-columns:1fr 64px 64px;align-content:center}}.table-demo>*{{padding:7px;border-bottom:1px solid #d5dadd}}.table-demo b{{background:#e3e7e9}}.table-demo>*:not(:nth-child(3n+1)){{text-align:right}}.icons-demo{{display:flex;align-items:center;justify-content:space-around}}.icons-demo span{{display:grid;place-items:center;width:40px;height:40px;border:2px solid var(--accent);border-radius:50%;color:var(--accent);font-size:18px;font-weight:600}}
.icon-library-link{{grid-column:span 2;display:grid;gap:12px;background:var(--surface)}}.icon-library-link strong{{font-size:24px;color:var(--accent)}}.icon-library-link a{{display:inline-grid;place-items:center;justify-self:start;min-height:42px;padding:0 16px;border-radius:8px;background:var(--accent);color:#fff;text-decoration:none}}
.table-variants{{display:grid;gap:14px}}.table-variants>div{{display:grid;gap:5px}}.table-variants .table-demo{{height:auto;background:#fff;border-radius:8px;padding:0;overflow:hidden}}.table-demo>*{{border:1px solid #d5dadd;border-width:0 0 1px 1px}}.table-demo>*:nth-child(3n+1){{border-left:0}}.table-demo.accent b{{background:var(--accent);color:#fff}}.table-demo.zebra span:nth-of-type(n+4){{background:var(--surface)}}
pre{{white-space:pre-wrap;color:var(--muted)}}
@media(max-width:760px){{article.wide,.icon-library-link{{grid-column:span 1}}}}</style></head><body><header><h1>CB DFT Design System</h1><p>Токены, компоненты и композиции PowerPoint. Auto Layout: hug · fill · fixed.</p><nav><a href="#tokens">Токены</a><a href="#data-components">Данные</a><a href="#icon-library">Библиотека иконок</a><a href="#compositions">Композиции</a><a href="#components">Компоненты</a></nav></header>
<main><section id="tokens"><h2>Токены</h2><div class="grid">{token_cards}</div></section><section id="data-components"><h2>Данные, таблицы и иконки</h2><p>Абстрактные превью и обязательные правила. В PowerPoint диаграммы и таблицы создаются нативными редактируемыми объектами.</p><div class="grid">{data_cards}</div></section><section id="icon-library"><h2>Библиотека иконок из гайдлайна</h2><p>Полноценный каталог ассетов с поиском, фильтрами, постоянными ссылками и вставкой исходных векторных групп в PowerPoint.</p><div class="grid">{icon_library_card}</div></section><section id="compositions"><h2>Композиционные пресеты</h2><div class="grid">{composition_cards}</div></section><section id="components"><h2>Компоненты</h2><p><b>generic</b> — доступен в универсальном рендерере; <b>specialized</b> — работает через специализированный сценарий; <b>planned</b> — контракт определён, универсального рендера пока нет.</p><div class="grid">{component_cards}</div></section></main></body></html>'''
    destination = output_dir / "index.html"
    destination.write_text(page, encoding="utf-8")
    return destination
