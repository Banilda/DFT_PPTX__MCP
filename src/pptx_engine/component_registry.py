from __future__ import annotations

import json
from enum import StrEnum
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, HttpUrl, model_validator


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class Category(StrEnum):
    TEXT = "text"
    DATA = "data"
    MEDIA = "media"
    RELATIONSHIP = "relationship"
    NAVIGATION = "navigation"


class LayoutBehavior(StrictModel):
    width: Literal["hug", "fill", "fixed"] = "fill"
    height: Literal["hug", "fill", "fixed"] = "hug"
    min_columns: int = Field(ge=1, le=12)
    max_columns: int = Field(ge=1, le=12)
    preferred_columns: int = Field(ge=1, le=12)
    can_share_row: bool = True

    @model_validator(mode="after")
    def check_columns(self):
        if not self.min_columns <= self.preferred_columns <= self.max_columns:
            raise ValueError("preferred_columns must be within min_columns..max_columns")
        return self


class OverflowRule(StrictModel):
    strategy: Literal["split", "continue", "wrap", "crop", "reject"]
    threshold: str
    action: str
    never: str = "Never reduce font size automatically."


class ComponentDefinition(StrictModel):
    id: str
    version: int = 1
    category: Category
    purpose: str
    semantic_roles: list[str]
    select_when: list[str]
    avoid_when: list[str] = Field(default_factory=list)
    payload_model: str
    layout: LayoutBehavior
    overflow: OverflowRule
    compatible_with: list[str] = Field(default_factory=list)
    renderer: str


class KPIData(StrictModel):
    value: str = Field(min_length=1, max_length=16)
    label: str = Field(min_length=1, max_length=90)
    size: Literal["m", "l", "xl"] = "l"
    source: str | None = None


class TextData(StrictModel):
    title: str = Field(min_length=1, max_length=90)
    body: str = Field(min_length=1, max_length=500)


class ListData(StrictModel):
    title: str
    items: list[str] = Field(min_length=1, max_length=6)
    numbered: bool = False


class ImageData(StrictModel):
    path: str
    alt: str
    caption: str | None = None
    source: str | None = None
    fit: Literal["cover", "contain"] = "cover"
    aspect_ratio: Literal["16:9", "4:3", "1:1", "portrait"] = "16:9"


class ChartSeries(StrictModel):
    name: str
    values: list[float] = Field(min_length=1, max_length=12)


class ChartData(StrictModel):
    chart_type: Literal["bar", "column", "line", "area", "waterfall", "donut"]
    title: str
    categories: list[str] = Field(min_length=1, max_length=12)
    series: list[ChartSeries] = Field(min_length=1, max_length=4)
    unit: str | None = None
    source: str | None = None

    @model_validator(mode="after")
    def equal_lengths(self):
        if any(len(series.values) != len(self.categories) for series in self.series):
            raise ValueError("Every chart series must match categories length")
        return self


class CountrySetData(StrictModel):
    title: str
    countries: list[str] = Field(min_length=1, max_length=18)
    group_by_region: bool = False


class ProcessStep(StrictModel):
    title: str
    description: str | None = None


class ProcessData(StrictModel):
    title: str | None = None
    steps: list[ProcessStep] = Field(min_length=2, max_length=6)


class HierarchyNode(StrictModel):
    title: str
    description: str | None = None
    children: list["HierarchyNode"] = Field(default_factory=list, max_length=6)


class HierarchyData(StrictModel):
    root: HierarchyNode
    max_depth: int = Field(default=2, ge=1, le=3)


class ComparisonItem(StrictModel):
    title: str
    points: list[str] = Field(min_length=1, max_length=5)


class ComparisonData(StrictModel):
    items: list[ComparisonItem] = Field(min_length=2, max_length=3)
    conclusion: str | None = None


class TableData(StrictModel):
    columns: list[str] = Field(min_length=2, max_length=6)
    rows: list[list[str]] = Field(min_length=1, max_length=8)
    highlight_row: int | None = None

    @model_validator(mode="after")
    def rectangular(self):
        if any(len(row) != len(self.columns) for row in self.rows):
            raise ValueError("Every table row must match columns length")
        return self


class TimelineItem(StrictModel):
    date: str
    title: str
    description: str | None = None


class TimelineData(StrictModel):
    items: list[TimelineItem] = Field(min_length=2, max_length=6)


class MatrixItem(StrictModel):
    title: str
    x: Literal["low", "high"]
    y: Literal["low", "high"]


class MatrixData(StrictModel):
    x_axis: str
    y_axis: str
    items: list[MatrixItem] = Field(min_length=1, max_length=12)


class QuoteData(StrictModel):
    quote: str = Field(min_length=1, max_length=420)
    author: str
    role: str | None = None


class StatusData(StrictModel):
    label: str
    status: Literal["planned", "in_progress", "at_risk", "done"]
    progress: float | None = Field(default=None, ge=0, le=1)


class MapMarker(StrictModel):
    code: str
    label: str | None = None
    value: float | None = None


class MapData(StrictModel):
    scope: Literal["world", "europe", "russia", "custom"]
    markers: list[MapMarker] = Field(min_length=1, max_length=24)


class LogoSetData(StrictModel):
    paths: list[str] = Field(min_length=1, max_length=12)
    title: str | None = None


class NewsItemData(StrictModel):
    headline: str = Field(min_length=1, max_length=180)
    summary: str = Field(min_length=1, max_length=700)
    source: str | None = None
    qr_path: str | None = None
    importance: Literal["lead", "regular", "brief"] = "regular"


class ExpertCommentData(StrictModel):
    text: str = Field(min_length=1, max_length=650)
    name: str
    role: str | None = None
    avatar_path: str | None = None
    initials: str | None = None


class SourceQRData(StrictModel):
    label: str
    url: str | None = None
    qr_path: str | None = None
    published: str | None = None


class CalloutData(StrictModel):
    label: str | None = None
    text: str = Field(min_length=1, max_length=320)
    icon: str | None = None


class IconCardData(StrictModel):
    title: str
    body: str = Field(max_length=320)
    icon: str


class NavigationData(StrictModel):
    items: list[str] = Field(min_length=2, max_length=8)
    active: int = Field(ge=0)

    @model_validator(mode="after")
    def active_exists(self):
        if self.active >= len(self.items):
            raise ValueError("active index must point to an item")
        return self


class InsightExhibitData(StrictModel):
    headline: str = Field(min_length=1, max_length=180)
    evidence: str = Field(min_length=1, max_length=360)
    implication: str = Field(min_length=1, max_length=260)
    exhibit_component: str


class RankedBarItem(StrictModel):
    label: str
    value: float
    highlight: bool = False


class RankedBarData(StrictModel):
    title: str
    items: list[RankedBarItem] = Field(min_length=3, max_length=15)
    unit: str | None = None
    source: str | None = None


class WaterfallChange(StrictModel):
    label: str
    value: float


class WaterfallData(StrictModel):
    title: str
    start_label: str
    start_value: float
    changes: list[WaterfallChange] = Field(min_length=1, max_length=8)
    end_label: str
    end_value: float
    unit: str | None = None


class SurveySegment(StrictModel):
    label: str
    value: float = Field(ge=0, le=100)


class SurveyRow(StrictModel):
    label: str
    segments: list[SurveySegment] = Field(min_length=2, max_length=7)

    @model_validator(mode="after")
    def totals_about_hundred(self):
        total = sum(item.value for item in self.segments)
        if not 99 <= total <= 101:
            raise ValueError("survey segments must total approximately 100%")
        return self


class SurveyDistributionData(StrictModel):
    question: str
    rows: list[SurveyRow] = Field(min_length=1, max_length=10)
    source: str | None = None


class SmallMultiplePanel(StrictModel):
    title: str
    categories: list[str] = Field(min_length=2, max_length=10)
    values: list[float] = Field(min_length=2, max_length=10)

    @model_validator(mode="after")
    def matching_values(self):
        if len(self.categories) != len(self.values):
            raise ValueError("small-multiple values must match categories")
        return self


class SmallMultiplesData(StrictModel):
    title: str
    panels: list[SmallMultiplePanel] = Field(min_length=2, max_length=6)
    shared_scale: bool = True


class ScenarioData(StrictModel):
    label: str
    value: float
    description: str | None = None


class ScenarioRangeData(StrictModel):
    metric: str
    timeframe: str | None = None
    scenarios: list[ScenarioData] = Field(min_length=3, max_length=5)


class ActionItem(StrictModel):
    action: str
    owner: str | None = None
    timing: str | None = None
    impact: Literal["low", "medium", "high"] | None = None


class ActionAgendaData(StrictModel):
    title: str
    actions: list[ActionItem] = Field(min_length=2, max_length=6)


class ExecutiveSummaryItem(StrictModel):
    headline: str
    evidence: str | None = None
    decision: str | None = None


class ExecutiveSummaryData(StrictModel):
    items: list[ExecutiveSummaryItem] = Field(min_length=2, max_length=4)


class HeatmapData(StrictModel):
    title: str
    rows: list[str] = Field(min_length=2, max_length=12)
    columns: list[str] = Field(min_length=2, max_length=10)
    values: list[list[float]]

    @model_validator(mode="after")
    def rectangular_values(self):
        if len(self.values) != len(self.rows) or any(len(row) != len(self.columns) for row in self.values):
            raise ValueError("heatmap values must match rows × columns")
        return self


PAYLOAD_MODELS: dict[str, type[BaseModel]] = {
    "KPIData": KPIData, "TextData": TextData, "ListData": ListData, "ImageData": ImageData,
    "ChartData": ChartData, "CountrySetData": CountrySetData, "ProcessData": ProcessData,
    "HierarchyData": HierarchyData, "ComparisonData": ComparisonData, "TableData": TableData,
    "TimelineData": TimelineData, "MatrixData": MatrixData, "QuoteData": QuoteData,
    "StatusData": StatusData, "MapData": MapData, "LogoSetData": LogoSetData,
    "NewsItemData": NewsItemData, "ExpertCommentData": ExpertCommentData,
    "SourceQRData": SourceQRData, "CalloutData": CalloutData,
    "IconCardData": IconCardData, "NavigationData": NavigationData,
    "InsightExhibitData": InsightExhibitData, "RankedBarData": RankedBarData,
    "WaterfallData": WaterfallData, "SurveyDistributionData": SurveyDistributionData,
    "SmallMultiplesData": SmallMultiplesData, "ScenarioRangeData": ScenarioRangeData,
    "ActionAgendaData": ActionAgendaData, "ExecutiveSummaryData": ExecutiveSummaryData,
    "HeatmapData": HeatmapData,
}


def _definition(component_id: str, category: Category, purpose: str, roles: list[str], model: str,
                columns: tuple[int, int, int], overflow: tuple[str, str, str], renderer: str,
                select_when: list[str], compatible: list[str] | None = None) -> ComponentDefinition:
    return ComponentDefinition(id=component_id, category=category, purpose=purpose, semantic_roles=roles,
        select_when=select_when, payload_model=model,
        layout=LayoutBehavior(min_columns=columns[0], preferred_columns=columns[1], max_columns=columns[2]),
        overflow=OverflowRule(strategy=overflow[0], threshold=overflow[1], action=overflow[2]),
        compatible_with=compatible or [], renderer=renderer)


DEFINITIONS = [
    _definition("kpi", Category.DATA, "Highlight one quantitative fact", ["metric", "evidence"], "KPIData", (2, 3, 6), ("split", "more than 4 KPI cards", "start another KPI row or slide"), "render_kpi", ["A number is central to the argument"], ["chart", "conclusion"]),
    _definition("thesis", Category.TEXT, "State a main thought with supporting copy", ["thesis", "definition"], "TextData", (4, 8, 12), ("split", "body exceeds 500 characters", "separate thesis from evidence"), "render_thesis", ["The slide needs a definition or governing statement"]),
    _definition("list", Category.TEXT, "Present parallel short items", ["arguments", "features"], "ListData", (4, 6, 12), ("continue", "more than 6 items", "continue on the next slide"), "render_list", ["Items are peers and order matters or can be numbered"]),
    _definition("image", Category.MEDIA, "Show a photo, screenshot or illustration", ["visual_evidence"], "ImageData", (4, 7, 12), ("crop", "aspect ratio differs", "crop with cover or letterbox with contain"), "render_image", ["A real visual improves comprehension"]),
    _definition("chart", Category.DATA, "Encode a quantitative pattern", ["trend", "comparison", "distribution"], "ChartData", (5, 7, 12), ("split", "more than 12 categories", "filter or continue the chart"), "render_chart", ["The message depends on relationships between numbers"]),
    _definition("country_set", Category.DATA, "Show a set of jurisdictions", ["geography", "coverage"], "CountrySetData", (3, 5, 12), ("wrap", "more than one row", "wrap chips; group by region after 18"), "render_country_set", ["Countries are evidence, not a geographic metric"]),
    _definition("process", Category.RELATIONSHIP, "Show ordered stages", ["process", "sequence"], "ProcessData", (6, 12, 12), ("split", "more than 6 steps", "continue the process on a new slide"), "render_process", ["Order and transition are meaningful"]),
    _definition("hierarchy", Category.RELATIONSHIP, "Show parent-child structure", ["taxonomy", "decomposition"], "HierarchyData", (6, 12, 12), ("split", "depth exceeds 3", "create a drill-down slide"), "render_hierarchy", ["Elements have explicit ownership or nesting"]),
    _definition("comparison", Category.DATA, "Compare 2–3 alternatives", ["comparison", "decision"], "ComparisonData", (6, 12, 12), ("split", "more than 3 alternatives", "use multiple comparison slides"), "render_comparison", ["Alternatives share the same evaluation dimensions"]),
    _definition("table", Category.DATA, "Show exact values across dimensions", ["details", "lookup"], "TableData", (8, 12, 12), ("continue", "more than 8 rows", "repeat header on next slide"), "render_table", ["Exact lookup matters more than a visual trend"]),
    _definition("timeline", Category.RELATIONSHIP, "Show dated milestones", ["time", "roadmap"], "TimelineData", (8, 12, 12), ("continue", "more than 6 milestones", "continue as a second segment"), "render_timeline", ["Dates and chronology are essential"]),
    _definition("matrix", Category.RELATIONSHIP, "Position items on two axes", ["prioritization", "portfolio"], "MatrixData", (8, 12, 12), ("split", "more than 12 items", "show labels in a linked legend"), "render_matrix", ["Two independent dimensions drive the conclusion"]),
    _definition("quote", Category.TEXT, "Feature an attributed statement", ["expert_voice"], "QuoteData", (5, 8, 12), ("reject", "quote exceeds 420 characters", "shorten the quote editorially"), "render_quote", ["Authority or voice is part of the evidence"]),
    _definition("status", Category.NAVIGATION, "Show state and optional progress", ["status", "progress"], "StatusData", (2, 4, 6), ("wrap", "more than 4 statuses", "wrap into another row"), "render_status", ["The audience needs current state, not explanation"]),
    _definition("map", Category.DATA, "Locate geographic markers", ["geography", "distribution"], "MapData", (6, 8, 12), ("split", "labels overlap or markers exceed 24", "number markers and move labels to a legend"), "render_map", ["Spatial location is meaningful"]),
    _definition("logo_set", Category.MEDIA, "Show partners or participants", ["partners", "ecosystem"], "LogoSetData", (4, 6, 12), ("continue", "more than 12 logos", "continue the equal-cell grid"), "render_logo_set", ["Organization identity matters more than text"]),
    _definition("news_item", Category.TEXT, "Present a lead, regular or brief news item", ["news", "event"], "NewsItemData", (3, 6, 12), ("split", "summary exceeds 700 characters", "edit the summary or continue the article"), "render_news_item", ["The source material is an editorial news item"]),
    _definition("expert_comment", Category.TEXT, "Show attributed commentary with an avatar or logo", ["comment", "expert_voice"], "ExpertCommentData", (5, 8, 12), ("reject", "comment exceeds 650 characters", "edit the comment before layout"), "render_expert_comment", ["A person or organization interprets the facts"]),
    _definition("source_qr", Category.NAVIGATION, "Attach a source, date, link and optional QR", ["source", "reference"], "SourceQRData", (2, 3, 4), ("reject", "more than one source", "use a source list"), "render_source_qr", ["The audience may open the original publication"]),
    _definition("callout", Category.TEXT, "Emphasize context without creating another card", ["context", "important_info"], "CalloutData", (3, 5, 12), ("split", "text exceeds 320 characters", "move details into body copy"), "render_callout", ["A short contextual note needs visual priority"]),
    _definition("icon_card", Category.TEXT, "Pair a short explanation with an approved icon", ["feature", "category"], "IconCardData", (3, 4, 6), ("split", "body exceeds 320 characters", "use a thesis component"), "render_icon_card", ["An icon improves scanning and is not decorative"]),
    _definition("navigation", Category.NAVIGATION, "Show tabs, stages or an active section", ["navigation", "stage"], "NavigationData", (4, 8, 12), ("wrap", "more than 8 items", "use a contents slide"), "render_navigation", ["The audience needs orientation within a sequence"]),
    _definition("insight_exhibit", Category.DATA, "Bind an answer-first headline, exhibit and management implication", ["insight", "implication"], "InsightExhibitData", (8, 12, 12), ("split", "evidence or implication exceeds its limit", "move supporting detail to an appendix"), "render_insight_exhibit", ["The slide must answer a business question and show evidence"]),
    _definition("ranked_bar", Category.DATA, "Rank categories and emphasize one or two values", ["ranking", "comparison"], "RankedBarData", (6, 8, 12), ("split", "more than 15 categories", "show top categories and move the remainder to a table"), "render_ranked_bar", ["Relative order is the main message"]),
    _definition("waterfall", Category.DATA, "Explain how positive and negative drivers bridge two totals", ["decomposition", "bridge"], "WaterfallData", (7, 9, 12), ("split", "more than 8 drivers", "group minor drivers into Other"), "render_waterfall", ["The audience needs to understand change from start to end"]),
    _definition("survey_distribution", Category.DATA, "Show a 100% response distribution across questions or groups", ["survey", "sentiment"], "SurveyDistributionData", (7, 10, 12), ("split", "more than 10 rows", "continue with the same legend on another slide"), "render_survey_distribution", ["Responses form an ordered or diverging percentage distribution"]),
    _definition("small_multiples", Category.DATA, "Compare the same measure across several panels", ["comparison", "trend"], "SmallMultiplesData", (8, 12, 12), ("split", "more than 6 panels", "continue panels using the same scale"), "render_small_multiples", ["Repeated charts reveal variation across segments"]),
    _definition("scenario_range", Category.DATA, "Compare low, base and high scenarios", ["forecast", "uncertainty"], "ScenarioRangeData", (6, 9, 12), ("reject", "more than 5 scenarios", "merge scenarios or use a dedicated model table"), "render_scenario_range", ["The future outcome is uncertain and a single forecast would mislead"]),
    _definition("action_agenda", Category.RELATIONSHIP, "Translate findings into owned and timed actions", ["actions", "recommendations"], "ActionAgendaData", (8, 12, 12), ("continue", "more than 6 actions", "continue the agenda on another slide"), "render_action_agenda", ["The slide must tell leaders what to do next"]),
    _definition("executive_summary", Category.TEXT, "Summarize 2–4 answer-first findings and decisions", ["summary", "decisions"], "ExecutiveSummaryData", (8, 12, 12), ("reject", "more than 4 findings", "prioritize or create a second summary slide"), "render_executive_summary", ["Senior readers need the complete story in one slide"]),
    _definition("heatmap", Category.DATA, "Reveal concentration and patterns across two categorical dimensions", ["pattern", "portfolio"], "HeatmapData", (8, 12, 12), ("split", "matrix exceeds 12 × 10", "filter or divide the matrix"), "render_heatmap", ["Color intensity is more important than exact lookup"]),
]


class ComponentInstance(StrictModel):
    component: str
    data: dict[str, Any]
    columns: int | None = Field(default=None, ge=1, le=12)
    priority: int = Field(default=1, ge=1, le=3)


class SlidePlan(StrictModel):
    title: str
    main_message: str
    components: list[ComponentInstance] = Field(min_length=1, max_length=8)
    source_notes: list[str] = Field(default_factory=list)


class ComponentRegistry:
    def __init__(self, definitions: list[ComponentDefinition] | None = None):
        self._definitions = {item.id: item for item in definitions or DEFINITIONS}

    def get(self, component_id: str) -> ComponentDefinition:
        try:
            return self._definitions[component_id]
        except KeyError as exc:
            raise ValueError(f"Unknown component: {component_id}") from exc

    def validate_instance(self, instance: ComponentInstance) -> BaseModel:
        definition = self.get(instance.component)
        if instance.columns is not None and not definition.layout.min_columns <= instance.columns <= definition.layout.max_columns:
            raise ValueError(f"{instance.component} requires {definition.layout.min_columns}..{definition.layout.max_columns} columns")
        return PAYLOAD_MODELS[definition.payload_model].model_validate(instance.data)

    def validate_plan(self, plan: SlidePlan) -> list[BaseModel]:
        if sum(item.columns or self.get(item.component).layout.preferred_columns for item in plan.components) > 24:
            raise ValueError("Plan exceeds two 12-column rows; split it into multiple slides")
        return [self.validate_instance(item) for item in plan.components]

    def export(self, output_dir: Path) -> None:
        output_dir.mkdir(parents=True, exist_ok=True)
        catalog = {"version": 1, "components": [item.model_dump(mode="json") for item in self._definitions.values()]}
        (output_dir / "catalog.json").write_text(json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8")
        schemas = {name: model.model_json_schema() for name, model in PAYLOAD_MODELS.items()}
        schemas["SlidePlan"] = SlidePlan.model_json_schema()
        (output_dir / "schemas.json").write_text(json.dumps(schemas, ensure_ascii=False, indent=2), encoding="utf-8")


def write_llm_catalog(output_dir: Path) -> None:
    registry = ComponentRegistry(); registry.export(output_dir)
    example = SlidePlan(title="Открытые API расширяют доступ к финансовым сервисам", main_message="Более 90 юрисдикций внедрили или планируют Open API", components=[
        ComponentInstance(component="kpi", columns=4, priority=3, data={"value": "> 90", "label": "юрисдикций", "size": "xl"}),
        ComponentInstance(component="country_set", columns=8, data={"title": "Примеры", "countries": ["EU", "UK", "AE", "BR", "IN", "AU"]}),
        ComponentInstance(component="thesis", columns=12, data={"title": "Вывод", "body": "Обязательные и рекомендательные модели сосуществуют; выбор зависит от зрелости рынка."}),
    ], source_notes=["BIS Papers, 2026"])
    registry.validate_plan(example)
    (output_dir / "example-slide-plan.json").write_text(example.model_dump_json(indent=2), encoding="utf-8")
    guide = """# Component selection guide for language models

1. Extract `main_message`, evidence, relationships, media and sources.
2. Select components by `semantic_roles` and `select_when`; do not select by visual variety.
3. Produce a `SlidePlan` and validate it against `schemas.json`.
4. Use at most two 12-column rows. If the plan exceeds capacity, create another slide.
5. Never reduce font size to force content into a component. Follow its overflow rule.
6. Prefer `chart` for numerical relationships, `table` for exact lookup, `country_set` for a list of jurisdictions, and `map` only when location is meaningful.
7. Every slide must have one main message. Supporting components must prove or explain it.
"""
    (output_dir / "LLM-GUIDE.md").write_text(guide, encoding="utf-8")
