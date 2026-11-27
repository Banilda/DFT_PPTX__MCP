import pytest
from pydantic import ValidationError

from pptx_engine.component_registry import ComponentInstance, ComponentRegistry, SlidePlan


def test_registry_validates_component_payload():
    registry = ComponentRegistry()
    payload = registry.validate_instance(ComponentInstance(component="kpi", columns=3, data={"value": "42%", "label": "рост", "size": "l"}))
    assert payload.value == "42%"


def test_chart_requires_matching_category_lengths():
    registry = ComponentRegistry()
    with pytest.raises(ValidationError):
        registry.validate_instance(ComponentInstance(component="chart", data={"chart_type": "bar", "title": "Рост", "categories": ["A", "B"], "series": [{"name": "2026", "values": [1]}]}))


def test_plan_rejects_more_than_two_rows():
    registry = ComponentRegistry()
    plan = SlidePlan(title="T", main_message="M", components=[ComponentInstance(component="thesis", columns=12, data={"title": "A", "body": "B"}) for _ in range(3)])
    with pytest.raises(ValueError, match="two 12-column rows"):
        registry.validate_plan(plan)


def test_survey_distribution_requires_approximately_one_hundred_percent():
    registry = ComponentRegistry()
    with pytest.raises(ValidationError, match="approximately 100"):
        registry.validate_instance(ComponentInstance(component="survey_distribution", data={"question": "Q", "rows": [{"label": "All", "segments": [{"label": "Yes", "value": 40}, {"label": "No", "value": 40}]}]}))
