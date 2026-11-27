from pathlib import Path

from pptx_engine.dynamic_draft import plan_dynamic_slides


def test_dynamic_planner_splits_dense_slides(monkeypatch) -> None:
    from pptx_engine import dynamic_draft
    from pptx_engine.draft import SlideContent

    monkeypatch.setattr(dynamic_draft, "extract_slide_content", lambda _: [
        SlideContent(1, "Short", [str(i) for i in range(5)]),
        SlideContent(2, "Dense", [str(i) for i in range(16)]),
    ])
    plan = plan_dynamic_slides(Path("ignored.pptx"))
    assert len(plan) == 3
    assert [item.source_slide for item in plan] == [1, 2, 2]
    assert [item.part for item in plan] == [1, 1, 2]
    assert [text for item in plan[1:] for text in item.items] == [str(i) for i in range(16)]
