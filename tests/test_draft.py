from pptx_engine.draft import balanced_chunks


def test_balanced_chunks_preserves_order_and_content() -> None:
    items = ["a" * 10, "b" * 5, "c" * 20, "d" * 3]
    chunks = balanced_chunks(items, 3)
    assert [item for chunk in chunks for item in chunk] == items
    assert len(chunks) == 3


def test_balanced_chunks_handles_empty_columns() -> None:
    assert balanced_chunks(["one"], 3) == [["one"], [], []]


def test_balanced_chunks_uses_available_columns() -> None:
    chunks = balanced_chunks([str(i) for i in range(7)], 3)
    assert all(chunks)
