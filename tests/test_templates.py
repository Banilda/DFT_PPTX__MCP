from __future__ import annotations

import pytest
from pydantic import ValidationError

from pptx_engine.templates import parse_roles


def test_parse_roles() -> None:
    roles = parse_roles(["Title 1=slide_title", "Picture 2=image"])
    assert roles[0].shape_name == "Title 1"
    assert roles[1].role == "image"


def test_rejects_unknown_role() -> None:
    with pytest.raises(ValidationError):
        parse_roles(["Title 1=not-a-role"])


def test_rejects_malformed_role() -> None:
    with pytest.raises(ValueError):
        parse_roles(["missing separator"])
