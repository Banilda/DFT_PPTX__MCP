from __future__ import annotations

from pathlib import Path

import pytest

from pptx_engine import live_powerpoint


class Collection:
    def __init__(self, *items):
        self.items = list(items)

    @property
    def Count(self):
        return len(self.items)

    def Item(self, key):
        if isinstance(key, str):
            return next(item for item in self.items if item.Name == key)
        return self.items[key - 1]


class LayoutCollection(Collection):
    clipboard = None

    def __init__(self, *items):
        super().__init__(*items)
        self._reindex()

    def _reindex(self):
        for index, item in enumerate(self.items, 1):
            item.Index = index
            item.parent = self

    def Add(self, index):
        layout = FakeLayout("Custom Layout")
        self.items.insert(index - 1, layout)
        self._reindex()
        return layout

    def Paste(self, index):
        source = self.clipboard
        layout = FakeLayout(source.Name, *(FakeShape(shape.Name) for shape in source.Shapes.items))
        self.items.insert(index - 1, layout)
        self._reindex()
        return layout


class FakeTextRange:
    def __init__(self, text="Hello"):
        self.Text = text
        self.BoundHeight = 20.0
        self.Font = FakeFont()


class FakeColor:
    def __init__(self, rgb=0x332211):
        self.RGB = rgb
        self.ObjectThemeColor = 0


class FakeFill:
    def __init__(self):
        self.Visible = -1
        self.Type = 1
        self.ForeColor = FakeColor()
        self.Transparency = 0.0
        self.solid_calls = 0

    def Solid(self):
        self.solid_calls += 1


class FakeLine:
    def __init__(self):
        self.Visible = -1
        self.ForeColor = FakeColor()
        self.Weight = 1.0
        self.BeginArrowheadStyle = 1
        self.EndArrowheadStyle = 1


class FakeBorder(FakeLine):
    pass


class FakeCell:
    def __init__(self):
        self.Shape = FakeShape("Cell")
        self.Borders = Collection(*(FakeBorder() for _ in range(6)))


class FakeTable:
    def __init__(self, rows, columns):
        self.Rows = type("Rows", (), {"Count": rows})()
        self.Columns = type("Columns", (), {"Count": columns})()
        self.cells = [
            [FakeCell() for _ in range(columns)]
            for _ in range(rows)
        ]

    def Cell(self, row, column):
        return self.cells[row - 1][column - 1]


class FakeExcelCell:
    def __init__(self):
        self.Value = None
        self.NumberFormat = None


class FakeCells:
    def __init__(self):
        self.values = {}

    def __call__(self, row, column):
        return self.values.setdefault((row, column), FakeExcelCell())

    def Clear(self):
        self.values.clear()


class FakeWorksheet:
    def __init__(self):
        self.Name = "Sheet1"
        self.Cells = FakeCells()


class FakeWorkbook:
    def __init__(self):
        self.worksheet = FakeWorksheet()
        self.Worksheets = Collection(self.worksheet)
        self.closed = False

    def Close(self, save_changes):
        self.closed = True


class FakeChartData:
    def __init__(self):
        self.Workbook = FakeWorkbook()
        self.activated = False

    def Activate(self):
        self.activated = True


class FakeSeries:
    def __init__(self, name, categories, values):
        self.Name = name
        self.XValues = tuple(categories)
        self.Values = tuple(values)
        self.Format = type("SeriesFormat", (), {"Fill": FakeFill(), "Line": FakeLine()})()


class FakeSeriesCollection(Collection):
    def __call__(self):
        return self


class FakeChart:
    def __init__(self, chart_type):
        self.ChartType = chart_type
        self.ChartData = FakeChartData()
        self.HasTitle = False
        self.ChartTitle = type("ChartTitle", (), {"Text": ""})()
        self.HasLegend = True
        self._series = FakeSeriesCollection()

    def SetSourceData(self, source):
        cells = self.ChartData.Workbook.worksheet.Cells
        max_row = max(row for row, _ in cells.values)
        max_column = max(column for _, column in cells.values)
        categories = [cells(1, column).Value for column in range(2, max_column + 1)]
        series = []
        for row in range(2, max_row + 1):
            name = cells(row, 1).Value
            values = [cells(row, column).Value for column in range(2, max_column + 1)]
            series.append(FakeSeries(name, categories, values))
        self._series = FakeSeriesCollection(*series)

    def SeriesCollection(self, *args):
        if args:
            return self._series.Item(args[0])
        return self._series

    def Refresh(self):
        pass


class FakeFont:
    def __init__(self):
        self.Name = "Aptos"
        self.Size = 18.0
        self.Bold = 0
        self.Italic = 0
        self.Fill = FakeFill()


class FakeFrame:
    def __init__(self):
        self.TextRange = FakeTextRange()
        self.MarginTop = 5.0
        self.MarginBottom = 5.0


class FakeShape:
    def __init__(self, name="Title", shape_type=17, placeholder_type=None, has_text=True):
        self.Name = name
        self.Type = shape_type
        self.Left, self.Top, self.Width, self.Height = 10.0, 20.0, 300.0, 50.0
        self.Rotation = 0.0
        self.ZOrderPosition = 1
        self.HasTextFrame = has_text
        self.TextFrame2 = FakeFrame()
        self.Fill = FakeFill()
        self.Line = FakeLine()
        self.parent = None
        self.PlaceholderFormat = type(
            "PlaceholderFormat",
            (),
            {"Type": placeholder_type, "ContainedType": 1, "Index": 1},
        )()
        self.HasTable = False
        self.Table = None
        self.HasChart = False
        self.Chart = None

    def Delete(self):
        self.parent.items.remove(self)


class ShapeCollection(Collection):
    def __init__(self, *items):
        super().__init__(*items)
        for item in self.items:
            item.parent = self

    def AddPlaceholder(self, type_code, left, top, width, height):
        shape = FakeShape(
            f"Placeholder {len(self.items) + 1}",
            shape_type=14,
            placeholder_type=type_code,
        )
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        shape.parent = self
        self.items.append(shape)
        return shape

    def _add(self, shape):
        shape.parent = self
        shape.ZOrderPosition = len(self.items) + 1
        self.items.append(shape)
        return shape

    def AddTextbox(self, orientation, left, top, width, height):
        shape = FakeShape(f"TextBox {len(self.items) + 1}")
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        return self._add(shape)

    def AddShape(self, shape_type, left, top, width, height):
        shape = FakeShape(f"Shape {len(self.items) + 1}", shape_type=shape_type)
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        return self._add(shape)

    def AddLine(self, begin_x, begin_y, end_x, end_y):
        shape = FakeShape(f"Line {len(self.items) + 1}", shape_type=9, has_text=False)
        shape.Left, shape.Top = min(begin_x, end_x), min(begin_y, end_y)
        shape.Width, shape.Height = abs(end_x - begin_x), abs(end_y - begin_y)
        return self._add(shape)

    def AddPicture(self, filename, link_to_file, save_with_document, left, top, width, height):
        shape = FakeShape(f"Picture {len(self.items) + 1}", shape_type=13, has_text=False)
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        shape.SourceFile = filename
        return self._add(shape)

    def AddTable(self, rows, columns, left, top, width, height):
        shape = FakeShape(f"Table {len(self.items) + 1}", shape_type=19, has_text=False)
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        shape.HasTable = True
        shape.Table = FakeTable(rows, columns)
        return self._add(shape)

    def AddChart2(self, style, chart_type, left, top, width, height, new_layout):
        shape = FakeShape(f"Chart {len(self.items) + 1}", shape_type=3, has_text=False)
        shape.Left, shape.Top, shape.Width, shape.Height = left, top, width, height
        shape.HasChart = True
        shape.Chart = FakeChart(chart_type)
        return self._add(shape)


class FakeLayout:
    def __init__(self, name, *shapes):
        self.Name = name
        self.MatchingName = name
        self.Shapes = ShapeCollection(*shapes)
        self.Index = 0
        self.parent = None

    def Duplicate(self):
        duplicate = FakeLayout(self.Name, *(FakeShape(shape.Name) for shape in self.Shapes.items))
        self.parent.items.insert(self.Index, duplicate)
        self.parent._reindex()
        return duplicate

    def Copy(self):
        LayoutCollection.clipboard = self
        self.parent.clipboard = self

    def Delete(self):
        self.parent.items.remove(self)
        self.parent._reindex()


class FakeMaster:
    def __init__(self):
        self.Name = "Main Master"
        self.Shapes = Collection(FakeShape("Master title"))
        self.CustomLayouts = LayoutCollection(
            FakeLayout("Title", FakeShape("Layout title")),
            FakeLayout("Content", FakeShape("Layout body")),
        )


class FakeDesign:
    def __init__(self):
        self.Name = "Corporate"
        self.SlideMaster = FakeMaster()


class FakeTags:
    def __init__(self):
        self.values = {}

    def Add(self, name, value):
        self.values[name] = value

    def Value(self, name):
        return self.values.get(name, "")

    def Item(self, name):
        return self.values.get(name, "")


class FakeSlide:
    next_id = 100

    def __init__(self, layout=None):
        self.SlideID = FakeSlide.next_id
        FakeSlide.next_id += 1
        self.Tags = FakeTags()
        self.Name = "Slide1"
        if layout is None:
            self.Shapes = ShapeCollection(FakeShape())
            self.CustomLayout = FakeLayout("Old")
        else:
            copied_shapes = [
                FakeShape(shape.Name, shape.Type, shape.PlaceholderFormat.Type)
                for shape in layout.Shapes.items
            ]
            self.Shapes = ShapeCollection(*copied_shapes)
            self.CustomLayout = layout
        self.Master = FakeMaster()
        self.Design = type("SlideDesign", (), {"Name": "Other"})()
        self.SlideIndex = 1
        self.parent = None

    def Delete(self):
        self.parent.items.remove(self)
        self.parent._reindex()


class SlideCollection(Collection):
    def __init__(self, *items):
        super().__init__(*items)
        self._reindex()

    def _reindex(self):
        for index, slide in enumerate(self.items, 1):
            slide.SlideIndex = index
            slide.Name = f"Slide{index}"
            slide.parent = self

    def AddSlide(self, index, layout):
        slide = FakeSlide(layout)
        self.items.insert(index - 1, slide)
        self._reindex()
        return slide


class FakePresentation:
    def __init__(self):
        self.Name = "deck.pptx"
        self.FullName = "C:/deck.pptx"
        self.Saved = False
        self.ReadOnly = False
        self.Slides = SlideCollection(FakeSlide())
        self.Designs = Collection(FakeDesign())
        self.PageSetup = type("PageSetup", (), {"SlideWidth": 960.0, "SlideHeight": 540.0})()
        self.checkpoint = None

    def SaveCopyAs(self, path):
        self.checkpoint = path


class FakeApp:
    def __init__(self):
        self.Version = "16.0"
        self.Visible = True
        self.ActivePresentation = FakePresentation()
        self.Presentations = Collection(self.ActivePresentation)


@pytest.fixture
def fake_app(monkeypatch):
    app = FakeApp()

    class Context:
        def __enter__(self):
            return app

        def __exit__(self, *_):
            return False

    monkeypatch.setattr(live_powerpoint, "active_powerpoint_app", Context)
    return app


def test_status_and_master_discovery(fake_app) -> None:
    assert live_powerpoint.powerpoint_status()["active_presentation"] == "deck.pptx"
    masters = live_powerpoint.list_masters()
    assert masters[0]["design_name"] == "Corporate"
    assert [layout["name"] for layout in masters[0]["layouts"]] == ["Title", "Content"]


def test_cb_stem_preset_is_discoverable() -> None:
    presets = live_powerpoint.list_presets()
    assert [preset["id"] for preset in presets] == ["cb-dft", "cb-stem"]
    preset = live_powerpoint.inspect_preset("CB-STEM")
    assert preset["roles"]["title"]["font_name"] == "CB_Stem Medium"
    assert preset["roles"]["body"]["font_name"] == "CB_Stem Light"


def test_cb_dft_preset_contains_native_design_tokens() -> None:
    preset = live_powerpoint.inspect_preset("cb-dft")
    assert preset["kind"] == "powerpoint_design"
    assert preset["slide_size"] == {"width_pt": 960.0, "height_pt": 540.0, "aspect_ratio": "16:9"}
    assert preset["theme"]["colors"]["accent_1"] == "#0088BB"
    assert preset["theme"]["major_font"] == "CB_Stem Medium"
    assert [layout["name"] for layout in preset["layouts"]][:3] == [
        "Титульный слайд",
        "Разделитель слайдов",
        "Заголовок и объект",
    ]
    assert preset["component_examples"]["chart"][0]["slide"] == 26


def test_apply_cb_stem_preset_to_slide_preserves_size_by_default(fake_app, tmp_path: Path) -> None:
    shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item(1)
    shape.Name = "Content"
    shape.TextFrame2.TextRange.Font.Size = 23
    result = live_powerpoint.apply_typography_preset(
        "cb-stem",
        tmp_path / "before-preset.pptx",
        scope="slide",
        slide_number=1,
    )
    assert result["changed_count"] == 1
    assert result["changes"][0]["role"] == "body"
    assert shape.TextFrame2.TextRange.Font.Name == "CB_Stem Light"
    assert shape.TextFrame2.TextRange.Font.NameComplexScript == "CB_Stem Light"
    assert shape.TextFrame2.TextRange.Font.Size == 23
    assert fake_app.ActivePresentation.checkpoint == str((tmp_path / "before-preset.pptx").resolve())


def test_apply_cb_stem_preset_can_standardize_sizes(fake_app, tmp_path: Path) -> None:
    shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item(1)
    shape.Name = "Executive Title"
    result = live_powerpoint.apply_typography_preset(
        "cb-stem",
        tmp_path / "before-size-standardization.pptx",
        scope="slide",
        slide_number=1,
        change_font_size=True,
    )
    assert result["changes"][0]["role"] == "title"
    assert shape.TextFrame2.TextRange.Font.Name == "CB_Stem Medium"
    assert shape.TextFrame2.TextRange.Font.Size == 28


def test_fit_slide_text_frames_checkpoints_and_increases_height(fake_app, tmp_path: Path) -> None:
    shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item(1)
    shape.Name = "Overflowing"
    shape.Height = 10
    before_width = shape.Width
    shape.TextFrame2.TextRange.BoundHeight = 20
    result = live_powerpoint.fit_slide_text_frames(
        [{"slide_number": 1, "shape_name": "Overflowing"}],
        tmp_path / "before-fit.pptx",
        padding_pt=1,
    )
    assert result["changed_count"] == 1
    assert result["changes"][0]["before_height"] == 10
    assert result["changes"][0]["after_height"] == 21
    assert shape.Width == before_width
    assert fake_app.ActivePresentation.checkpoint == str((tmp_path / "before-fit.pptx").resolve())


def test_update_slide_shape_geometry_preserves_text(fake_app, tmp_path: Path) -> None:
    shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item(1)
    original_text = shape.TextFrame2.TextRange.Text
    result = live_powerpoint.update_slide_shape_geometry(
        1, shape.Name, tmp_path / "before-geometry.pptx", top=42, height=80,
    )
    assert result["after"]["top"] == 42
    assert result["after"]["height"] == 80
    assert shape.TextFrame2.TextRange.Text == original_text


def test_slide_rebuild_workflow_keeps_source_until_approval(fake_app, tmp_path: Path) -> None:
    source = fake_app.ActivePresentation.Slides.Item(1)
    source_id = source.SlideID
    source_text = source.Shapes.Item(1).TextFrame2.TextRange.Text
    started = live_powerpoint.start_slide_rebuild(
        1, 1, 2, tmp_path / "before-draft.pptx",
    )
    assert started["source_unchanged"] is True
    assert fake_app.ActivePresentation.Slides.Count == 2
    assert fake_app.ActivePresentation.Slides.Item(1).SlideID == source_id
    assert fake_app.ActivePresentation.Slides.Item(1).Shapes.Item(1).TextFrame2.TextRange.Text == source_text
    draft = fake_app.ActivePresentation.Slides.Item(2)
    assert draft.Tags.Value(live_powerpoint.DRAFT_SOURCE_TAG) == str(source_id)

    with pytest.raises(ValueError, match="user_approved"):
        live_powerpoint.approve_slide_rebuild(
            1, 2, tmp_path / "should-not-write.pptx",
        )
    approved = live_powerpoint.approve_slide_rebuild(
        1, 2, tmp_path / "before-approval.pptx", user_approved=True,
    )
    assert fake_app.ActivePresentation.Slides.Count == 1
    assert approved["approved_slide_number"] == 1
    assert fake_app.ActivePresentation.Slides.Item(1).SlideID == draft.SlideID


def test_apply_layout_uses_native_custom_layout(fake_app) -> None:
    result = live_powerpoint.apply_layout(1, 1, 2)
    assert result["previous_layout"] == "Old"
    assert result["layout"] == "Content"
    assert fake_app.ActivePresentation.Slides.Item(1).CustomLayout.Name == "Content"


def test_inspect_master_and_layout_shapes(fake_app) -> None:
    master = live_powerpoint.inspect_master(1)
    layout = live_powerpoint.inspect_master(1, 2)
    assert master["scope"] == "master"
    assert master["shapes"][0]["name"] == "Master title"
    assert layout["scope"] == "layout"
    assert layout["shapes"][0]["name"] == "Layout body"


def test_update_master_shape_creates_checkpoint_before_edit(fake_app, tmp_path: Path) -> None:
    checkpoint = tmp_path / "before-master-edit.pptx"
    result = live_powerpoint.update_master_shape(
        1,
        "Master title",
        checkpoint,
        text="Updated master",
        left=42,
        width=420,
    )
    shape = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.Shapes.Item("Master title")
    assert fake_app.ActivePresentation.checkpoint == str(checkpoint.resolve())
    assert shape.TextFrame2.TextRange.Text == "Updated master"
    assert shape.Left == 42
    assert shape.Width == 420
    assert result["scope"] == "master"


def test_update_layout_shape_targets_custom_layout(fake_app, tmp_path: Path) -> None:
    result = live_powerpoint.update_master_shape(
        1,
        "Layout body",
        tmp_path / "before-layout-edit.pptx",
        layout_index=2,
        top=88,
    )
    assert result["scope"] == "layout"
    assert result["after"]["top"] == 88


def test_update_master_shape_style_uses_native_powerpoint_properties(fake_app, tmp_path: Path) -> None:
    result = live_powerpoint.update_master_shape_style(
        1,
        "Master title",
        tmp_path / "before-style-edit.pptx",
        fill_rgb="#123456",
        fill_transparency=0.25,
        line_rgb="#ABCDEF",
        line_weight_pt=2.5,
        font_name="Arial",
        font_size_pt=24,
        font_bold=True,
        font_rgb="#010203",
    )
    shape = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.Shapes.Item("Master title")
    assert shape.Fill.solid_calls == 1
    assert shape.Fill.ForeColor.RGB == 0x563412
    assert shape.Line.ForeColor.RGB == 0xEFCDAB
    assert shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB == 0x030201
    assert result["after"]["fill"]["rgb"] == "#123456"
    assert result["after"]["line"]["weight_pt"] == 2.5
    assert result["after"]["font"]["name"] == "Arial"


def test_update_master_shape_style_supports_theme_colors(fake_app, tmp_path: Path) -> None:
    live_powerpoint.update_master_shape_style(
        1,
        "Master title",
        tmp_path / "before-theme-edit.pptx",
        fill_theme_color=5,
        line_theme_color=6,
        font_theme_color=7,
    )
    shape = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.Shapes.Item("Master title")
    assert shape.Fill.ForeColor.ObjectThemeColor == 5
    assert shape.Line.ForeColor.ObjectThemeColor == 6
    assert shape.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor == 7


def test_update_master_shape_style_rejects_rgb_and_theme_color_together(fake_app, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="either fill_rgb"):
        live_powerpoint.update_master_shape_style(
            1,
            "Master title",
            tmp_path / "unused.pptx",
            fill_rgb="#123456",
            fill_theme_color=5,
        )


def test_create_duplicate_and_rename_custom_layout(fake_app, tmp_path: Path) -> None:
    created = live_powerpoint.create_custom_layout(
        1, "New layout", tmp_path / "before-create.pptx", insert_index=2
    )
    assert created["layout"]["name"] == "New layout"
    assert created["layout"]["index"] == 2

    duplicated = live_powerpoint.duplicate_custom_layout(
        1, 2, "Duplicated layout", tmp_path / "before-duplicate.pptx"
    )
    assert duplicated["layout"]["name"] == "Duplicated layout"

    renamed = live_powerpoint.rename_custom_layout(
        1, 3, "Renamed layout", tmp_path / "before-rename.pptx"
    )
    assert renamed["before"]["name"] == "Duplicated layout"
    assert renamed["after"]["name"] == "Renamed layout"


def test_create_custom_layout_can_clear_inherited_shapes(fake_app, tmp_path: Path) -> None:
    created = live_powerpoint.create_custom_layout(
        1,
        "Blank system layout",
        tmp_path / "before-blank-layout.pptx",
        clear_shapes=True,
    )
    assert created["layout"]["shape_count"] == 0


def test_delete_custom_layout_refuses_layout_in_use(fake_app, tmp_path: Path) -> None:
    presentation = fake_app.ActivePresentation
    layout = presentation.Designs.Item(1).SlideMaster.CustomLayouts.Item(1)
    presentation.Slides.Item(1).CustomLayout = layout
    presentation.Slides.Item(1).Design.Name = "Corporate"
    with pytest.raises(ValueError, match="used by slides"):
        live_powerpoint.delete_custom_layout(
            1, 1, tmp_path / "unused.pptx"
        )


def test_delete_unused_custom_layout(fake_app, tmp_path: Path) -> None:
    before = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.CustomLayouts.Count
    result = live_powerpoint.delete_custom_layout(
        1, 2, tmp_path / "before-delete.pptx"
    )
    after = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.CustomLayouts.Count
    assert after == before - 1
    assert result["deleted"]["name"] == "Content"


def test_copy_custom_layout_between_open_presentations(fake_app, tmp_path: Path) -> None:
    source = fake_app.ActivePresentation
    source.Name = "source.pptx"
    source.FullName = "C:/source.pptx"
    destination = FakePresentation()
    destination.Name = "destination.pptx"
    destination.FullName = "C:/destination.pptx"
    fake_app.Presentations.items.append(destination)

    result = live_powerpoint.copy_custom_layout(
        "source.pptx",
        1,
        1,
        "destination.pptx",
        1,
        "Imported layout",
        tmp_path / "destination-before-copy.pptx",
    )
    assert result["layout"]["name"] == "Imported layout"
    assert destination.Designs.Item(1).SlideMaster.CustomLayouts.Count == 3
    assert destination.checkpoint == str((tmp_path / "destination-before-copy.pptx").resolve())


def test_add_and_delete_layout_placeholder(fake_app, tmp_path: Path) -> None:
    added = live_powerpoint.add_layout_placeholder(
        1,
        1,
        "picture",
        100,
        120,
        400,
        250,
        tmp_path / "before-placeholder.pptx",
        name="Hero image",
    )
    assert added["placeholder"]["name"] == "Hero image"
    assert added["placeholder"]["placeholder"]["type"] == 18

    deleted = live_powerpoint.delete_layout_shape(
        1,
        1,
        "Hero image",
        tmp_path / "before-placeholder-delete.pptx",
    )
    assert deleted["deleted"]["name"] == "Hero image"


def test_add_layout_placeholder_rejects_out_of_bounds(fake_app, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="exceeds slide bounds"):
        live_powerpoint.add_layout_placeholder(
            1, 1, "body", 900, 10, 100, 100, tmp_path / "unused.pptx"
        )


def test_create_slide_from_layout_and_fill_semantic_placeholders(fake_app, tmp_path: Path) -> None:
    layout = fake_app.ActivePresentation.Designs.Item(1).SlideMaster.CustomLayouts.Item(1)
    layout.Shapes = ShapeCollection(
        FakeShape("Deck title", 14, 1),
        FakeShape("Main body", 14, 2),
        FakeShape("Second body", 14, 2),
    )
    result = live_powerpoint.create_slide_from_layout(
        1,
        1,
        tmp_path / "before-new-slide.pptx",
        values={"title": "Market overview", "body": "First", "body#2": "Second"},
    )
    slide = fake_app.ActivePresentation.Slides.Item(result["slide_number"])
    assert slide.Shapes.Item("Deck title").TextFrame2.TextRange.Text == "Market overview"
    assert slide.Shapes.Item("Main body").TextFrame2.TextRange.Text == "First"
    assert slide.Shapes.Item("Second body").TextFrame2.TextRange.Text == "Second"


def test_fill_slide_placeholders_resolves_exact_shape_name(fake_app, tmp_path: Path) -> None:
    slide = fake_app.ActivePresentation.Slides.Item(1)
    slide.Shapes = ShapeCollection(FakeShape("Executive title", 14, 1))
    result = live_powerpoint.fill_slide_placeholders(
        1,
        {"Executive title": "Exact match"},
        tmp_path / "before-fill.pptx",
    )
    assert slide.Shapes.Item("Executive title").TextFrame2.TextRange.Text == "Exact match"
    assert result["changes"][0]["shape_name"] == "Executive title"


def test_create_slide_rolls_back_when_placeholder_mapping_fails(fake_app, tmp_path: Path) -> None:
    before = fake_app.ActivePresentation.Slides.Count
    with pytest.raises(ValueError, match="no placeholder"):
        live_powerpoint.create_slide_from_layout(
            1,
            1,
            tmp_path / "before-failed-slide.pptx",
            values={"chart": "Missing chart placeholder"},
        )
    assert fake_app.ActivePresentation.Slides.Count == before


def test_add_text_box_shape_line_and_delete(fake_app, tmp_path: Path) -> None:
    text_box = live_powerpoint.add_slide_text_box(
        1,
        "Key message",
        50,
        60,
        300,
        80,
        tmp_path / "before-textbox.pptx",
        name="Key message",
        font_name="Arial",
        font_size_pt=24,
        font_bold=True,
        font_rgb="#112233",
    )
    assert text_box["shape"]["text"] == "Key message"
    assert text_box["shape"]["font"]["name"] == "Arial"

    shape = live_powerpoint.add_slide_shape(
        1,
        "rounded_rectangle",
        50,
        180,
        250,
        100,
        tmp_path / "before-shape.pptx",
        name="Metric card",
        text="42%",
        fill_rgb="#DDEEFF",
        line_rgb="#123456",
    )
    assert shape["shape"]["name"] == "Metric card"
    assert shape["shape"]["fill"]["rgb"] == "#DDEEFF"

    line = live_powerpoint.add_slide_line(
        1,
        10,
        10,
        200,
        100,
        tmp_path / "before-line.pptx",
        name="Flow arrow",
        line_rgb="#010203",
        line_weight_pt=2,
        end_arrow="triangle",
    )
    line_shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item("Flow arrow")
    assert line_shape.Line.EndArrowheadStyle == 2
    assert line["shape"]["line"]["rgb"] == "#010203"

    deleted = live_powerpoint.delete_slide_shape(
        1, "Metric card", tmp_path / "before-delete-slide-shape.pptx"
    )
    assert deleted["deleted"]["name"] == "Metric card"


def test_add_slide_image_accepts_svg(fake_app, tmp_path: Path) -> None:
    svg = tmp_path / "icon.svg"
    svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>', encoding="utf-8")
    result = live_powerpoint.add_slide_image(
        1,
        svg,
        400,
        100,
        120,
        120,
        tmp_path / "before-image.pptx",
        name="Native SVG",
    )
    assert result["shape"]["name"] == "Native SVG"
    assert result["shape"]["is_svg"] is True


def test_add_slide_shape_rolls_back_on_invalid_style(fake_app, tmp_path: Path) -> None:
    slide = fake_app.ActivePresentation.Slides.Item(1)
    before = slide.Shapes.Count
    with pytest.raises(ValueError, match="RRGGBB"):
        live_powerpoint.add_slide_shape(
            1,
            "rectangle",
            10,
            10,
            100,
            100,
            tmp_path / "before-invalid-shape.pptx",
            fill_rgb="bad",
        )
    assert slide.Shapes.Count == before


def test_add_and_update_native_slide_table(fake_app, tmp_path: Path) -> None:
    created = live_powerpoint.add_slide_table(
        1,
        [["Metric", "2025", "2026"], ["Users", 120, 180], ["Revenue", 4.2, 7.5]],
        60,
        120,
        700,
        250,
        tmp_path / "before-table.pptx",
        name="KPI table",
        font_name="Arial",
        font_size_pt=16,
        header_fill_rgb="#003366",
        body_fill_rgb="#F5F7F8",
        header_font_rgb="#FFFFFF",
        body_font_rgb="#202020",
        border_rgb="#AABBCC",
        border_weight_pt=1,
    )
    assert created["shape"]["table"]["rows"] == 3
    assert created["shape"]["table"]["data"][1] == ["Users", "120", "180"]

    updated = live_powerpoint.update_slide_table(
        1,
        "KPI table",
        [["Metric", "2025", "2026"], ["Users", 130, 190], ["Revenue", 5, 8]],
        tmp_path / "before-table-update.pptx",
    )
    assert updated["before"]["data"][1][1] == "120"
    assert updated["after"]["data"][1][1] == "130"


def test_add_slide_table_rejects_ragged_data(fake_app, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="same number of columns"):
        live_powerpoint.add_slide_table(
            1,
            [["A", "B"], ["only one"]],
            10,
            10,
            300,
            200,
            tmp_path / "unused.pptx",
        )


def test_update_slide_table_requires_matching_dimensions(fake_app, tmp_path: Path) -> None:
    live_powerpoint.add_slide_table(
        1,
        [["A", "B"], [1, 2]],
        10,
        10,
        300,
        200,
        tmp_path / "before-small-table.pptx",
        name="Small table",
    )
    with pytest.raises(ValueError, match="dimensions"):
        live_powerpoint.update_slide_table(
            1,
            "Small table",
            [["A", "B", "C"]],
            tmp_path / "unused-update.pptx",
        )


def test_add_and_update_native_slide_chart(fake_app, tmp_path: Path) -> None:
    created = live_powerpoint.add_slide_chart(
        1,
        "column_clustered",
        ["2024", "2025", "2026"],
        {"Users": [100, 140, 190], "Revenue": [4.2, 6.1, 8.5]},
        80,
        100,
        700,
        320,
        tmp_path / "before-chart.pptx",
        name="Growth chart",
        title="Growth",
        show_legend=True,
        series_colors=["#0055AA", "#FF8800"],
    )
    chart = created["shape"]["chart"]
    assert chart["type"] == "column_clustered"
    assert chart["title"] == "Growth"
    assert chart["series"][0]["values"] == [100.0, 140.0, 190.0]

    updated = live_powerpoint.update_slide_chart(
        1,
        "Growth chart",
        ["2025", "2026", "2027"],
        {"Users": [140, 190, 240], "Revenue": [6.1, 8.5, 11.0]},
        tmp_path / "before-chart-update.pptx",
        title="Updated growth",
        series_colors=["#112233", "#445566"],
    )
    assert updated["before"]["title"] == "Growth"
    assert updated["after"]["title"] == "Updated growth"
    assert updated["after"]["series"][0]["categories"] == ["2025", "2026", "2027"]


def test_pie_chart_requires_one_series(fake_app, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="exactly one series"):
        live_powerpoint.add_slide_chart(
            1,
            "pie",
            ["A", "B"],
            {"One": [1, 2], "Two": [3, 4]},
            10,
            10,
            300,
            200,
            tmp_path / "unused-chart.pptx",
        )


def test_chart_rejects_mismatched_series_length(fake_app, tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="categories"):
        live_powerpoint.add_slide_chart(
            1,
            "line",
            ["A", "B", "C"],
            {"Series": [1, 2]},
            10,
            10,
            300,
            200,
            tmp_path / "unused-chart.pptx",
        )


@pytest.mark.parametrize("color", ["12345", "#GG0000", "red"])
def test_update_master_shape_style_rejects_invalid_colors(fake_app, tmp_path: Path, color: str) -> None:
    with pytest.raises(ValueError, match="RRGGBB"):
        live_powerpoint.update_master_shape_style(
            1,
            "Master title",
            tmp_path / "unused.pptx",
            fill_rgb=color,
        )


def test_replace_text_restores_geometry_and_reports_overflow(fake_app) -> None:
    shape = fake_app.ActivePresentation.Slides.Item(1).Shapes.Item("Title")
    before = (shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation)
    result = live_powerpoint.replace_text(1, "Title", "New text")
    after = (shape.Left, shape.Top, shape.Width, shape.Height, shape.Rotation)
    assert before == after
    assert shape.TextFrame2.TextRange.Text == "New text"
    assert result["vertical_overflow"] is False


def test_checkpoint_refuses_existing_file(fake_app, tmp_path: Path) -> None:
    existing = tmp_path / "checkpoint.pptx"
    existing.write_bytes(b"existing")
    with pytest.raises(FileExistsError):
        live_powerpoint.save_checkpoint(existing)


def test_checkpoint_refuses_active_presentation(fake_app) -> None:
    with pytest.raises(ValueError, match="must differ"):
        live_powerpoint.save_checkpoint(Path("C:/deck.pptx"))


def test_mcp_catalog_separates_read_and_write_tools() -> None:
    pytest.importorskip("mcp")
    from pptx_engine.mcp_server import create_server

    tools = create_server()._tool_manager._tools
    assert tools["powerpoint_status"].annotations.readOnlyHint is True
    assert tools["apply_layout"].annotations.readOnlyHint is False
    assert tools["apply_layout"].annotations.destructiveHint is True
    assert tools["inspect_master"].annotations.readOnlyHint is True
    assert tools["update_master_shape"].annotations.destructiveHint is True
    assert tools["update_master_shape_style"].annotations.destructiveHint is True
    assert tools["create_custom_layout"].annotations.destructiveHint is True
    assert tools["delete_custom_layout"].annotations.destructiveHint is True
    assert tools["copy_custom_layout"].annotations.destructiveHint is True
    assert tools["add_layout_placeholder"].annotations.destructiveHint is True
    assert tools["create_slide_from_layout"].annotations.destructiveHint is True
    assert tools["fill_slide_placeholders"].annotations.destructiveHint is True
    assert tools["add_slide_text_box"].annotations.destructiveHint is True
    assert tools["add_slide_shape"].annotations.destructiveHint is True
    assert tools["add_slide_image"].annotations.destructiveHint is True
    assert tools["add_slide_table"].annotations.destructiveHint is True
    assert tools["update_slide_table"].annotations.destructiveHint is True
    assert tools["add_slide_chart"].annotations.destructiveHint is True
    assert tools["update_slide_chart"].annotations.destructiveHint is True
