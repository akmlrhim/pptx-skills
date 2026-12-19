from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK

from art import visual
from drawing import box, contrast, fields, mix, number, require, set_font, string


def poster(p, s):
    visual(p, s["visual"], (488, 38, 434, 464))
    if "label" in s:
        p.text(s["label"], (42, 32, 423, 38), 15, "bold")
    p.text(s["title"], (40, 82, 427, 284), 124, "display", minimum=38, name="Title")
    p.text(s["body"], (43, 386, 413, 115), 22, minimum=17)


def feature(p, s):
    area = (0, 0, 482, 540) if isinstance(s["visual"], dict) else (33, 42, 451, 456)
    visual(p, s["visual"], area)
    p.text(s["title"], (527, 46, 392, 225), 80, "display", minimum=33, anchor="bottom",
           color=p.emphasis, name="Title")
    p.text(s["body"], (530, 304, 380, 193), 22, minimum=17, anchor="top")


def panorama(p, s):
    p.text(s["title"], (42, 28, 532, 151), 70, "display", minimum=32, name="Title")
    p.text(s["body"], (615, 33, 302, 144), 20, minimum=16)
    visual(p, s["visual"], (0, 188, 960, 352))


def statement(p, s):
    if "body" in s:
        p.text(s["title"], (40, 37, 876, 308), 123, "display", minimum=40, name="Title")
        p.text(s["body"], (390, 380, 526, 115), 22, minimum=17)
    else:
        p.text(s["title"], (43, 35, 874, 470), 156, "display", minimum=44, name="Title")


def rows(p, s):
    pairs = s["rows"]
    require(isinstance(pairs, list) and 2 <= len(pairs) <= 5, "Use 2 to 5 rows.")
    p.text(s["title"], (41, 42, 337, 237), 68, "display", minimum=32, anchor="top",
           color=p.emphasis, name="Title")
    if "body" in s:
        p.text(s["body"], (43, 316, 305, 175), 19, minimum=16, anchor="bottom")
    step = 456 / len(pairs)
    for i, pair in enumerate(pairs):
        require(isinstance(pair, list) and len(pair) == 2, 'Each row must be a ["label", "description"] pair.')
        top = 42 + i * step
        p.shape("rect", (406, top, 510, 1), mix(p.bg, p.fg, .6))
        p.text(pair[0], (406, top + 3, 156, step - 6), 21, "bold", minimum=15)
        p.text(pair[1], (579, top + 3, 337, step - 6), 20, minimum=16)
    p.shape("rect", (406, 498, 510, 1), mix(p.bg, p.fg, .6))


def metric(p, s):
    p.text(s["value"], (32, 55, 448, 275), 235, "display", minimum=80, color=p.emphasis, name="Value")
    p.text(s["unit"], (43, 346, 433, 67), 25, "bold", minimum=18)
    p.text(s["title"], (515, 60, 404, 190), 56, "display", minimum=32, anchor="bottom", name="Title")
    p.text(s["body"], (518, 280, 385, 170), 21, minimum=17, anchor="top")


def chart(p, s):
    data = s["data"]
    require(isinstance(data, list) and 2 <= len(data) <= 7, "Charts require 2 to 7 categories.")
    for pair in data:
        require(isinstance(pair, list) and len(pair) == 2 and number(pair[1]) and abs(pair[1]) <= 1e12,
                'Use ["label", number] pairs with an absolute value of at most 10^12.')
        label = string(pair[0], "Category")
        require(len(label) <= 16 and not label.startswith("=") and "\n" not in label,
                "Labels must fit on one line, contain at most 16 characters, and cannot start with =.")
    labels, values = zip(*data)
    require(len(set(labels)) == len(labels), "Category labels must be unique.")
    require(any(values), "All values are zero. Use a statement or rows instead.")
    unit = string(s["unit"], "unit")
    require(not unit.startswith("="), "The series name cannot start with =.")
    focus = s.get("focus")
    require(focus is None or focus in labels, "focus must match a category label.")
    p.text(s["title"], (41, 45, 316, 213), 62, "display", minimum=32, anchor="bottom", name="Title")
    p.text(s["body"], (43, 290, 302, 160), 20, minimum=16, anchor="top")
    p.text(unit, (391, 46, 520, 38), 16, "bold")
    series = CategoryChartData()
    series.categories = labels
    series.add_series(unit, values)
    shape = p.slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, *box((376, 101, 545, 350)), series)
    shape.name = unit
    graphic = shape.chart
    graphic.has_legend = False
    graphic.has_title = False
    for axis in (graphic.value_axis, graphic.category_axis):
        axis.has_major_gridlines = False
        axis.major_tick_mark = axis.minor_tick_mark = XL_TICK_MARK.NONE
        set_font(axis.tick_labels.font, "body", 15 if len(data) <= 5 else 13, p.fg)
    if min(values) >= 0:
        graphic.value_axis.minimum_scale = 0
    graphic.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    graphic.value_axis.visible = False
    plot = graphic.plots[0]
    plot.gap_width = 46
    plot.has_data_labels = True
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    set_font(plot.data_labels.font, "bold", 16, p.fg)
    highlight = next(mix(p.accent, p.fg, i / 10) for i in range(11)
                     if contrast(mix(p.accent, p.fg, i / 10), p.bg) >= 3)
    for key, point in zip(labels, plot.series[0].points):
        fill = highlight if focus is None or key == focus else mix(p.fg, p.bg, .4)
        p.solid(point.format.fill, fill)


def canvas(p, s):
    items = s["items"]
    require(isinstance(items, list) and items, "A canvas needs at least one item.")
    for i, item in enumerate(items, 1):
        try:
            require(isinstance(item, dict), "Each canvas item must be a JSON object.")
            kind = item.get("type")
            if kind == "text":
                fields(item, "type box text size", "font color align on")
                p.text(item["text"], item["box"], item["size"], item.get("font", "body"),
                       color=item.get("color"), align=item.get("align", "left"), background=item.get("on"))
            elif kind == "visual":
                fields(item, "type box visual")
                visual(p, item["visual"], item["box"])
            elif kind in ("path", "ellipse", "rect"):
                key = "points" if kind == "path" else "box"
                fields(item, f"type {key}", "fill stroke width")
                fill, stroke, width = item.get("fill"), item.get("stroke"), item.get("width", 1)
                require(fill or stroke, "Specify a fill or stroke.")
                if kind == "path":
                    p.path(item[key], fill, stroke, width)
                else:
                    p.shape(kind, item[key], fill, stroke, width)
            else:
                raise ValueError(f"Unknown item type: {kind}.")
        except (ValueError, OSError) as exc:
            raise ValueError(f"Item {i}: {exc}") from exc


LAYOUTS = {
    "poster": (poster, "title body visual", "label"),
    "feature": (feature, "title body visual", ""),
    "panorama": (panorama, "title body visual", ""),
    "statement": (statement, "title", "body"),
    "rows": (rows, "title rows", "body"),
    "metric": (metric, "title body value unit source", ""),
    "chart": (chart, "title body unit data source", "focus"),
    "canvas": (canvas, "items", ""),
}


def render(p, spec):
    layout = spec["layout"]
    require(layout in LAYOUTS, f"Unknown layout: {layout}. Choose from: {', '.join(LAYOUTS)}.")
    draw, required, optional = LAYOUTS[layout]
    fields(spec, "layout " + required, "bg notes source " + optional)
    draw(p, spec)
    notes = []
    if "notes" in spec:
        notes.append(string(spec["notes"], "notes"))
    if "source" in spec:
        source = string(spec["source"], "source")
        notes.append(source)
        if layout in ("metric", "chart"):
            p.text(source, (43, 469, 871, 47), 13, minimum=12, name="Source")
    if notes:
        p.slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)
