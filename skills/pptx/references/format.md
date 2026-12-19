# JSON format for the `pptx` skill

Save the file as UTF-8 JSON without comments or trailing commas. This example is ready to build:

```json
{
  "title": "Testing the library signs",
  "style": "studio",
  "palette": {"ink": "153329", "paper": "FAF6E7", "accent": "FFBB41"},
  "slides": [
    {
      "layout": "statement",
      "bg": "ink",
      "title": "Can you find the reading room without asking?",
      "body": "Start at the entrance. Follow the signs you can see from where you stand.",
      "notes": "Invite a first-time visitor to try the route. Note the junctions where they pause."
    },
    {
      "layout": "rows",
      "title": "Mark where you hesitated.",
      "rows": [
        ["Direction", "Which turn made you stop?"],
        ["Distance", "Where could you first read the sign?"]
      ],
      "notes": "Compare the visitor’s notes with the locations of the signs."
    }
  ]
}
```

**Document:** `title`, `style` (`poster`, `essay`, `studio`), and `slides` are required. `author` and `palette` are optional. Override any of `ink` (dark), `paper` (light), and `accent` (emphasis) with six RGB hex digits without `#`. Keep `ink` legible against both `paper` and `accent`.

**Every slide:** set `layout`. Optional fields are `bg` (default `paper`), `notes` (speaker notes), and `source` (citation). Colors accept palette names or hex values. Use `\n` for a line break. Omit unused fields. The builder rejects unknown fields and empty text.

## Layouts

| `layout` | Other required fields | Use |
|---|---|---|
| `poster` | `title`, `body`, `visual` | Large title on the left, object on the right. Optional `label` for an event or series. |
| `feature` | `title`, `body`, `visual` | Visual on the left, title and explanation on the right. Photos fill the left half by default. |
| `panorama` | `title`, `body`, `visual` | Heading and introduction above a 960 × 352 pt image. |
| `statement` | `title` | Thesis, question, or decision. Optional `body` at bottom right. |
| `metric` | `title`, `body`, `value`, `unit`, `source` | `value` is a short **string**, such as `"2"`. `unit` explains what it counts. |
| `rows` | `title`, `rows` | 2–5 `["label", "description"]` pairs. Optional `body` on the left. |
| `chart` | `title`, `body`, `unit`, `data`, `source` | Native PowerPoint column chart. Optional `focus` must match the label of the highlighted column. |
| `canvas` | `items` | A custom composition. Add a `text` item for a title if needed. |

`source` goes in the notes. For `metric` and `chart`, it is required and also appears at the foot of the slide. Use a short document name, section, or date range. Put long URLs in `notes`. Label simulated figures clearly.

Example chart for a proposed sketching workshop:

```json
{
  "layout": "chart",
  "title": "Set aside 30 minutes.",
  "body": "Spend most of the workshop drawing. Save seven minutes to compare sketches.",
  "unit": "Time per activity (minutes)",
  "data": [["Setup", 3], ["Drawing", 18], ["Review", 7], ["Cleanup", 2]],
  "focus": "Drawing",
  "source": "Sample schedule: 3 + 18 + 7 + 2 = 30 minutes."
}
```

Charts accept one series of 2–7 `[label, number]` pairs. Use unique labels of at most 16 characters and JSON numbers without symbols or thousands separators. The maximum absolute value is 10¹². For percentages, specify the unit, such as `"Share of spending (%)"`, and use `25` for 25%. If every value is zero, use `statement` or `rows`.

## Images and illustrations

`visual` can be a local image object:

```json
{"file": "assets/reading-room.jpg", "alt": "Directional sign at the hallway junction", "fit": "contain"}
```

Use a PNG or JPEG relative to the JSON folder. `file` and `alt` are required. `fit` accepts `cover` (center crop, the default) or `contain` (show the entire image, useful for screenshots). PowerPoint embeds the file. Include credit when the license requires it.

You can also supply a built-in illustration name. Use `"sea"` with `panorama` for a wide horizon or `"fold"` with `poster` or `feature` for an accordion fold. Move the illustration as a group or ungroup it to edit individual shapes in PowerPoint.

## Custom canvas

Coordinates use points from the upper-left corner. `box` is `[x, y, width, height]`. The slide measures 960 × 540 pt. Draw `items` in order from back to front.

| `type` | Required | Optional |
|---|---|---|
| `text` | `box`, `text`, `size` (integer, 12–370 pt) | `font`: `display` (style-specific), `body` (default), `bold`, `serif`, `italic`, or `condensed`. `color`, `align` (`left`, `center`, `right`), `on` (background color for the contrast check only). |
| `rect`, `ellipse` | `box` and at least one of `fill` or `stroke` | `width` sets the line weight, 0.1–32 pt, default 1. |
| `path` | `points` as `[x,y]` pairs and at least one of `fill` or `stroke` | `width`. An open line needs at least two points. A filled polygon closes automatically and needs at least three. |
| `visual` | `box`, `visual` | Same image format as above. Allow at least 160 × 160 pt for built-in illustrations. |

Example route diagram:

```json
{
  "layout": "canvas",
  "items": [
    {"type":"text", "box":[44,30,870,90], "font":"display", "size":44, "text":"Turn before the stairs."},
    {"type":"path", "points":[[95,419],[95,242],[790,242]], "stroke":"ink", "width":9},
    {"type":"ellipse", "box":[73,220,44,44], "fill":"accent", "stroke":"ink", "width":4},
    {"type":"text", "box":[45,438,280,50], "size":21, "text":"Entrance"},
    {"type":"text", "box":[620,162,280,56], "size":24, "font":"bold", "text":"Reading room"}
  ],
  "notes":"Practice diagram. The room locations are illustrative."
}
```

Canvas text uses fixed sizes. Allow about `1.25 × font size × line count` in height. The builder rejects overlapping text boxes, boxes outside the slide, and text contrast below 4.5:1 (3:1 from 18 pt). It checks the supplied `on` or `bg` color. Inspect actual image backgrounds and line breaks in the preview.
