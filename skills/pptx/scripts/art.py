"""Editable illustrations built from native PowerPoint outlines and fills."""

from math import cos, sin, tau

from drawing import box, mix, require


def square(coords):
    x, y, w, h = coords
    side = min(w, h)
    return x + (w - side) / 2, y + (h - side) / 2, side


def sea(p, coords):
    x, y, w, h = coords
    horizon = y + h * .42
    diameter = min(h * .52, w * .25)
    sun = x + .737 * w
    p.shape("ellipse", (sun - diameter / 2, horizon - .77 * diameter, diameter, diameter), p.accent)
    p.shape("rect", (x, horizon, w, .58 * h), p.ink)
    for i in range(8):
        length = (.82 - .069 * i) * diameter
        left = sun - length * .5 + sin(i * 5) * diameter * .055
        p.shape("rect", (left, horizon + h * (.014 + .023 * i), length, .009 * h), p.accent)
    for i in range(22):
        depth = i / 21
        points = []
        for j in range(141):
            t = j / 140
            wave = .056 * sin(2.1 * tau * t - 1.35 + depth * 3) + .024 * sin(19 * t + 1.3 * depth)
            height = .56 + depth * .46 + wave * (.5 + depth) - .08 * cos(t * 5 + .62)
            points.append((x + t * w, y + h * min(.998, max(.43, height))))
        if i % 7 == 0:
            p.path(points + [(x + w, y + h), (x, y + h)], p.ink)
        p.path(points, stroke=mix(p.ink, p.paper, .38 + .025 * i), width=.55 + depth * 1.35)


def fold(p, coords):
    x, y, side = square(coords)
    for i in range(6):
        a, b = i / 6, (i + 1) / 6
        top = .1 + .19 * (i % 2)
        bottom = .1 + .19 * ((i + 1) % 2)
        points = [(x + side * u, y + side * v)
                  for u, v in ((a, top), (b, bottom), (b, bottom + .61), (a, top + .61))]
        color = p.accent if i % 2 == 0 else mix(p.ink, p.accent, .45)
        p.path(points, color)
        for row in range(5):
            offset = (.16 + row * .045) * side
            p.path([(px, py + offset) for px, py in points[:2]], stroke=p.ink, width=.01 * side)


def visual(p, spec, coords):
    box(coords)
    if isinstance(spec, dict):
        p.image(spec, coords)
        return
    builtins = {"sea": sea, "fold": fold}
    require(isinstance(spec, str) and spec in builtins, "Unknown visual: " + str(spec)[:50])
    require(min(coords[2:]) >= 160, "Illustrations need at least 160 × 160 pt.")
    shapes = p.slide.shapes
    first = len(shapes)
    builtins[spec](p, coords)
    group = shapes.add_group_shape(list(shapes)[first:])
    group.name = "Illustration: " + spec
