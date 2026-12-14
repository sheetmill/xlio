"""The preset shape geometries: Ecma's file, shipped byte for byte, and its reading."""

from __future__ import annotations

import hashlib
import xml.etree.ElementTree as ET
from pathlib import Path

import xlio
from xlio.presets import PresetPath, PresetShape, shape, shape_names

DEFINITIONS = Path(xlio.__file__).with_name("data") / "presetShapeDefinitions.xml"


def test_the_definitions_are_ecmas_file_byte_for_byte():
    # The file as Ecma publishes it (NOTICE names the source and this digest).
    digest = hashlib.sha256(DEFINITIONS.read_bytes()).hexdigest()
    assert digest == "2f7c868d857c1e3c4b5a6068759fe0e07d77ad58377a6618d1b02ba3507b6939"
    notice = (Path(__file__).parents[1] / "NOTICE").read_text(encoding="utf-8")
    assert digest in notice


def test_186_presets_from_187_entries():
    root = ET.fromstring(DEFINITIONS.read_bytes())
    assert root.tag == "presetShapeDefinitons"  # as Ecma spells it
    entries = [e.tag for e in root]
    assert len(entries) == 187
    assert entries.count("upDownArrow") == 2
    first, second = (e for e in root if e.tag == "upDownArrow")
    assert ET.tostring(first) == ET.tostring(second)  # the same twice: the first is read
    names = shape_names()
    assert len(names) == len(set(names)) == 186
    assert {"rect", "roundRect", "ellipse", "line", "straightConnector1", "cloud"} <= set(names)
    assert shape("nothing") is None
    assert isinstance(shape("rect"), PresetShape)
    assert all(isinstance(p, PresetPath) for p in shape("rect").paths)


def test_a_preset_as_stored():
    rounded = shape("roundRect")
    assert rounded is not None
    assert rounded.adjustments == (("adj", "val 16667"),)
    assert rounded.guides[0] == ("a", "pin 0 adj 50000")
    assert rounded.connections[0] == ("3cd4", "hc", "t")
    assert rounded.text_rect == ("il", "il", "ir", "ib")
    (path,) = rounded.paths
    assert (path.width, path.height, path.fill, path.stroke) == (None, None, None, None)
    assert path.commands[0] == ("moveTo", ("l", "x1"))
    assert path.commands[1] == ("arcTo", ("x1", "x1", "cd2", "cd4"))  # wR, hR, stAng, swAng
    assert path.commands[-1] == ("close", ())


def test_paths_with_their_own_space_and_modes():
    cloud = shape("cloud")
    assert cloud is not None
    assert {(p.width, p.height) for p in cloud.paths} >= {(43200, 43200)}
    callout = shape("accentCallout1")
    assert callout is not None
    bar = callout.paths[1]
    # The accent bar draws after a close, as the file orders it.
    assert [c for c, _ in bar.commands] == ["moveTo", "close", "lnTo"]
    assert bar.fill == "none"
    assert bar.extrusion_ok is False
    line = shape("line")
    assert line is not None
    assert line.paths[0].commands == (("moveTo", ("l", "t")), ("lnTo", ("r", "b")))
    assert line.paths[0].fill is None  # not stated: the default


def test_every_preset_reads():
    counts = {"guides": 0, "paths": 0, "commands": 0}
    for name in shape_names():
        preset = shape(name)
        assert preset is not None
        assert preset.name == name
        assert preset.paths
        counts["guides"] += len(preset.guides)
        counts["paths"] += len(preset.paths)
        counts["commands"] += sum(len(p.commands) for p in preset.paths)
    assert counts["paths"] > 300
