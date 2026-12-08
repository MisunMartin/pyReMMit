# -*- coding: utf-8 -*-
"""Tests of the button scripts with a fake Revit (tests/fake_revit.py), CPython 3.

Run from the repository root:
    python -B -m unittest discover -s tests -v

BUTTONS_ROOT=<folder> runs the same tests against another copy of the
extension (e.g. the original code before the fix).
"""
import contextlib
import glob
import io
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fake_revit as fr  # noqa: E402

ROOT = os.environ.get("BUTTONS_ROOT") or os.path.dirname(HERE)
TAB = glob.glob(os.path.join(ROOT, "*.tab"))[0]
LIB = os.path.join(ROOT, "lib")
BIP = fr.BuiltInParameter


def button(*parts):
    return os.path.join(TAB, *(parts + ("script.py",)))


FLOORS = button("Change Level.panel", "ChangeLevel.stack", "Floors Level.pushbutton")
CEILINGS = button("Change Level.panel", "ChangeLevel.stack", "Ceilings Level.pushbutton")
ROOFS = button("Change Level.panel", "ChangeLevel.stack", "Roofs Level.pushbutton")
STAIRS = button("Change Level.panel", "ChangeLevel2.stack", "Stairs Level.pushbutton")
WALLS = button("Change Level.panel", "ChangeLevel2.stack", "Walls Level.pushbutton")
ASSIGN_STOREY = button("IFC.panel", "Assign Storey.pushbutton")
STAIR_RUNS = button("IFC.panel", "Level Stair Runs & Landings.pushbutton")
SHARED_PARAMS = button("IFC.panel", "IFC Shared Parameters.pushbutton")


def run(world, path):
    if not os.path.isfile(path):
        raise unittest.SkipTest("button is not in this repository: " + os.path.relpath(path, ROOT))
    return world.run(path, LIB)


def alert_text(world):
    return "\n".join(msg for _title, msg in world.forms.alerts)


def linked_ids(world):
    """IDs in clickable links of the output window."""
    return [eid for ids, _text in world.links for eid in ids]


FILL_ONLY = 1  # answer = index of the option: overwrite all, fill only, cancel
CANCEL = 2


# ---------------------------------------------------------------------------
# Change Level (PY-02, PY-05, PY-04)
# ---------------------------------------------------------------------------

class LevelButton(object):
    def __init__(self, name, path, cls, category, level_bip, offset_bip, top=None, top_option=None):
        self.name = name
        self.path = path
        self.cls = cls
        self.category = category
        self.level_bip = getattr(BIP, level_bip)
        self.offset_bip = getattr(BIP, offset_bip)
        self.top = (getattr(BIP, top[0]), getattr(BIP, top[1])) if top else None
        self.top_option = top_option  # (do not change, change)


LEVEL_BUTTONS = [
    LevelButton("floors", FLOORS, fr.Floor, "Floors", "LEVEL_PARAM", "FLOOR_HEIGHTABOVELEVEL_PARAM"),
    LevelButton("ceilings", CEILINGS, fr.Ceiling, "Ceilings", "LEVEL_PARAM", "CEILING_HEIGHTABOVELEVEL_PARAM"),
    LevelButton("roofs", ROOFS, fr.RoofBase, "Roofs", "ROOF_BASE_LEVEL_PARAM", "ROOF_LEVEL_OFFSET_PARAM"),
    LevelButton("walls", WALLS, fr.Wall, "Walls", "WALL_BASE_CONSTRAINT", "WALL_BASE_OFFSET",
                top=("WALL_HEIGHT_TYPE", "WALL_TOP_OFFSET"),
                top_option=("Do not change top constraint", "Change top constraint")),
    LevelButton("stairs", STAIRS, fr.Stairs, "Stairs", "STAIRS_BASE_LEVEL_PARAM", "STAIRS_BASE_OFFSET",
                top=("STAIRS_TOP_LEVEL_PARAM", "STAIRS_TOP_OFFSET"),
                top_option=("Do not change Top Level", "Change Top Level")),
]


def abs_elevation(world, element, level_bip, offset_bip):
    level = world.doc.GetElement(element.get_Parameter(level_bip).AsElementId())
    return level.ProjectElevation + element.get_Parameter(offset_bip).AsDouble()


def make_level_element(world, cfg, level, offset, top_level=None, top_offset=0.0, geometry="params"):
    doc = world.doc
    element = cfg.cls(doc, cfg.name, category=world.categories[cfg.category])
    element.add_param(fr.Parameter(doc, str(cfg.level_bip), level.Id), cfg.level_bip)
    element.add_param(fr.Parameter(doc, str(cfg.offset_bip), offset), cfg.offset_bip)
    element.level_bip = cfg.level_bip
    if cfg.top:
        element.add_param(fr.Parameter(doc, str(cfg.top[0]), top_level.Id if top_level else None), cfg.top[0])
        element.add_param(fr.Parameter(doc, str(cfg.top[1]), top_offset), cfg.top[1])

    def bbox(el):
        if geometry == "level_only":  # geometry follows the level but not the offset
            base_level = doc.GetElement(el.get_Parameter(cfg.level_bip).AsElementId())
            z = base_level.ProjectElevation
        else:
            z = abs_elevation(world, el, cfg.level_bip, cfg.offset_bip)
        return fr.BoundingBoxXYZ(z, z + 0.5)
    element.bbox_fn = bbox
    return element


def level_world(cfg):
    world = fr.World()
    world.category(cfg.category)
    # 1NP: Elevation Base = Survey Point (Elevation 150.0 = height above sea level), ProjectElevation 0.0
    # 2NP: Elevation Base = Project Base Point, 3.0 above the project origin
    l1 = world.level("1NP", elevation=150.0, project_elevation=0.0)
    l2 = world.level("2NP", elevation=3.0, project_elevation=3.0)
    return world, l1, l2


def choose(world, cfg, level_name, change_top=None):
    world.forms.choices = [level_name]
    if cfg.top_option:
        world.forms.choices.append(cfg.top_option[1] if change_top else cfg.top_option[0])
        if change_top:
            world.forms.choices.append(change_top)


class ChangeLevelTests(unittest.TestCase):

    def each(self, check, with_top=False):
        """Run check(cfg) for every Change Level button (sub-test per button)."""
        ran = 0
        for cfg in LEVEL_BUTTONS:
            if not os.path.isfile(cfg.path) or (with_top and not cfg.top):
                continue
            ran += 1
            with self.subTest(button=cfg.name):
                check(cfg)
        if not ran:
            raise unittest.SkipTest("no Change Level buttons")

    def test_py02_offset_uses_project_elevation(self):
        """Level with Elevation Base = Survey Point: the element must not move by the
        difference of the origins (150 m in the test)."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2, top_offset=0.2)
            world.select(element)
            choose(world, cfg, "2NP")
            run(world, cfg.path)
            self.assertEqual(element.get_Parameter(cfg.level_bip).AsElementId(), l2.Id)
            self.assertAlmostEqual(element.get_Parameter(cfg.offset_bip).AsDouble(), -2.5)
            self.assertAlmostEqual(abs_elevation(world, element, cfg.level_bip, cfg.offset_bip), 0.5)
        self.each(check)

    def test_py02_levels_sorted_by_project_elevation(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.0, top_level=l2)
            world.select(element)
            choose(world, cfg, "2NP")
            run(world, cfg.path)
            self.assertEqual(world.forms.asked[0][0], ["2NP", "1NP"])
        self.each(check)

    def test_py05_failed_offset_rolls_back_element(self):
        """Revit refuses the offset: the element keeps level and offset (no move) and is reported."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            element.get_Parameter(cfg.offset_bip).accept = False
            world.select(element)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(element.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertAlmostEqual(element.get_Parameter(cfg.offset_bip).AsDouble(), 0.5)
            self.assertIn(str(element.Id.Value), out)
            self.assertIn("could NOT be changed", alert_text(world))
        self.each(check)

    def test_py05_element_that_would_move_is_rolled_back(self):
        """Geometry does not follow the offset (e.g. attached base): the change is rolled back."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2, geometry="level_only")
            world.select(element)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(element.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertIn("would move", out)
            self.assertIn(str(element.Id.Value), out)
        self.each(check)

    def test_py05_one_subtransaction_per_element(self):
        """Top offset refused: the base change of the same element is rolled back too."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            l3 = world.level("3NP", elevation=6.0, project_elevation=6.0)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2, top_offset=0.2)
            element.get_Parameter(cfg.top[1]).accept = False
            world.select(element)
            choose(world, cfg, "2NP", change_top=l3.Name)
            out = run(world, cfg.path)
            self.assertEqual(element.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertAlmostEqual(element.get_Parameter(cfg.offset_bip).AsDouble(), 0.5)
            self.assertEqual(element.get_Parameter(cfg.top[0]).AsElementId(), l2.Id)
            self.assertAlmostEqual(element.get_Parameter(cfg.top[1]).AsDouble(), 0.2)
            self.assertIn("element rolled back", out)
            self.assertIn(str(element.Id.Value), out)
        self.each(check, with_top=True)

    def test_py04_commit_rolled_back_reports_nothing_changed(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.select(element)
            world.fail_next_commit(ids=[element.Id.Value])
            choose(world, cfg, "2NP")
            run(world, cfg.path)
            text = alert_text(world)
            self.assertIn("NOTHING WAS CHANGED", text)
            self.assertNotIn("changed to", text)
            self.assertEqual(element.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
        self.each(check)

    def test_py04_borrowed_and_grouped_elements_listed_with_reason(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            free = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            borrowed = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            grouped = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            grouped.GroupId = fr.ElementId(777)
            world.borrow(borrowed, "user2")
            world.select(free, borrowed, grouped)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(free.get_Parameter(cfg.level_bip).AsElementId(), l2.Id)
            self.assertEqual(borrowed.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertEqual(grouped.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertRegex(out, r"borrowed by another user \(user2\).*{}".format(borrowed.Id.Value))
            self.assertRegex(out, r"member of group ID 777.*{}".format(grouped.Id.Value))
        self.each(check)

    def test_top_constraint_keeps_absolute_elevation(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            l3 = world.level("3NP", elevation=6.0, project_elevation=6.0)
            element = make_level_element(world, cfg, l1, 0.0, top_level=l1, top_offset=2.8)
            world.select(element)
            choose(world, cfg, "1NP", change_top="3NP")
            run(world, cfg.path)
            self.assertEqual(element.get_Parameter(cfg.top[0]).AsElementId(), l3.Id)
            self.assertAlmostEqual(abs_elevation(world, element, cfg.top[0], cfg.top[1]), 2.8)
        self.each(check, with_top=True)

    def test_unconnected_top_is_not_reported_as_set(self):
        """PY-13: walls without top level were reported as 'set to Unconnected'."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.0, top_level=None)
            world.select(element)
            choose(world, cfg, "2NP", change_top="2NP")
            run(world, cfg.path)
            text = alert_text(world)
            self.assertNotIn("were set to", text)
            self.assertIn("have no", text)
        self.each(check, with_top=True)

    def test_p9_3_second_attempt_without_refused_element(self):
        """Revit refuses one element at commit (e.g. borrowed after the last reload):
        the other element is saved in a second attempt, the refused one is listed."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            free = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            refused = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.refuse_on_commit(refused)
            world.select(free, refused)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(free.get_Parameter(cfg.level_bip).AsElementId(), l2.Id)
            self.assertEqual(refused.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertAlmostEqual(refused.get_Parameter(cfg.offset_bip).AsDouble(), 0.5)
            self.assertRegex(out, r"refused by Revit at commit[^\n]*IDs {}".format(refused.Id.Value))
            self.assertIn("SECOND ATTEMPT", alert_text(world))
            self.assertEqual(len(world.doc.committed), 1)
        self.each(check)

    def test_p9_3_dependent_element_listed(self):
        """The Revit error names also an element that the button does not edit."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            first = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            second = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.refuse_on_commit(first, "Hosted element is owned by colleague", report_ids=[first.Id.Value, 999999])
            world.select(first, second)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(second.get_Parameter(cfg.level_bip).AsElementId(), l2.Id)
            self.assertEqual(first.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertRegex(out, r"dependent elements[^\n]*\n[^\n]*Hosted element is owned by colleague[^\n]*"
                                  r"IDs 999999")
        self.each(check)

    def test_p9_3_failed_second_attempt_changes_nothing(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            first = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            second = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.refuse_on_commit(first)
            world.refuse_on_commit(second, "Hosted element is owned by colleague", report_ids=[888888])
            world.select(first, second)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(first.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertEqual(second.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            self.assertEqual(world.doc.committed, [])
            self.assertIn("NOTHING WAS CHANGED", alert_text(world))
            self.assertIn("not even in the second attempt", out)
            self.assertIn("IDs 888888", out)
        self.each(check)

    def test_p9_3_dialog_at_most_5_lines(self):
        """150 Revit errors: the dialog stays short, the errors are in the output window."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.select(element)
            world.doc.commit_failures.append(
                [(fr.FailureSeverity.Error, "error {}".format(i), [900000 + i]) for i in range(150)])
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            dialog = world.forms.alerts[-1][1]
            self.assertLessEqual(len(dialog.splitlines()), 5)
            self.assertIn("NOTHING WAS CHANGED", dialog)
            self.assertIn("IDs 900149", out)
        self.each(check)

    def test_p9_9_ignored_elements_listed_with_clickable_ids(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            element = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            other = fr.Grid(world.doc, "grid")
            world.select(element, other)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertRegex(out, r"not {} \(1\): IDs {}".format(cfg.name, other.Id.Value))
            self.assertIn(other.Id.Value, linked_ids(world))
            self.assertIn(element.Id.Value, linked_ids(world))
        self.each(check)

    def test_k2_2_dependent_element_leaves_out_its_owner(self):
        """5 selected elements, the Revit error names only a dependent element of one of
        them (e.g. a stair run borrowed by a colleague): the second attempt changes the
        other 4, the owner is listed with the dependent element."""
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            elements = [make_level_element(world, cfg, l1, 0.5, top_level=l2) for _ in range(5)]
            child = fr.Element(world.doc, "dependent", category=world.category("StairsRuns"))
            if cfg.name == "stairs":
                elements[0].runs = [child.Id]
            else:
                world.add_dependent(elements[0], child)
            world.refuse_on_commit(elements[0], "Can't edit the element, it is owned by colleague",
                                   report_ids=[child.Id.Value])
            world.select(*elements)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            changed = [e for e in elements if e.get_Parameter(cfg.level_bip).AsElementId() == l2.Id]
            self.assertEqual(changed, elements[1:])
            self.assertIn("SECOND ATTEMPT", alert_text(world))
            self.assertRegex(out, r"its dependent element IDs {}[^\n]*IDs {}".format(
                child.Id.Value, elements[0].Id.Value))
            self.assertRegex(out, r"belongs to edited elements IDs {} \(left out\)[^\n]*IDs {}".format(
                elements[0].Id.Value, child.Id.Value))
        self.each(check)

    def test_k2_2_no_second_attempt_is_said_when_owner_unknown(self):
        def check(cfg):
            world, l1, l2 = level_world(cfg)
            first = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            second = make_level_element(world, cfg, l1, 0.5, top_level=l2)
            world.refuse_on_commit(first, "Hosted element is owned by colleague", report_ids=[999999])
            world.select(first, second)
            choose(world, cfg, "2NP")
            out = run(world, cfg.path)
            self.assertEqual(second.get_Parameter(cfg.level_bip).AsElementId(), l1.Id)
            dialog = world.forms.alerts[-1][1]
            self.assertLessEqual(len(dialog.splitlines()), 5)
            self.assertIn("NO SECOND ATTEMPT", dialog)
            # K4-6: the advice fits a reported element that is joined or attached to the selection
            self.assertIn("joined or attached to the selection - Reload Latest, ask the colleague to relinquish "
                          "them or deselect joined elements.", dialog)
            self.assertRegex(out, r"does not belong to any edited element \(1\): IDs 999999")
        self.each(check)


# ---------------------------------------------------------------------------
# Assign Storey and Level Stair Runs (PY-07, PY-04)
# ---------------------------------------------------------------------------

def storey_wall(world, category, level, value):
    wall = fr.Wall(world.doc, "wall", category=category)
    wall._level_id = level.Id
    wall.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", value))
    return wall


def storey_world():
    world = fr.World()
    walls = world.category("Walls")
    level = world.level("1NP", 0.0)
    manual = fr.Wall(world.doc, "manual", category=walls)
    manual._level_id = level.Id
    manual.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", "IFCSITE"))
    empty = fr.Wall(world.doc, "empty", category=walls)
    empty._level_id = level.Id
    empty.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", None))
    no_level = fr.Wall(world.doc, "no level", category=walls)
    no_level.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", None))
    a_type = fr.ElementType(world.doc, "type", category=walls)
    world.select(manual, empty, no_level, a_type)
    return world, manual, empty, no_level, a_type


class AssignStoreyTests(unittest.TestCase):

    def test_py07_overwrite_needs_confirmation(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.forms.answers = [False]
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "IFCSITE")
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertIn("IFCSITE", alert_text(world))
        self.assertIn("CANCELLED", out)

    def test_py07_overwritten_and_skipped_values_listed(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.forms.answers = [True]
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertEqual(empty.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertRegex(out, r"'IFCSITE' -> '1NP': IDs {}".format(manual.Id.Value))
        self.assertRegex(out, r"no level found.*{}".format(no_level.Id.Value))
        self.assertRegex(out, r"element type.*{}".format(a_type.Id.Value))

    def test_py04_failed_commit_is_not_reported_as_success(self):
        """Revit error names only an element that the button does not write: no second attempt."""
        world, manual, empty, no_level, a_type = storey_world()
        world.fail_next_commit(ids=[999999])
        out = run(world, ASSIGN_STOREY)
        self.assertIn("NOTHING WAS CHANGED", out)
        self.assertNotIn("Successfully", out)
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertRegex(out, r"dependent elements[^\n]*\n[^\n]*IDs 999999")

    def test_py04_borrowed_element_listed(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.borrow(empty, "user3")
        out = run(world, ASSIGN_STOREY)
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertRegex(out, r"borrowed by another user \(user3\).*{}".format(empty.Id.Value))

    def test_p9_1_rare_manual_value_first_in_question(self):
        """13 renamed types (2 elements each) and 1 manual value: the manual value is
        not hidden under '... and N more', the question counts the different old values."""
        world = fr.World()
        walls = world.category("Walls")
        level = world.level("1NP", 0.0)
        elements = [storey_wall(world, walls, level, "TYPE_{}".format(i // 2)) for i in range(26)]
        manual = storey_wall(world, walls, level, "IFCSITE")
        world.select(*(elements + [manual]))
        world.forms.answers = [False]
        out = run(world, ASSIGN_STOREY)
        text = alert_text(world)
        self.assertIn("IfcSpatialContainer: 'IFCSITE' -> '1NP' (1x)", text)
        self.assertIn("27 existing values will be OVERWRITTEN (14 different old values)", text)
        self.assertLess(out.index("'IFCSITE'"), out.index("'TYPE_0'"))  # full list before the question
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "IFCSITE")

    def test_p9_2_fill_only_keeps_existing_values(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.forms.answers = [FILL_ONLY]
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(len(world.forms.options[0]), 3)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "IFCSITE")
        self.assertEqual(empty.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertRegex(out, r"Check:\n\s+existing value kept: 'IFCSITE'[^\n]*IDs {}".format(manual.Id.Value))

    def test_p9_2_cancel_option_changes_nothing(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.forms.answers = [CANCEL]
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "IFCSITE")
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertIn("CANCELLED", out)

    def test_p9_3_second_attempt_writes_the_others(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.refuse_on_commit(empty)
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertIn("SECOND ATTEMPT", out)
        self.assertRegex(out, r"NOT written:\n\s+refused by Revit at commit[^\n]*IDs {}".format(empty.Id.Value))

    def test_k2_2_hosted_element_leaves_out_its_host(self):
        """The error names a door in a written wall (the button does not write the door)."""
        world, manual, empty, no_level, a_type = storey_world()
        door = fr.Element(world.doc, "door", category=world.category("Doors"))
        world.add_dependent(empty, door)
        world.refuse_on_commit(empty, "Can't edit the element, it is owned by colleague", report_ids=[door.Id.Value])
        out = run(world, ASSIGN_STOREY)
        self.assertEqual(manual.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())
        self.assertIn("SECOND ATTEMPT", out)
        self.assertRegex(out, r"NOT written:\n\s+refused by Revit at commit - its dependent element IDs {}[^\n]*"
                              r"IDs {}".format(door.Id.Value, empty.Id.Value))

    def test_k2_2_no_second_attempt_is_said(self):
        world, manual, empty, no_level, a_type = storey_world()
        world.fail_next_commit(ids=[999999])
        out = run(world, ASSIGN_STOREY)
        self.assertIn("NOTHING WAS CHANGED", out)
        self.assertIn("NO SECOND ATTEMPT", out)
        self.assertIsNone(empty.LookupParameter("IfcSpatialContainer").AsString())

    def count_dependent_calls(self, world):
        """Run Assign Storey and count GetDependentElements calls."""
        calls = []
        original = fr.Element.GetDependentElements

        def counting(element, element_filter):
            calls.append(element.Id.Value)
            return original(element, element_filter)
        fr.Element.GetDependentElements = counting
        try:
            out = run(world, ASSIGN_STOREY)
        finally:
            fr.Element.GetDependentElements = original
        return out, calls

    def many_walls(self, world, count):
        walls = world.categories["Walls"]
        level = [e for e in world.doc.all_elements() if isinstance(e, fr.Level)][0]
        return [storey_wall(world, walls, level, None) for _ in range(count)]

    def test_k3_4_lookup_starts_from_the_reported_element(self):
        """300 written walls, the error names a door hosted in one of them: the owner is
        found from the door (Host), not by asking every wall for its dependent elements."""
        world, manual, empty, no_level, a_type = storey_world()
        walls = self.many_walls(world, 300)
        door = fr.Element(world.doc, "door", category=world.category("Doors"))
        door.Host = walls[0]
        world.refuse_on_commit(walls[0], "Door is owned by colleague", report_ids=[door.Id.Value])
        world.select(*walls)
        out, calls = self.count_dependent_calls(world)
        self.assertEqual(calls, [door.Id.Value])
        self.assertIsNone(walls[0].LookupParameter("IfcSpatialContainer").AsString())
        self.assertEqual(walls[1].LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertRegex(out, r"its dependent element IDs {}[^\n]*IDs {}".format(door.Id.Value, walls[0].Id.Value))

    def test_k3_4_long_lookup_prints_its_progress(self):
        """The reported element is found only among the dependent elements of the written
        walls (no Host, type or stair): with many walls the output says what is going on."""
        world, manual, empty, no_level, a_type = storey_world()
        walls = self.many_walls(world, 600)
        child = fr.Element(world.doc, "dependent", category=world.category("GenericModel"))
        world.add_dependent(walls[5], child)
        world.refuse_on_commit(walls[5], "Element is owned by colleague", report_ids=[child.Id.Value])
        world.select(*walls)
        out = run(world, ASSIGN_STOREY)
        self.assertRegex(out, r"Looking up the dependent elements of 600 edited elements \(Revit error IDs {}\)".format(
            child.Id.Value))
        self.assertIn("600 of 600 edited elements checked", out)
        self.assertIsNone(walls[5].LookupParameter("IfcSpatialContainer").AsString())
        self.assertEqual(walls[6].LookupParameter("IfcSpatialContainer").AsString(), "1NP")

    def test_k4_3_non_model_element_is_not_searched_for(self):
        """The error names an element without a model category (e.g. Project Information):
        it is not searched for among the dependent elements of 600 written walls."""
        world, manual, empty, no_level, a_type = storey_world()
        walls = self.many_walls(world, 600)
        info = fr.Element(world.doc, "Project Information")  # no category
        world.refuse_on_commit(walls[5], "Project Information is owned by colleague", report_ids=[info.Id.Value])
        world.select(*walls)
        out, calls = self.count_dependent_calls(world)
        self.assertEqual(calls, [info.Id.Value])
        self.assertNotIn("Looking up the dependent elements", out)
        self.assertIn("NO SECOND ATTEMPT", out)
        self.assertRegex(out, r"does not belong to any edited element \(1\): IDs {}".format(info.Id.Value))
        self.assertIsNone(walls[6].LookupParameter("IfcSpatialContainer").AsString())


def stairs_world():
    world = fr.World()
    stairs_cat = world.category("Stairs")
    runs_cat = world.category("StairsRuns")
    level = world.level("1NP", 0.0)
    stair = fr.Stairs(world.doc, "stair", category=stairs_cat)
    stair.add_param(fr.Parameter(world.doc, "Base Level", level.Id), BIP.STAIRS_BASE_LEVEL_PARAM)
    run_old = fr.Element(world.doc, "run", category=runs_cat)
    run_old.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", "OLD"))
    landing = fr.Element(world.doc, "landing", category=runs_cat)  # no parameter
    stair.runs = [run_old.Id]
    stair.landings = [landing.Id]
    lonely = fr.Stairs(world.doc, "no base", category=stairs_cat)
    return world, run_old, landing, lonely


class StairRunsTests(unittest.TestCase):

    def test_py07_skipped_components_and_overwrites_listed(self):
        world, run_old, landing, lonely = stairs_world()
        world.forms.answers = [True]
        out = run(world, STAIR_RUNS)
        self.assertEqual(run_old.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertIn("OLD", alert_text(world))
        self.assertRegex(out, r"'OLD' -> '1NP': IDs {}".format(run_old.Id.Value))
        self.assertRegex(out, r"no IfcSpatialContainer parameter.*{}".format(landing.Id.Value))
        self.assertRegex(out, r"no Base Level.*{}".format(lonely.Id.Value))

    def test_py07_declined_overwrite_changes_nothing(self):
        world, run_old, landing, lonely = stairs_world()
        world.forms.answers = [False]
        run(world, STAIR_RUNS)
        self.assertEqual(run_old.LookupParameter("IfcSpatialContainer").AsString(), "OLD")

    def test_py04_failed_commit(self):
        world, run_old, landing, lonely = stairs_world()
        world.fail_next_commit()
        out = run(world, STAIR_RUNS)
        self.assertIn("NOTHING WAS CHANGED", out)
        self.assertNotIn("Successfully", out)
        self.assertEqual(run_old.LookupParameter("IfcSpatialContainer").AsString(), "OLD")

    def test_k3_3_error_names_the_parent_stair(self):
        """The error names the stair of a written run (the button writes only runs):
        the run is left out, the run of another stair is written."""
        world, run_old, landing, lonely = stairs_world()
        stair = [e for e in world.doc.all_elements() if isinstance(e, fr.Stairs) and e.runs][0]
        stair2 = fr.Stairs(world.doc, "stair2", category=world.categories["Stairs"])
        stair2.add_param(fr.Parameter(world.doc, "Base Level", stair.get_Parameter(BIP.STAIRS_BASE_LEVEL_PARAM)
                                      .AsElementId()), BIP.STAIRS_BASE_LEVEL_PARAM)
        run2 = fr.Element(world.doc, "run2", category=world.categories["StairsRuns"])
        run2.add_param(fr.Parameter(world.doc, "IfcSpatialContainer", None))
        stair2.runs = [run2.Id]
        world.refuse_on_commit(run_old, "Stair is owned by colleague", report_ids=[stair.Id.Value])
        world.forms.answers = [True]
        out = run(world, STAIR_RUNS)
        self.assertEqual(run2.LookupParameter("IfcSpatialContainer").AsString(), "1NP")
        self.assertEqual(run_old.LookupParameter("IfcSpatialContainer").AsString(), "OLD")
        self.assertIn("SECOND ATTEMPT", out)
        self.assertRegex(out, r"it belongs to element IDs {}[^\n]*IDs {}".format(stair.Id.Value, run_old.Id.Value))
        self.assertRegex(out, r"edited elements IDs {} belong to it \(left out\)[^\n]*IDs {}".format(
            run_old.Id.Value, stair.Id.Value))

    def test_k3_3_whole_model_advice(self):
        """Level Stair Runs works on the whole model: no 'deselect' advice."""
        world, run_old, landing, lonely = stairs_world()
        world.refuse_on_commit(run_old, "Hosted element is owned by colleague", report_ids=[999999])
        world.forms.answers = [True]
        out = run(world, STAIR_RUNS)
        self.assertIn("NO SECOND ATTEMPT", out)
        self.assertIn("Reload Latest or ask the colleague to relinquish them, then run again", out)
        self.assertNotIn("deselect", out)


# ---------------------------------------------------------------------------
# IFC Shared Parameters (PY-01, PY-04)
# ---------------------------------------------------------------------------

def shared_world():
    world = fr.World()
    doc = world.doc
    walls = world.category("Walls")
    doors = world.category("Doors")
    world.category("Toposolid")
    rebar = world.category("Rebar")
    world.app.definition_names = ["IfcName", "IfcDescription", "IfcSpatialContainer",
                                  "IfcName[Type]", "IfcDescription[Type]", "IfcElementType[Type]",
                                  "IfcTag", "IfcObjectType", "IfcTag[Type]"]
    category_set = fr.CategorySet()
    for category in (walls, rebar):
        category_set.Insert(category)
    doc.ParameterBindings.bind_initial("IfcName", fr.InstanceBinding(category_set))
    wall = fr.Wall(doc, "wall", category=walls)
    wall.add_param(fr.Parameter(doc, "IfcName", "W"))
    bar = fr.Element(doc, "bar", category=rebar)
    bar.add_param(fr.Parameter(doc, "IfcName", "R"))
    world.task_dialog_result = fr.TaskDialogResult.CommandLink1  # instance parameters
    return world, wall, bar, doors


def bound_names(world, name):
    entry = world.doc.ParameterBindings._map.get(name)
    return sorted(c.Name for c in entry[1].Categories) if entry else []


class SharedParametersTests(unittest.TestCase):

    def test_py01_existing_categories_and_values_kept(self):
        world, wall, bar, doors = shared_world()
        out = run(world, SHARED_PARAMS)
        self.assertEqual(bound_names(world, "IfcName"), ["Doors", "Rebar", "Toposolid", "Walls"])
        self.assertEqual(bar.LookupParameter("IfcName").AsString(), "R")
        self.assertEqual(wall.LookupParameter("IfcName").AsString(), "W")
        self.assertNotIn(("Remove", "IfcName"), world.doc.ParameterBindings.calls)
        self.assertIn("added categories: Doors, Toposolid", out)
        self.assertEqual(bound_names(world, "IfcTag"), ["Doors", "Toposolid", "Walls"])

    def test_py01_failed_insert_is_reported(self):
        world, wall, bar, doors = shared_world()
        world.doc.ParameterBindings.insert_result = False
        out = run(world, SHARED_PARAMS)
        self.assertIn("FAILED 'IfcDescription'", out)
        self.assertEqual(bound_names(world, "IfcDescription"), [])

    def test_py01_other_binding_kind_not_changed(self):
        world, wall, bar, doors = shared_world()
        category_set = fr.CategorySet()
        category_set.Insert(world.categories["Walls"])
        world.doc.ParameterBindings.bind_initial("IfcSpatialContainer", fr.TypeBinding(category_set))
        out = run(world, SHARED_PARAMS)
        self.assertIn("NOT CHANGED 'IfcSpatialContainer'", out)
        self.assertIsInstance(world.doc.ParameterBindings.get_Item(fr.ExternalDefinition("IfcSpatialContainer")),
                              fr.TypeBinding)

    def test_py04_failed_commit(self):
        world, wall, bar, doors = shared_world()
        world.fail_next_commit()
        out = run(world, SHARED_PARAMS)
        self.assertIn("NOTHING WAS CHANGED", out)
        self.assertEqual(bound_names(world, "IfcName"), ["Rebar", "Walls"])
        self.assertEqual(world.app.SharedParametersFilename, "C:/original/shared.txt")

    def test_p9_6_existing_binding_found_by_guid(self):
        """get_Item(definition from the file) does not find the existing binding: it is
        found through the shared parameter GUID and extended (ReInsert), never inserted again
        (Insert of a bound parameter posts an error that rolls everything back)."""
        world, wall, bar, doors = shared_world()
        world.doc.ParameterBindings.match_external = False
        out = run(world, SHARED_PARAMS)
        self.assertNotIn("NOTHING WAS CHANGED", out)
        self.assertEqual(bound_names(world, "IfcName"), ["Doors", "Rebar", "Toposolid", "Walls"])
        self.assertEqual(bar.LookupParameter("IfcName").AsString(), "R")
        self.assertNotIn(("Insert", "IfcName"), world.doc.ParameterBindings.calls)
        self.assertIn(("ReInsert", "IfcName"), world.doc.ParameterBindings.calls)

    def test_p9_6_other_parameter_with_same_name_not_changed(self):
        world, wall, bar, doors = shared_world()
        category_set = fr.CategorySet()
        category_set.Insert(world.categories["Walls"])
        world.doc.ParameterBindings.bind_initial("IfcDescription", fr.InstanceBinding(category_set), guid=None)
        out = run(world, SHARED_PARAMS)
        self.assertNotIn("NOTHING WAS CHANGED", out)
        self.assertIn("NOT CHANGED 'IfcDescription': another parameter named 'IfcDescription'", out)
        self.assertEqual(bound_names(world, "IfcDescription"), ["Walls"])
        self.assertNotIn(("Insert", "IfcDescription"), world.doc.ParameterBindings.calls)

    def test_p9_3_error_dialog_at_most_5_lines(self):
        world, wall, bar, doors = shared_world()
        world.doc.commit_failures.append(
            [(fr.FailureSeverity.Error, "error {}".format(i), [900000 + i]) for i in range(40)])
        out = run(world, SHARED_PARAMS)
        self.assertLessEqual(len(world.task_dialogs[-1][1].splitlines()), 5)
        self.assertIn("IDs 900039", out)


# ---------------------------------------------------------------------------
# Library and fallback import
# ---------------------------------------------------------------------------

class LibraryTests(unittest.TestCase):

    def lib(self):
        modules = glob.glob(os.path.join(LIB, "*_safe_edit.py"))
        if not modules:
            self.fail("lib/*_safe_edit.py is missing")
        sys.path.insert(0, LIB)
        try:
            return __import__(os.path.splitext(os.path.basename(modules[0]))[0])
        finally:
            sys.path.remove(LIB)

    def test_plan_binding_never_removes(self):
        safe = self.lib()
        self.assertEqual(safe.plan_binding(None, "instance", [], [1, 2]), ("insert", [1, 2]))
        self.assertEqual(safe.plan_binding("instance", "instance", [1, 9], [1, 2]), ("reinsert", [2]))
        self.assertEqual(safe.plan_binding("instance", "instance", [1, 2, 9], [1, 2]), ("keep", []))
        self.assertEqual(safe.plan_binding("type", "instance", [1], [1, 2]), ("kind_conflict", []))

    def test_offset_for_level(self):
        safe = self.lib()
        self.assertAlmostEqual(safe.offset_for_level(0.0, 0.5, 3.0), -2.5)

    def test_tx_outcome(self):
        safe = self.lib()
        self.assertEqual(safe.tx_outcome(fr.TransactionStatus.Committed), "committed")
        self.assertEqual(safe.tx_outcome(fr.TransactionStatus.RolledBack), "failed")
        self.assertEqual(safe.tx_outcome(fr.TransactionStatus.Pending), "pending")
        self.assertEqual(safe.tx_outcome(None), "failed")

    def test_classify_change(self):
        safe = self.lib()
        self.assertEqual(safe.classify_change(None, "A"), "fill")
        self.assertEqual(safe.classify_change("A", "A"), "same")
        self.assertEqual(safe.classify_change("IFCSITE", "1NP"), "overwrite")

    def test_p9_9_ids_separated_by_semicolon(self):
        """Text that can be pasted into Revit Manage > Select by ID."""
        safe = self.lib()
        self.assertEqual(safe.ids_text([1001, 1002]), "1001; 1002")

    def test_p9_9_printer_links_ids_in_batches(self):
        safe = self.lib()
        world = fr.World()
        ids = list(range(1001, 1121))  # 120 IDs -> links of 50, 50 and 20 IDs
        line = safe.Printer(fr.Output(), fr).format("Walls (120): IDs " + safe.ids_text(ids))
        self.assertEqual([len(link_ids) for link_ids, _text in world.links], [50, 50, 20])
        self.assertEqual(world.links[0][1], safe.ids_text(ids[:50]))
        self.assertEqual(line, "Walls (120): IDs " + safe.ids_text(ids))  # fake link text = its title
        self.assertEqual(safe.Printer().format("IDs 1; 2"), "IDs 1; 2")  # no output window: plain text

    def test_k2_5_printer_links_only_first_1000_ids(self):
        safe = self.lib()
        world = fr.World()
        ids = list(range(100001, 101201))  # 1200 IDs
        line = safe.Printer(fr.Output(), fr).format("Walls (1200): IDs " + safe.ids_text(ids))
        self.assertEqual(len(linked_ids(world)), 1000)
        self.assertEqual(linked_ids(world), ids[:1000])
        self.assertIn(safe.ids_text(ids[1000:]), line)  # the rest as text, copyable to Select by ID
        self.assertIn("(first 1000 IDs clickable, 200 more as text)", line)

    def test_k3_3_related_edited_both_directions(self):
        """child: the reported door belongs to an edited wall (Host) or is found among the
        dependent elements of an edited wall; parent: the reported stair contains an edited
        run; an element that is not in the model is skipped."""
        safe = self.lib()
        world = fr.World()
        doc = world.doc
        wall = fr.Wall(doc, "wall")
        door = fr.Element(doc, "door")
        door.Host = wall
        wall2 = fr.Wall(doc, "wall2")
        opening = fr.Element(doc, "opening", category=world.category("GenericModel"))
        world.add_dependent(wall2, opening)
        stair = fr.Stairs(doc, "stair")
        run_ = fr.Element(doc, "run")
        stair.runs = [run_.Id]
        own = dict((e.Id.Value, e) for e in (wall, wall2, run_))
        found = safe.related_edited(fr, doc, own, [door.Id.Value, opening.Id.Value, stair.Id.Value, 999999])
        self.assertEqual(found, {door.Id.Value: [(wall.Id.Value, "child")],
                                 opening.Id.Value: [(wall2.Id.Value, "child")],
                                 stair.Id.Value: [(run_.Id.Value, "parent")]})

    def test_k4_3_k4_4_related_edited_type_and_non_model(self):
        """K4-4: the edited type explains the error - the edited host of the reported door
        and the edited doors in the reported wall are only 'kept'; K4-3: an element without
        a model category is not searched for among the dependent elements."""
        safe = self.lib()
        world = fr.World()
        doc = world.doc
        walls = world.category("Walls")
        doors = world.category("Doors")
        wall_type = fr.ElementType(doc, "wall type", category=walls)
        door_type = fr.ElementType(doc, "door type", category=doors)
        host = fr.Wall(doc, "host", category=walls, type_id=wall_type.Id)
        door = fr.Element(doc, "door", category=doors, type_id=door_type.Id)
        door.Host = host
        named_wall = fr.Wall(doc, "named wall", category=walls, type_id=wall_type.Id)
        hosted = fr.Element(doc, "hosted door", category=doors)
        world.add_dependent(named_wall, hosted)
        info = fr.Element(doc, "Project Information")  # no category
        world.add_dependent(host, info)  # would be found by a search - must not be searched for
        own = dict((e.Id.Value, e) for e in (wall_type, door_type, host, hosted))
        kept = {}
        found = safe.related_edited(fr, doc, own, [door.Id.Value, named_wall.Id.Value, info.Id.Value], kept=kept)
        self.assertEqual(found, {door.Id.Value: [(door_type.Id.Value, "child")],
                                 named_wall.Id.Value: [(wall_type.Id.Value, "child")]})
        self.assertEqual(kept, {door.Id.Value: [(host.Id.Value, "child")],
                                named_wall.Id.Value: [(hosted.Id.Value, "parent")]})

    def write_plans(self, safe, world, elements, answer=0, set_aside=None, show=None):
        """IfcName := 'NEW' on the elements (+ the set-aside plan) with execute_plans."""
        plan = safe.WritePlan("IfcName")
        for element in elements:
            param = element.LookupParameter("IfcName")
            plan.add(element, "", param.AsString() or "", "NEW")
        plans = [plan] + ([set_aside] if set_aside is not None else [])
        with contextlib.redirect_stdout(io.StringIO()) as printed:
            tx, cancelled = safe.execute_plans(fr, world.doc, plans, "Test", choose=lambda m, d, o: o[answer],
                                               show=show, set_aside=set_aside)
            if tx is not None:
                for line in safe.plans_report_lines(plans, tx, cancelled):
                    print(line)
        return plan, tx, printed.getvalue()

    def ifc_element(self, world, cls, name, category, value=None, **kwargs):
        element = cls(world.doc, name, category=world.categories.get(category) or world.category(category),
                      **kwargs)
        element.add_param(fr.Parameter(world.doc, "IfcName", value))
        return element

    def test_k5_1_named_level_or_non_model_element_keeps_its_dependent_elements(self):
        """Revit names an edited level (also with a model category) or another edited element
        that is not a model element: only that element is left out, not the edited elements
        that depend on it (all elements on a level)."""
        safe = self.lib()
        for kind in ("level", "annotation"):
            with self.subTest(kind=kind):
                world = fr.World()
                if kind == "level":
                    named = fr.Level(world.doc, "1NP", 0.0, 0.0)
                    named.Category = world.category("Levels")  # model category: only isinstance Level helps
                    named.add_param(fr.Parameter(world.doc, "IfcName", None))
                else:
                    named = self.ifc_element(world, fr.Element, "grid", "Grids")
                    named.Category.CategoryType = fr.CategoryType.Annotation
                walls = [self.ifc_element(world, fr.Wall, "w", "Walls") for _ in range(40)]
                for element in walls:
                    world.add_dependent(named, element)
                world.refuse_on_commit(named, "Owned by colleague")
                plan, tx, out = self.write_plans(safe, world, [named] + walls)
                self.assertTrue(tx.committed, out)
                self.assertEqual(sorted(tx.refused), [named.Id.Value])
                self.assertEqual([w.LookupParameter("IfcName").AsString() for w in walls], ["NEW"] * 40)

    def test_k4_1_named_edited_parent_leaves_out_its_edited_parts(self):
        """Revit names the edited stair also for the change of its edited run: the run is
        left out with the stair. A named edited type keeps its edited instances."""
        safe = self.lib()
        world = fr.World()
        stair = self.ifc_element(world, fr.Stairs, "stair", "Stairs")
        run_ = self.ifc_element(world, fr.Element, "run", "StairsRuns")
        stair.runs = [run_.Id]
        wall_type = self.ifc_element(world, fr.ElementType, "wall type", "Walls")
        instance = self.ifc_element(world, fr.Wall, "instance", "Walls", type_id=wall_type.Id)
        world.add_dependent(wall_type, instance)  # the dependent elements of a type are its instances
        other = self.ifc_element(world, fr.Wall, "other", "Walls")
        world.refuse_on_commit(stair, "Stair is owned by colleague")
        world.refuse_on_commit(run_, "Stair is owned by colleague", report_ids=[stair.Id.Value])
        world.refuse_on_commit(wall_type, "Type is owned by colleague")
        plan, tx, out = self.write_plans(safe, world, [stair, run_, wall_type, instance, other])
        self.assertTrue(tx.committed, out)
        self.assertEqual(other.LookupParameter("IfcName").AsString(), "NEW")
        self.assertEqual(instance.LookupParameter("IfcName").AsString(), "NEW")
        self.assertIsNone(run_.LookupParameter("IfcName").AsString())
        self.assertIsNone(stair.LookupParameter("IfcName").AsString())
        self.assertEqual(sorted(tx.refused), sorted([stair.Id.Value, run_.Id.Value, wall_type.Id.Value]))
        self.assertIn("refused by Revit at commit - it belongs to element IDs {}".format(stair.Id.Value),
                      tx.refused[run_.Id.Value])

    def test_k4_2_unrelated_element_sets_aside_in_the_same_attempt(self):
        """An edited wall is refused and the special element is refused naming an element
        related to nothing (Project Information): one second attempt without both."""
        safe = self.lib()
        world = fr.World()
        wall = self.ifc_element(world, fr.Wall, "wall", "Walls")
        other = self.ifc_element(world, fr.Wall, "other", "Walls")
        location = fr.Element(world.doc, "location")
        location.add_param(fr.Parameter(world.doc, "Site Location (GPS)", None))
        special = safe.WritePlan("Site Location (GPS)")
        special.add(location, "", "", "B")
        info = fr.Element(world.doc, "Project Information")
        world.refuse_on_commit(wall, "Wall is owned by colleague")
        world.refuse_on_commit(location, "Project Information is owned by colleague", report_ids=[info.Id.Value])
        plan, tx, out = self.write_plans(safe, world, [wall, other], set_aside=special)
        self.assertTrue(tx.committed, out)
        self.assertEqual(other.LookupParameter("IfcName").AsString(), "NEW")
        self.assertIsNone(location.LookupParameter("Site Location (GPS)").AsString())
        self.assertEqual(tx.set_aside, "Site Location (GPS)")
        self.assertIn("SECOND ATTEMPT: Revit refused the first attempt; the change was saved without the 1 edited "
                      "elements it reported or related to them and without Site Location (GPS), because an element "
                      "in the error is not related to any edited element", out)

    def test_k4_4_edited_type_explains_the_error(self):
        """Revit names a door that is not edited; its edited type explains it: only the type
        is left out, the edited host wall is written."""
        safe = self.lib()
        world = fr.World()
        door_type = self.ifc_element(world, fr.ElementType, "door type", "Doors")
        host = self.ifc_element(world, fr.Wall, "host", "Walls")
        door = fr.Element(world.doc, "door", category=world.categories["Doors"], type_id=door_type.Id)
        door.Host = host
        world.refuse_on_commit(door_type, "Door is owned by colleague", report_ids=[door.Id.Value])
        plan, tx, out = self.write_plans(safe, world, [door_type, host])
        self.assertTrue(tx.committed, out)
        self.assertEqual(host.LookupParameter("IfcName").AsString(), "NEW")
        self.assertIsNone(door_type.LookupParameter("IfcName").AsString())
        self.assertIsNone(tx.narrow)
        self.assertIn("related edited elements IDs {} kept - the edited type explains the error".format(
            host.Id.Value), out)

    def test_k4_4_kept_host_is_left_out_when_the_narrow_attempt_is_refused(self):
        """The door is named because of its edited host, not of its edited type: the second
        attempt without the type only is refused, so it is repeated without the host too -
        the narrower choice never leaves the whole change unsaved."""
        safe = self.lib()
        world = fr.World()
        door_type = self.ifc_element(world, fr.ElementType, "door type", "Doors")
        host = self.ifc_element(world, fr.Wall, "host", "Walls")
        other = self.ifc_element(world, fr.Wall, "other", "Walls")
        door = fr.Element(world.doc, "door", category=world.categories["Doors"], type_id=door_type.Id)
        door.Host = host
        world.refuse_on_commit(door_type, "Door is owned by colleague", report_ids=[door.Id.Value])
        world.refuse_on_commit(host, "Door is owned by colleague", report_ids=[door.Id.Value])
        plan, tx, out = self.write_plans(safe, world, [door_type, host, other])
        self.assertTrue(tx.committed, out)
        self.assertEqual(other.LookupParameter("IfcName").AsString(), "NEW")
        self.assertIsNone(host.LookupParameter("IfcName").AsString())
        self.assertEqual(tx.widened, [host.Id.Value])
        self.assertIn("Second attempt that kept the related edited elements IDs {} (the edited type explains the "
                      "error) - Revit refused it too, so they were left out as well:".format(host.Id.Value), out)
        self.assertIn("related edited elements IDs {} left out too - the second attempt that kept them was "
                      "refused as well".format(host.Id.Value), out)
        self.assertRegex(out, r"NOT written:\n\s+refused by Revit at commit - its dependent element IDs {}[^\n]*"
                              r"IDs [^\n]*{}".format(door.Id.Value, host.Id.Value))

    def test_k4_5_preview_has_its_own_budget_of_links(self):
        """300 planned overwrites: the list before the question has 200 clickable IDs from its
        own budget (also after Cancel), the budget of the report stays untouched."""
        safe = self.lib()
        world = fr.World()
        elements = [self.ifc_element(world, fr.Wall, "w", "Walls", value="OLD") for _ in range(300)]
        show = safe.Printer(fr.Output(), fr)
        plan, tx, out = self.write_plans(safe, world, elements, answer=2, show=show)  # Cancel
        self.assertIsNone(tx)
        self.assertEqual(len(linked_ids(world)), 200)
        self.assertEqual(show.used, 0)
        self.assertIn("(first 200 IDs clickable, 100 more as text)", out)
        preview = show.with_budget(1)  # the note names the list, the report still has its links
        preview.format("Walls (1): IDs 400001")
        self.assertTrue(preview.format("Walls (1): IDs 400002").endswith(
            "400002 (as text - limit of clickable IDs in this list reached)"))
        self.assertEqual(show.used, 0)

    def test_k3_2_link_budget_per_run(self):
        safe = self.lib()
        world = fr.World()
        show = safe.Printer(fr.Output(), fr)
        for n in range(30):  # 30 lines of 100 IDs
            show.format("Walls (100): IDs " + safe.ids_text(range(100000 + n * 100, 100100 + n * 100)))
        self.assertEqual(len(linked_ids(world)), 1000)
        line = show.format("Walls (100): IDs " + safe.ids_text(range(200000, 200100)))
        self.assertTrue(line.endswith("200099 (as text - limit of clickable IDs in this output reached)"), line)
        self.assertEqual(len(linked_ids(world)), 1000)
        problem = show.format(safe.ProblemLine("  NOT written (2): IDs 300001; 300002"))
        self.assertEqual(linked_ids(world)[-2:], [300001, 300002])  # reserve for problem lines
        self.assertEqual(problem, "  NOT written (2): IDs 300001; 300002")

    def test_p9_3_dialog_text_is_short(self):
        safe = self.lib()
        text = safe.dialog_text(["line {}".format(i) for i in range(150)] + ["x" * 500])
        lines = text.splitlines()
        self.assertEqual(len(lines), 5)
        self.assertIn("147 more lines", lines[-1])
        self.assertTrue(all(len(line) <= 160 for line in lines))

    def test_fallback_import_path_points_to_lib(self):
        """Every script that imports the library finds it also without pyRevit's lib path."""
        pattern = re.compile(r"sys\.path\.append\(os\.path\.join\(os\.path\.dirname\(os\.path\.abspath\(__file__\)\),"
                             r"((?:\s*'\.\.',)+)\s*'lib'\)\)")
        found = 0
        for path in glob.glob(os.path.join(TAB, "**", "script.py"), recursive=True):
            with open(path, encoding="utf-8") as f:
                text = f.read()
            if "_safe_edit" not in text:
                continue
            found += 1
            match = pattern.search(text)
            self.assertIsNotNone(match, path)
            ups = match.group(1).count("'..'")
            lib_dir = os.path.normpath(os.path.join(os.path.dirname(path), *([".."] * ups + ["lib"])))
            self.assertEqual(lib_dir, os.path.normpath(LIB), path)
        self.assertGreater(found, 0)


if __name__ == "__main__":
    unittest.main()
