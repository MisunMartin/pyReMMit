"""Changes host level of selected walls while maintaining their absolute position.
   Provides options for handling both bottom and top constraints."""
__title__ = 'Change Wall Level'
__author__ = 'MM'

import os
import sys
from collections import Counter

from Autodesk.Revit.DB import *
from pyrevit import DB, forms, script

try:
    import remmit_safe_edit as safe
except ImportError:  # extension lib folder is not on sys.path
    sys.path.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', '..', 'lib'))
    import remmit_safe_edit as safe

# Get current document, application and selection
doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument

TITLE = "Change Wall Level"
KIND = "walls"
BASE_LEVEL_BIP = BuiltInParameter.WALL_BASE_CONSTRAINT
BASE_OFFSET_BIP = BuiltInParameter.WALL_BASE_OFFSET
TOP_LEVEL_BIP = BuiltInParameter.WALL_HEIGHT_TYPE
TOP_OFFSET_BIP = BuiltInParameter.WALL_TOP_OFFSET


def get_levels():
    """All levels sorted from highest to lowest (Level.ProjectElevation)."""
    return safe.sort_levels(FilteredElementCollector(doc).OfClass(Level).ToElements())


def get_selected_walls():
    """Selected walls and the IDs of the other selected elements (ignored)."""
    walls = []
    ignored = []
    for elid in uidoc.Selection.GetElementIds():
        el = doc.GetElement(elid)
        if isinstance(el, Wall):
            walls.append(el)
        else:
            ignored.append(safe.id_value(elid))
    return walls, ignored


def get_most_common_level(walls):
    """The base constraint level that has the most walls in the selection."""
    levels = {}
    counter = Counter()
    for wall in walls:
        level, _reason = safe.level_of(DB, doc, wall, BASE_LEVEL_BIP)
        if level is not None:
            key = safe.id_value(level.Id)
            levels[key] = level
            counter[key] += 1
    if not counter:
        return None
    return levels[counter.most_common(1)[0][0]]


def main():
    selected_walls, ignored = get_selected_walls()

    if not selected_walls:
        forms.alert("Please select wall elements.", title="No Walls Selected")
        return

    all_levels = get_levels()
    level_options = {lvl.Name: lvl for lvl in all_levels}
    level_names = [lvl.Name for lvl in all_levels]

    most_common_level = get_most_common_level(selected_walls)
    default_level_name = most_common_level.Name if most_common_level else all_levels[0].Name

    selected_level_name = forms.ask_for_one_item(
        level_names,
        default=default_level_name,
        prompt="Select target base constraint level:",
        title="Change Wall Base Constraint"
    )

    if not selected_level_name:
        return

    target_level = level_options[selected_level_name]

    top_constraint_options = ["Do not change top constraint", "Change top constraint"]
    selected_top_option = forms.ask_for_one_item(
        top_constraint_options,
        default=top_constraint_options[0],
        prompt="Top constraint handling:",
        title="Top Constraint Options"
    )

    if not selected_top_option:
        return

    steps = [safe.LevelStep("Base Constraint", BASE_LEVEL_BIP, BASE_OFFSET_BIP, target_level)]
    if selected_top_option == "Change top constraint":
        selected_top_level_name = forms.ask_for_one_item(
            level_names,
            default=default_level_name,
            prompt="Select target top constraint level:",
            title="Change Wall Top Constraint"
        )

        if not selected_top_level_name:
            return

        steps.append(safe.LevelStep("Top Constraint", TOP_LEVEL_BIP, TOP_OFFSET_BIP,
                                    level_options[selected_top_level_name], required=False))

    tx, skipped = safe.change_levels(DB, doc, selected_walls, steps, TITLE)

    summary, details = safe.level_report(KIND, steps, tx, skipped, ignored, "not walls")
    if details:
        show = safe.Printer(script.get_output(), DB)
        show(TITLE)
        for line in details:
            show(line)
    forms.alert(summary, title=TITLE)


if __name__ == "__main__":
    main()
