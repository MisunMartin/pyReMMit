"""Changes host level of selected roofs while maintaining their absolute position."""
__title__ = 'Change Roof Level'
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

TITLE = "Change Roof Level"
KIND = "roofs"
LEVEL_BIP = BuiltInParameter.ROOF_BASE_LEVEL_PARAM
OFFSET_BIP = BuiltInParameter.ROOF_LEVEL_OFFSET_PARAM


def get_levels():
    """All levels sorted from highest to lowest (Level.ProjectElevation)."""
    return safe.sort_levels(FilteredElementCollector(doc).OfClass(Level).ToElements())


def get_selected_roofs():
    """Selected roofs and the IDs of the other selected elements (ignored)."""
    roofs = []
    ignored = []
    for elid in uidoc.Selection.GetElementIds():
        el = doc.GetElement(elid)
        if isinstance(el, RoofBase):
            roofs.append(el)
        else:
            ignored.append(safe.id_value(elid))
    return roofs, ignored


def get_most_common_level(roofs):
    """The level that has the most roofs in the selection."""
    levels = {}
    counter = Counter()
    for roof in roofs:
        level, _reason = safe.level_of(DB, doc, roof, LEVEL_BIP)
        if level is not None:
            key = safe.id_value(level.Id)
            levels[key] = level
            counter[key] += 1
    if not counter:
        return None
    return levels[counter.most_common(1)[0][0]]


def main():
    selected_roofs, ignored = get_selected_roofs()

    if not selected_roofs:
        forms.alert("Please select roof elements.", title="No Roofs Selected")
        return

    all_levels = get_levels()
    level_options = {lvl.Name: lvl for lvl in all_levels}

    most_common_level = get_most_common_level(selected_roofs)
    default_level_name = most_common_level.Name if most_common_level else all_levels[0].Name

    selected_level_name = forms.ask_for_one_item(
        [lvl.Name for lvl in all_levels],
        default=default_level_name,
        prompt="Select target level:",
        title=TITLE
    )

    if not selected_level_name:
        return

    target_level = level_options[selected_level_name]

    step = safe.LevelStep("Base Level", LEVEL_BIP, OFFSET_BIP, target_level)
    tx, skipped = safe.change_levels(DB, doc, selected_roofs, [step], TITLE)

    summary, details = safe.level_report(KIND, [step], tx, skipped, ignored, "not roofs")
    if details:
        show = safe.Printer(script.get_output(), DB)
        show(TITLE)
        for line in details:
            show(line)
    forms.alert(summary, title=TITLE)


if __name__ == "__main__":
    main()
