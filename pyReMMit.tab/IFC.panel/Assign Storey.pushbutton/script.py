import os
import sys

from pyrevit import revit, DB, forms, script

try:
    import remmit_safe_edit as safe
except ImportError:  # extension lib folder is not on sys.path
    sys.path.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'lib'))
    import remmit_safe_edit as safe

PARAM_NAME = "IfcSpatialContainer"
TITLE = "Map Level to IfcSpatialContainer"

doc = revit.doc


def resolve_level_name(element):
    """Level name of the element: host Base Level / Level, otherwise own LevelId."""
    level_name = None

    # 1. Check if the element is hosted (e.g., Railing on a Stair)
    if hasattr(element, "HostId") and element.HostId != DB.ElementId.InvalidElementId:
        host = doc.GetElement(element.HostId)
        if host:
            # Look for the Base Level parameter on the host
            base_level_param = host.get_Parameter(DB.BuiltInParameter.STAIRS_BASE_LEVEL_PARAM)
            if base_level_param and base_level_param.HasValue:
                level = doc.GetElement(base_level_param.AsElementId())
                if level:
                    level_name = level.Name

            # Fallback to the host's direct LevelId if Base Level parameter doesn't exist
            elif hasattr(host, "LevelId") and host.LevelId != DB.ElementId.InvalidElementId:
                level = doc.GetElement(host.LevelId)
                if level:
                    level_name = level.Name

    # 2. Fallback to the element's own LevelId (for non-hosted elements)
    if not level_name and hasattr(element, "LevelId") and element.LevelId != DB.ElementId.InvalidElementId:
        level = doc.GetElement(element.LevelId)
        if level:
            level_name = level.Name

    return level_name


def category_name(element):
    category = element.Category
    return category.Name if category is not None else ""


def main():
    selection = revit.uidoc.Selection.GetElementIds()

    if not selection:
        print("Please select elements before running the script.")
        return

    plan = safe.WritePlan(PARAM_NAME)
    for el_id in selection:
        element = doc.GetElement(el_id)
        eid = safe.id_value(el_id)

        if element is None:
            plan.skip(eid, "element not found")
            continue
        if isinstance(element, DB.ElementType):
            plan.skip(eid, "element type, not an instance")
            continue

        level_name = resolve_level_name(element)
        if not level_name:
            plan.skip(eid, "no level found (no level and no host level)")
            continue

        safe.plan_value(DB, doc, plan, element, category_name(element),
                        element.LookupParameter(PARAM_NAME), level_name)

    show = safe.Printer(script.get_output(), DB)
    tx, cancelled = safe.execute_plans(DB, doc, [plan], TITLE, choose=ask, show=show)

    for line in safe.plans_report_lines([plan], tx, cancelled):
        show(line)


def ask(message, details, options):
    """One confirmation before existing values are overwritten (three options)."""
    return forms.alert(message, title=TITLE, sub_msg=details, options=options)


if __name__ == "__main__":
    main()
