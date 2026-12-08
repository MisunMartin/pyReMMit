import os
import sys

from pyrevit import revit, DB, forms, script

try:
    import remmit_safe_edit as safe
except ImportError:  # extension lib folder is not on sys.path
    sys.path.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'lib'))
    import remmit_safe_edit as safe

PARAM_NAME = "IfcSpatialContainer"
TITLE = "Map All Stair Levels to Components"

doc = revit.doc


def ask(message, details, options):
    """One confirmation before existing values are overwritten (three options)."""
    return forms.alert(message, title=TITLE, sub_msg=details, options=options)


def base_level_name(stair):
    base_level_param = stair.get_Parameter(DB.BuiltInParameter.STAIRS_BASE_LEVEL_PARAM)
    if base_level_param and base_level_param.HasValue:
        level = doc.GetElement(base_level_param.AsElementId())
        if level:
            return level.Name
    return None


def main():
    # 1. Collect every Stair instance in the entire model
    all_stairs = DB.FilteredElementCollector(doc).OfClass(DB.Architecture.Stairs).WhereElementIsNotElementType().ToElements()

    if not all_stairs:
        print("No stairs found in the model.")
        return

    plan = safe.WritePlan(PARAM_NAME)
    for stair in all_stairs:
        # 2. Get the Base Level name from the Stair
        level_name = base_level_name(stair)
        if not level_name:
            plan.skip(safe.id_value(stair.Id),
                      "stair has no Base Level - its runs, landings and supports were not written")
            continue

        # 3. Gather all Runs, Landings, and Supports belonging to this specific stair
        component_ids = list(stair.GetStairsRuns())
        component_ids.extend(list(stair.GetStairsLandings()))
        component_ids.extend(list(stair.GetStairsSupports()))

        # 4. Plan the parameter value of every component
        for comp_id in component_ids:
            comp = doc.GetElement(comp_id)
            if comp is None:
                plan.skip(safe.id_value(comp_id), "component not found")
                continue
            label = "stair {}".format(safe.id_value(stair.Id))
            safe.plan_value(DB, doc, plan, comp, label, comp.LookupParameter(PARAM_NAME), level_name)

    show = safe.Printer(script.get_output(), DB)
    # Whole model (no selection): the advice after a refused commit is Reload Latest / relinquish
    tx, cancelled = safe.execute_plans(DB, doc, [plan], TITLE, choose=ask, show=show, whole_model=True)

    show("Stair Runs, Landings and Supports:")
    for line in safe.plans_report_lines([plan], tx, cancelled):
        show(line)


if __name__ == "__main__":
    main()
