import clr
import os
import sys
from Autodesk.Revit.DB import *
from Autodesk.Revit.UI import *
from pyrevit import DB, script

try:
    import remmit_safe_edit as safe
except ImportError:  # extension lib folder is not on sys.path
    sys.path.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'lib'))
    import remmit_safe_edit as safe

clr.AddReference('RevitAPI')
clr.AddReference('RevitAPIUI')

doc = __revit__.ActiveUIDocument.Document
app = __revit__.Application

# ---------------------------------------
# Categories list (shared by both modes)
# ---------------------------------------
MAJOR_CATEGORIES = [
    BuiltInCategory.OST_Areas,
    BuiltInCategory.OST_AudioVisualDevices,
    BuiltInCategory.OST_BuildingPad,
    BuiltInCategory.OST_CableTray,
    BuiltInCategory.OST_CableTrayFitting,
    BuiltInCategory.OST_CableTrayRun,
    BuiltInCategory.OST_Casework,
    BuiltInCategory.OST_Ceilings,
    BuiltInCategory.OST_Cornices,
    BuiltInCategory.OST_Columns,
    BuiltInCategory.OST_CommunicationDevices,
    BuiltInCategory.OST_Conduit,
    BuiltInCategory.OST_ConduitFitting,
    BuiltInCategory.OST_ConduitRun,
    BuiltInCategory.OST_CurtainWallMullions,
    BuiltInCategory.OST_CurtainWallPanels,
    BuiltInCategory.OST_DataDevices,
    BuiltInCategory.OST_Doors,
    BuiltInCategory.OST_DuctAccessory,
    BuiltInCategory.OST_DuctCurves,
    BuiltInCategory.OST_DuctFitting,
    BuiltInCategory.OST_DuctInsulations,
    BuiltInCategory.OST_DuctLinings,
    BuiltInCategory.OST_DuctTerminal,
    BuiltInCategory.OST_EdgeSlab,
    BuiltInCategory.OST_ElectricalEquipment,
    BuiltInCategory.OST_ElectricalFixtures,
    BuiltInCategory.OST_Entourage,
    BuiltInCategory.OST_Fascia,
    BuiltInCategory.OST_FireAlarmDevices,
    BuiltInCategory.OST_FireProtection,
    BuiltInCategory.OST_FlexDuctCurves,
    BuiltInCategory.OST_FlexPipeCurves,
    BuiltInCategory.OST_Floors,
    BuiltInCategory.OST_FoodServiceEquipment,
    BuiltInCategory.OST_Furniture,
    BuiltInCategory.OST_FurnitureSystems,
    BuiltInCategory.OST_GenericModel,
    BuiltInCategory.OST_Gutter,
    BuiltInCategory.OST_Hardscape,
    BuiltInCategory.OST_LightingDevices,
    BuiltInCategory.OST_LightingFixtures,
    BuiltInCategory.OST_Mass,
    BuiltInCategory.OST_MedicalEquipment,
    BuiltInCategory.OST_MechanicalControlDevices,
    BuiltInCategory.OST_MechanicalEquipment,
    BuiltInCategory.OST_MechanicalEquipmentSet,
    BuiltInCategory.OST_MEPAncillaryFraming,
    BuiltInCategory.OST_MEPSpaces,
    BuiltInCategory.OST_NurseCallDevices,
    BuiltInCategory.OST_Parking,
    BuiltInCategory.OST_PipeAccessory,
    BuiltInCategory.OST_PipeCurves,
    BuiltInCategory.OST_PipeFitting,
    BuiltInCategory.OST_PipeInsulations,
    BuiltInCategory.OST_Planting,
    BuiltInCategory.OST_PlumbingEquipment,
    BuiltInCategory.OST_PlumbingFixtures,
    BuiltInCategory.OST_RailingHandRail,
    BuiltInCategory.OST_RailingSupport,
    BuiltInCategory.OST_RailingTermination,
    BuiltInCategory.OST_RailingTopRail,
    BuiltInCategory.OST_Ramps,
    BuiltInCategory.OST_Roads,
    BuiltInCategory.OST_Roofs,
    BuiltInCategory.OST_RoofSoffit,
    BuiltInCategory.OST_Rooms,
    BuiltInCategory.OST_SecurityDevices,
    BuiltInCategory.OST_ShaftOpening,
    BuiltInCategory.OST_Signage,
    BuiltInCategory.OST_Site,
    BuiltInCategory.OST_SpecialityEquipment,
    BuiltInCategory.OST_Sprinklers,
    BuiltInCategory.OST_Stairs,
    BuiltInCategory.OST_StairsLandings,
    BuiltInCategory.OST_StairsRailing,
    BuiltInCategory.OST_StairsRuns,
    BuiltInCategory.OST_StairsStringerCarriage,
    BuiltInCategory.OST_StructConnections,
    BuiltInCategory.OST_StructuralColumns,
    BuiltInCategory.OST_StructuralFoundation,
    BuiltInCategory.OST_StructuralFraming,
    BuiltInCategory.OST_StructuralStiffener,
    BuiltInCategory.OST_StructuralTruss,
    BuiltInCategory.OST_TelephoneDevices,
    BuiltInCategory.OST_TemporaryStructure,
    BuiltInCategory.OST_Topography,
    BuiltInCategory.OST_Toposolid,
    BuiltInCategory.OST_VerticalCirculation,
    BuiltInCategory.OST_Walls,
    BuiltInCategory.OST_Windows,
    BuiltInCategory.OST_Wire,
    BuiltInCategory.OST_ZoneEquipment
]

# ---------------------------------------
# Helper: Get category for problematic built-in category like OST_StairsStringerCarriage
# ---------------------------------------
def get_category_for_bic(bic):
    try:
        cat = doc.Settings.Categories.get_Item(bic)
        if bic == BuiltInCategory.OST_StairsStringerCarriage:
            # Force via collector for this problematic category
            col = FilteredElementCollector(doc)
            f_cat = ElementCategoryFilter(bic)
            f_type = ElementIsElementTypeFilter(False)  # Get types first
            el = col.WherePasses(LogicalAndFilter(f_cat, f_type)).FirstElement()
            if el and el.Category:
                return el.Category
        return cat
    except:
        return None

# ---------------------------------------
# Helpers: target categories and bindings
# ---------------------------------------
def get_target_categories():
    """Categories of MAJOR_CATEGORIES that can be bound in this model, and names of the others."""
    categories = []
    unavailable = []
    for built_in_cat in MAJOR_CATEGORIES:
        category = get_category_for_bic(built_in_cat)
        try:
            usable = category is not None and (
                built_in_cat == BuiltInCategory.OST_StairsStringerCarriage or category.AllowsBoundParameters)
        except:
            usable = False
        if usable:
            categories.append(category)
        else:
            unavailable.append(str(built_in_cat))
    return categories, unavailable


def find_definition(shared_params_file_obj, param_name):
    for group_iter in shared_params_file_obj.Groups:
        for def_iter in group_iter.Definitions:
            if def_iter.Name == param_name:
                return def_iter
    return None


def binding_kind(binding):
    if binding is None:
        return None
    if isinstance(binding, InstanceBinding):
        return "instance"
    if isinstance(binding, TypeBinding):
        return "type"
    return "other"


def category_ids(categories):
    return [safe.id_value(c.Id) for c in categories]


def bind_parameter(param_def, binding_type, target_categories, messages):
    """Insert the binding, or add the missing target categories to the existing
    binding (ReInsert with existing + target categories). Never removes a category.
    Returns True when the parameter is bound."""
    param_name = param_def.Name
    bindings = doc.ParameterBindings
    # Look the binding up BEFORE Insert: Insert of a bound parameter posts an error
    # and the error rolls back the whole transaction
    key, existing_binding, conflict = safe.find_binding(DB, doc, param_def)
    if conflict:
        messages.append("NOT CHANGED '{}': {} - check it in Manage > Project Parameters".format(
            param_name, conflict))
        return False
    existing_categories = list(existing_binding.Categories) if existing_binding is not None else []
    existing_ids = category_ids(existing_categories)
    action, added_ids = safe.plan_binding(binding_kind(existing_binding), binding_type,
                                          existing_ids, category_ids(target_categories))

    if action == "kind_conflict":
        messages.append("NOT CHANGED '{}': it is bound as {} parameter, this button binds {} parameters - "
                        "change it manually (changing the kind would drop the values)".format(
                            param_name, binding_kind(existing_binding), binding_type))
        return False
    if action == "keep":
        messages.append("Parameter '{}' already has all target categories".format(param_name))
        return True  # Still True so we can ensure the "Vary" toggle is set

    added = [c for c in target_categories if safe.id_value(c.Id) in added_ids]
    category_set = app.Create.NewCategorySet()
    for category in existing_categories + added:
        category_set.Insert(category)
    new_binding = (app.Create.NewTypeBinding(category_set) if binding_type == "type"
                   else app.Create.NewInstanceBinding(category_set))

    if action == "insert":
        ok = bindings.Insert(key, new_binding, GroupTypeId.Ifc)
    else:
        ok = bindings.ReInsert(key, new_binding, GroupTypeId.Ifc)
    if not ok:
        messages.append("FAILED '{}': Revit did not accept the binding ({} returned False) - "
                        "binding not changed".format(param_name, "Insert" if action == "insert" else "ReInsert"))
        return existing_binding is not None

    _key, now_binding, _conflict = safe.find_binding(DB, doc, key)
    now_ids = set(category_ids(now_binding.Categories)) if now_binding is not None else set()
    lost = [c.Name for c in existing_categories if safe.id_value(c.Id) not in now_ids]
    if lost:
        # Values of these categories would be lost - roll back the whole transaction
        raise Exception("Revit removed existing categories of '{}' ({}) - nothing saved".format(
            param_name, ", ".join(lost)))
    not_bound = [c.Name for c in added if safe.id_value(c.Id) not in now_ids]
    accepted = [c.Name for c in added if safe.id_value(c.Id) in now_ids]

    if action == "insert":
        messages.append("Added NEW {} parameter: {} ({} categories)".format(binding_type, param_name, len(accepted)))
    else:
        messages.append("UPDATED {} parameter: {} - added categories: {}; all {} existing categories kept".format(
            binding_type, param_name, ", ".join(accepted) or "none", len(existing_categories)))
    if not_bound:
        messages.append("  -> WARNING: Revit did not bind these categories: {}".format(", ".join(not_bound)))
    return True


def set_vary_by_group(param_name, messages):
    # We must find the InternalDefinition to access SetAllowVaryBetweenGroups
    it = doc.ParameterBindings.ForwardIterator()
    while it.MoveNext():
        # Match by name (or GUID for shared parameters)
        if it.Key.Name == param_name:
            internal_def = it.Key
            try:
                internal_def.SetAllowVaryBetweenGroups(doc, True)
                messages.append("  -> Set to 'Values can vary by group instance'")
            except Exception as e:
                messages.append("  -> Could not set 'Vary by group instance': {}".format(e))

# ---------------------------------------
# Helper: Add shared parameters
# ---------------------------------------
def add_shared_parameters(shared_params_file, target_params, binding_type):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    full_path = os.path.join(script_dir, shared_params_file)

    if not os.path.exists(full_path):
        TaskDialog.Show("Error", "Shared parameters file not found:\n" + full_path)
        return

    # --- STORE THE ORIGINAL SHARED PARAMETER FILE PATH ---
    original_shared_params_path = app.SharedParametersFilename

    try:
        app.SharedParametersFilename = full_path
        shared_params_file_obj = app.OpenSharedParameterFile()

        if shared_params_file_obj is None:
            TaskDialog.Show("Error", "Could not open shared parameters file")
            return

        target_categories, unavailable = get_target_categories()
        messages = []

        def work():
            for param_name in target_params:
                param_def = find_definition(shared_params_file_obj, param_name)
                if not param_def:
                    messages.append("Parameter '" + param_name + "' not found in shared parameters file")
                    continue
                bound = bind_parameter(param_def, binding_type, target_categories, messages)
                # --- SET 'VALUES CAN VARY BY GROUP INSTANCE' ---
                if bound and binding_type == "instance":
                    set_vary_by_group(param_name, messages)

        tx = safe.run_transaction(DB, doc, "Add/Update Shared Parameters", work)

        show = safe.Printer(script.get_output(), DB)
        if tx.committed:
            for message in messages:
                show(message)
            if unavailable:
                show("Categories not available in this model (not bound): {}".format(", ".join(unavailable)))
            for line in tx.warning_lines():
                show(line)
        else:
            for line in tx.failure_lines():
                show(line)
            if messages:
                show("Planned, but NOT saved:")
                for message in messages:
                    show("  " + message)
            TaskDialog.Show("Error", safe.dialog_text(tx.failure_lines()))

    finally:
        # --- REVERT TO ORIGINAL SHARED PARAMETER FILE ---
        if original_shared_params_path:
            app.SharedParametersFilename = original_shared_params_path
        else:
            app.SharedParametersFilename = ""

# ---------------------------------------
# Main selection dialog
# ---------------------------------------
td = TaskDialog("Select Parameter Type")
td.MainInstruction = "Choose which shared parameters to add"
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink1, "Instance Parameters")
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink2, "Type Parameters")
td.AddCommandLink(TaskDialogCommandLinkId.CommandLink3, "Both (All Parameters)")
td.CommonButtons = TaskDialogCommonButtons.Cancel
td.DefaultButton = TaskDialogResult.CommandLink1
res = td.Show()

if res == TaskDialogResult.CommandLink1:  # Instance only
    add_shared_parameters("IFC Shared Parameters-RevitIFCBuiltIn_ALL.txt",
                          ["IfcName", "IfcDescription", "IfcTag", "IfcObjectType", "IfcSpatialContainer"], "instance")

elif res == TaskDialogResult.CommandLink2:  # Type only
    add_shared_parameters("IFC Shared Parameters-RevitIFCBuiltIn-Type_ALL.txt",
                          ["IfcDescription[Type]", "IfcName[Type]", "IfcTag[Type]", "IfcElementType[Type]"], "type")

elif res == TaskDialogResult.CommandLink3:  # Both
    add_shared_parameters("IFC Shared Parameters-RevitIFCBuiltIn_ALL.txt",
                          ["IfcName", "IfcDescription", "IfcTag", "IfcObjectType", "IfcSpatialContainer"], "instance")
    print("_" * 100)  # dividing line
    add_shared_parameters("IFC Shared Parameters-RevitIFCBuiltIn-Type_ALL.txt",
                          ["IfcDescription[Type]", "IfcName[Type]", "IfcTag[Type]", "IfcElementType[Type]"], "type")