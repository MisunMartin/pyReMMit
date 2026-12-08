# -*- coding: utf-8 -*-
"""Minimal fake of the Revit API and pyRevit for running the button scripts in CPython.

Only what the buttons use is implemented. Model changes are journaled, so
Transaction / SubTransaction RollBack restores the previous state, and a
commit can be made to fail (as Revit does for an element borrowed by another
user) via World.fail_next_commit().
"""
import io
import os
import runpy
import sys
import types
from contextlib import redirect_stdout


# ---------------------------------------------------------------------------
# Enums
# ---------------------------------------------------------------------------

class EnumValue(object):
    def __init__(self, enum, name):
        self.enum = enum
        self.name = name

    def __eq__(self, other):
        return isinstance(other, EnumValue) and other.enum == self.enum and other.name == self.name

    def __ne__(self, other):
        return not self.__eq__(other)

    def __hash__(self):
        return hash((self.enum, self.name))

    def __str__(self):
        return self.name

    __repr__ = __str__


class EnumType(object):
    def __init__(self, name):
        self._name = name
        self._values = {}

    def __getattr__(self, item):
        if item.startswith("_"):
            raise AttributeError(item)
        value = self._values.get(item)
        if value is None:
            value = EnumValue(self._name, item)
            self._values[item] = value
        return value


BuiltInParameter = EnumType("BuiltInParameter")
BuiltInCategory = EnumType("BuiltInCategory")
TransactionStatus = EnumType("TransactionStatus")
FailureSeverity = EnumType("FailureSeverity")
FailureProcessingResult = EnumType("FailureProcessingResult")
CheckoutStatus = EnumType("CheckoutStatus")
ModelUpdatesStatus = EnumType("ModelUpdatesStatus")
CategoryType = EnumType("CategoryType")
GroupTypeId = EnumType("GroupTypeId")
StorageType = EnumType("StorageType")
UnitTypeId = EnumType("UnitTypeId")
PostableCommand = EnumType("PostableCommand")
IFCVersion = EnumType("IFCVersion")
TaskDialogCommandLinkId = EnumType("TaskDialogCommandLinkId")
TaskDialogCommonButtons = EnumType("TaskDialogCommonButtons")
TaskDialogResult = EnumType("TaskDialogResult")


class _SpecTypeId(object):
    class String(object):
        Text = EnumValue("SpecTypeId", "Text")


SpecTypeId = _SpecTypeId

_CATEGORY_IDS = {}


def category_id_value(bic):
    if bic.name not in _CATEGORY_IDS:
        _CATEGORY_IDS[bic.name] = -2000000 - len(_CATEGORY_IDS)
    return _CATEGORY_IDS[bic.name]


class ElementId(object):
    def __init__(self, value):
        if isinstance(value, EnumValue):
            value = category_id_value(value)
        self.Value = int(value)

    @property
    def IntegerValue(self):
        return self.Value

    def __eq__(self, other):
        return isinstance(other, ElementId) and other.Value == self.Value

    def __ne__(self, other):
        return not self.__eq__(other)

    def __hash__(self):
        return hash(self.Value)

    def __str__(self):
        return str(self.Value)

    __repr__ = __str__


ElementId.InvalidElementId = ElementId(-1)


class XYZ(object):
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = x, y, z


XYZ.Zero = XYZ()


class BoundingBoxXYZ(object):
    def __init__(self, zmin, zmax):
        self.Min = XYZ(0, 0, zmin)
        self.Max = XYZ(1, 1, zmax)


# ---------------------------------------------------------------------------
# Document, transactions, failures
# ---------------------------------------------------------------------------

class FailureMessageAccessor(object):
    def __init__(self, severity, text, ids):
        self._severity, self._text, self._ids = severity, text, ids

    def GetSeverity(self):
        return self._severity

    def GetDescriptionText(self):
        return self._text

    def GetFailingElementIds(self):
        return [ElementId(i) for i in self._ids]


class FailuresAccessor(object):
    def __init__(self, failures):
        self._failures = failures

    def GetFailureMessages(self):
        return [FailureMessageAccessor(*f) for f in self._failures]


class IFailuresPreprocessor(object):
    pass


class FailureHandlingOptions(object):
    def __init__(self):
        self.preprocessor = None
        self.clear_after_rollback = False

    def SetFailuresPreprocessor(self, preprocessor):
        self.preprocessor = preprocessor
        return self

    def SetClearAfterRollback(self, value):
        self.clear_after_rollback = value
        return self


class Transaction(object):
    def __init__(self, doc, name=None):
        self.doc = doc
        self.name = name
        self._status = TransactionStatus.Uninitialized
        self._options = FailureHandlingOptions()
        self._mark = None

    def Start(self, name=None):
        if self.doc.tx_open:
            raise Exception("A transaction is already open")
        self.doc.tx_open = True
        self.doc.touched = []
        self.doc.posted = []
        self._mark = len(self.doc.journal)
        self._status = TransactionStatus.Started
        self._options = FailureHandlingOptions()
        return self._status

    def GetFailureHandlingOptions(self):
        return self._options

    def SetFailureHandlingOptions(self, options):
        self._options = options

    def _end(self, status):
        self.doc.tx_open = False
        self._status = status
        return status

    def Commit(self):
        if self._status != TransactionStatus.Started:
            raise Exception("Transaction is not started")
        failures = list(self.doc.commit_failures.pop(0)) if self.doc.commit_failures else []
        failures.extend(self.doc.posted)  # errors posted by API calls (e.g. BindingMap.Insert)
        touched = set(self.doc.touched)
        for element_id, text, report_ids in self.doc.refusals:
            if element_id in touched:  # Revit refuses this element at commit (e.g. borrowed meanwhile)
                failures.append((FailureSeverity.Error, text, list(report_ids)))
        if failures:
            if self._options.preprocessor is not None:
                self.doc.preprocessed.append(self._options.preprocessor.PreprocessFailures(FailuresAccessor(failures)))
            if any(f[0] != FailureSeverity.Warning for f in failures):
                self.doc.rollback_to(self._mark)
                return self._end(TransactionStatus.RolledBack)
        self.doc.committed.append(self.name)
        return self._end(TransactionStatus.Committed)

    def RollBack(self):
        if self._status != TransactionStatus.Started:
            raise Exception("Transaction is not started")
        self.doc.rollback_to(self._mark)
        return self._end(TransactionStatus.RolledBack)

    def GetStatus(self):
        return self._status

    def HasStarted(self):
        return self._status == TransactionStatus.Started

    def HasEnded(self):
        return self._status in (TransactionStatus.Committed, TransactionStatus.RolledBack)

    def Dispose(self):
        if self._status == TransactionStatus.Started:
            self.RollBack()

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.Dispose()
        return False


class SubTransaction(object):
    def __init__(self, doc):
        self.doc = doc
        self._status = TransactionStatus.Uninitialized
        self._mark = None

    def Start(self):
        if not self.doc.tx_open:
            raise Exception("SubTransaction needs an open transaction")
        self._mark = len(self.doc.journal)
        self._status = TransactionStatus.Started
        self.doc.subtransactions += 1
        return self._status

    def Commit(self):
        self._status = TransactionStatus.Committed
        return self._status

    def RollBack(self):
        self.doc.rollback_to(self._mark)
        self._status = TransactionStatus.RolledBack
        self.doc.sub_rollbacks += 1
        return self._status

    def HasStarted(self):
        return self._status == TransactionStatus.Started

    def HasEnded(self):
        return self._status in (TransactionStatus.Committed, TransactionStatus.RolledBack)

    def GetStatus(self):
        return self._status

    def Dispose(self):
        pass


class WorksharingTooltipInfo(object):
    def __init__(self, owner):
        self.Owner = owner


class WorksharingUtils(object):
    @staticmethod
    def GetCheckoutStatus(doc, element_id):
        return doc.checkout.get(element_id.Value, (CheckoutStatus.NotOwned, ""))[0]

    @staticmethod
    def GetWorksharingTooltipInfo(doc, element_id):
        return WorksharingTooltipInfo(doc.checkout.get(element_id.Value, (None, ""))[1])

    @staticmethod
    def GetModelUpdatesStatus(doc, element_id):
        return doc.updates.get(element_id.Value, ModelUpdatesStatus.CurrentWithCentral)


class Document(object):
    def __init__(self):
        self.elements = {}
        self._next_id = 1000
        self.journal = []
        self.tx_open = False
        self.commit_failures = []   # [[(severity, text, ids)]] one list per commit
        self.refusals = []          # [(element id, text, reported ids)] refused when the element was changed
        self.touched = []           # ids of elements changed in the open transaction
        self.posted = []            # failures posted in the open transaction
        self.committed = []
        self.preprocessed = []
        self.subtransactions = 0
        self.sub_rollbacks = 0
        self.regenerations = 0
        self.IsWorkshared = False
        self.IsFamilyDocument = False
        self.checkout = {}
        self.updates = {}
        self.Settings = Settings(self)
        self.ParameterBindings = BindingMap(self)
        self.Application = None
        self.SiteLocation = None
        self.ProjectInformation = None
        self.ActiveProjectLocation = None
        self.Title = "Test"
        self.schedulable_field_names = []

    def new_id(self):
        self._next_id += 1
        return self._next_id

    def record(self, undo):
        if not self.tx_open:
            raise Exception("Attempt to modify the model outside of transaction.")
        self.journal.append(undo)

    def rollback_to(self, mark):
        while len(self.journal) > mark:
            self.journal.pop()()

    def touch(self, element_id):
        self.touched.append(element_id)
        self.record(lambda: self.touched.pop())

    def add(self, element, journal):
        self.elements[element.Id.Value] = element
        if journal:
            self.record(lambda: self.elements.pop(element.Id.Value, None))

    def GetElement(self, element_id):
        if isinstance(element_id, ElementId):
            element_id = element_id.Value
        return self.elements.get(element_id)

    def Regenerate(self):
        self.regenerations += 1

    def all_elements(self):
        return list(self.elements.values())


# ---------------------------------------------------------------------------
# Elements and parameters
# ---------------------------------------------------------------------------

class Definition(object):
    def __init__(self, name, varies=True):
        self.Name = name
        self.VariesAcrossGroups = varies


class Parameter(object):
    def __init__(self, doc, name, value=None, read_only=False, varies=True, accept=True,
                 storage=None):
        self.doc = doc
        self.Definition = Definition(name, varies)
        self._value = value
        self.read_only = read_only
        self.accept = accept
        self.StorageType = storage or StorageType.String
        self.owner = None  # element, set by Element.add_param

    @property
    def IsReadOnly(self):
        return self.read_only

    @property
    def HasValue(self):
        return self._value is not None and self._value != ""

    def AsString(self):
        return self._value if isinstance(self._value, str) else None

    def AsDouble(self):
        return float(self._value or 0.0)

    def AsElementId(self):
        return self._value if isinstance(self._value, ElementId) else ElementId.InvalidElementId

    def AsValueString(self):
        return str(self._value)

    def Set(self, value):
        if not self.doc.tx_open:
            raise Exception("Attempt to modify the model outside of transaction.")
        if self.read_only:
            raise Exception("The parameter is read-only.")
        ok = self.accept(value) if callable(self.accept) else self.accept
        if not ok:
            return False
        old = self._value
        self.doc.record(lambda: setattr(self, "_value", old))
        self._value = value
        if self.owner is not None:
            self.doc.touch(self.owner.Id.Value)
        return True


class Element(object):
    def __init__(self, doc, name="", category=None, type_id=None, group_id=None, journal=False):
        self.doc = doc
        self.Id = ElementId(doc.new_id())
        self.Name = name
        self.Category = category
        self._type_id = type_id
        self.GroupId = group_id or ElementId.InvalidElementId
        self._by_bip = {}
        self._by_name = {}
        self.level_bip = None
        self._level_id = ElementId.InvalidElementId
        self.bbox_fn = None
        self.dependent_ids = []  # ids returned by GetDependentElements (e.g. doors in a wall)
        doc.add(self, journal)

    def GetDependentElements(self, element_filter):
        """Elements deleted together with this element (filter None = all)."""
        return [ElementId(i) for i in self.dependent_ids]

    def add_param(self, param, bip=None):
        param.owner = self
        if bip is not None:
            self._by_bip[bip] = param
        self._by_name[param.Definition.Name] = param
        return param

    def remove_param(self, name):
        param = self._by_name.pop(name, None)
        for bip, p in list(self._by_bip.items()):
            if p is param:
                del self._by_bip[bip]
        return param

    def get_Parameter(self, bip):
        return self._by_bip.get(bip)

    def LookupParameter(self, name):
        return self._by_name.get(name)

    def GetTypeId(self):
        return self._type_id or ElementId.InvalidElementId

    @property
    def LevelId(self):
        if self.level_bip is not None and self.level_bip in self._by_bip:
            return self._by_bip[self.level_bip].AsElementId()
        return self._level_id

    def get_BoundingBox(self, view):
        return self.bbox_fn(self) if self.bbox_fn else None


class ElementType(Element):
    pass


class Level(Element):
    def __init__(self, doc, name, elevation, project_elevation):
        Element.__init__(self, doc, name)
        self.Elevation = elevation
        self.ProjectElevation = project_elevation
        self.add_param(Parameter(doc, "Name", name))


class Floor(Element):
    pass


class Ceiling(Element):
    pass


class RoofBase(Element):
    pass


class Wall(Element):
    pass


class Grid(Element):
    pass


class Stairs(Element):
    def __init__(self, doc, *args, **kwargs):
        Element.__init__(self, doc, *args, **kwargs)
        self.runs, self.landings, self.supports = [], [], []

    def GetStairsRuns(self):
        return list(self.runs)

    def GetStairsLandings(self):
        return list(self.landings)

    def GetStairsSupports(self):
        return list(self.supports)

    def GetDependentElements(self, element_filter):
        """Runs, landings and supports belong to the stair (and other dependent elements)."""
        ids = [i.Value for i in self.runs + self.landings + self.supports] + list(self.dependent_ids)
        return [ElementId(i) for i in ids]


class Room(Element):
    pass


class Space(Element):
    pass


class Color(object):
    def __init__(self, r, g, b):
        self.Red, self.Green, self.Blue = r, g, b


class Material(Element):
    def __init__(self, doc, name, journal=False):
        Element.__init__(self, doc, name, journal=journal)
        self.Color = None

    @staticmethod
    def Create(doc, name):
        return Material(doc, name, journal=True).Id


class Category(object):
    def __init__(self, doc, name, bic=None, cat_type=None, allows=True, material=None):
        self.doc = doc
        self.Name = name
        self.Id = ElementId(bic) if bic is not None else ElementId(doc.new_id())
        self.CategoryType = cat_type or CategoryType.Model
        self.AllowsBoundParameters = allows
        self.SubCategories = []
        self._material = material
        self.locked = False

    @property
    def Material(self):
        return self._material

    @Material.setter
    def Material(self, value):
        if self.locked:
            raise Exception("material of this category cannot be changed")
        old = self._material
        self.doc.record(lambda: setattr(self, "_material", old))
        self._material = value

    @staticmethod
    def GetCategory(doc, bic):
        return doc.Settings.Categories.get_Item(bic)


class Categories(object):
    def __init__(self):
        self._items = []

    def add(self, category):
        self._items.append(category)
        return category

    def get_Item(self, bic):
        wanted = ElementId(bic)
        for category in self._items:
            if category.Id == wanted:
                return category
        return None

    def __iter__(self):
        return iter(list(self._items))


class Settings(object):
    def __init__(self, doc):
        self.Categories = Categories()


class SiteLocation(Element):
    def __init__(self, doc):
        Element.__init__(self, doc, "Site")
        self._lat = 0.0
        self._lon = 0.0

    def _set(self, attr, value):
        old = getattr(self, attr)
        self.doc.record(lambda: setattr(self, attr, old))
        setattr(self, attr, value)
        self.doc.touch(self.Id.Value)

    Latitude = property(lambda self: self._lat, lambda self, v: self._set("_lat", v))
    Longitude = property(lambda self: self._lon, lambda self, v: self._set("_lon", v))


class BasePoint(Element):
    @staticmethod
    def GetProjectBasePoint(doc):
        return doc.project_base_point


class UnitUtils(object):
    @staticmethod
    def ConvertFromInternalUnits(value, unit):
        return value * 0.3048


# ---------------------------------------------------------------------------
# Parameter bindings
# ---------------------------------------------------------------------------

class CategorySet(object):
    def __init__(self):
        self._items = []

    def Insert(self, category):
        if all(c.Id != category.Id for c in self._items):
            self._items.append(category)
        return True

    def __iter__(self):
        return iter(list(self._items))

    @property
    def Size(self):
        return len(self._items)


class InstanceBinding(object):
    def __init__(self, categories):
        self.Categories = categories


class TypeBinding(object):
    def __init__(self, categories):
        self.Categories = categories


class InternalDefinition(Definition):
    def __init__(self, doc, name, guid=None):
        Definition.__init__(self, name)
        self.doc = doc
        self.GUID = guid  # shared parameter GUID (None = project parameter)
        self.Id = ElementId(doc.new_id())

    def SetAllowVaryBetweenGroups(self, doc, value):
        doc.vary_set.append(self.Name)


class ExternalDefinition(Definition):
    def __init__(self, name, guid=None):
        Definition.__init__(self, name)
        self.GUID = guid


def shared_guid(name):
    """GUID of a definition in the fake shared parameter files."""
    return "guid-" + name


class SharedParameterElement(object):
    def __init__(self, definition):
        self._definition = definition
        self.GuidValue = definition.GUID

    def GetDefinition(self):
        return self._definition

    @staticmethod
    def Lookup(doc, guid):
        for internal, _binding in doc.ParameterBindings._map.values():
            if internal.GUID is not None and internal.GUID == guid:
                return SharedParameterElement(internal)
        return None


class ForwardIterator(object):
    def __init__(self, items):
        self._items = items
        self._index = -1

    def MoveNext(self):
        self._index += 1
        return self._index < len(self._items)

    @property
    def Key(self):
        return self._items[self._index][0]

    @property
    def Current(self):
        return self._items[self._index][1]


class BindingMap(object):
    """Binding per parameter name. Binding a category creates empty parameters on
    its elements; unbinding a category removes them, values are lost."""

    def __init__(self, doc):
        self.doc = doc
        self._map = {}
        self.calls = []
        self.insert_result = True
        self.reinsert_result = True
        self.match_external = True  # False: get_Item does not find a binding by a definition from the file

    def _bound_name(self, definition, lookup=False):
        """Name of the binding that belongs to the definition, None if it is not bound."""
        entry = self._map.get(definition.Name)
        if entry is None:
            return None
        if lookup and isinstance(definition, ExternalDefinition) and not self.match_external:
            return None
        guid = getattr(definition, "GUID", None)
        if guid is not None and guid != entry[0].GUID:
            return None  # another parameter with the same name (other GUID or a project parameter)
        return definition.Name

    def get_Item(self, definition):
        name = self._bound_name(definition, lookup=True)
        return self._map[name][1] if name else None

    def Contains(self, definition):
        return self._bound_name(definition, lookup=True) is not None

    def _set(self, name, entry):
        old = self._map.get(name)

        def undo():
            if old is None:
                self._map.pop(name, None)
            else:
                self._map[name] = old
        self.doc.record(undo)
        if entry is None:
            self._map.pop(name, None)
        else:
            self._map[name] = entry

    def _sync_params(self, name, binding):
        ids = set(c.Id.Value for c in binding.Categories) if binding is not None else set()
        is_type = isinstance(binding, TypeBinding)
        for element in self.doc.all_elements():
            bound = (element.Category is not None and element.Category.Id.Value in ids
                     and isinstance(element, ElementType) == is_type)
            has = element.LookupParameter(name)
            if bound and has is None:
                param = Parameter(self.doc, name)
                element.add_param(param)
                self.doc.record(lambda e=element: e.remove_param(name))
            elif not bound and has is not None:
                element.remove_param(name)
                self.doc.record(lambda e=element, p=has: e.add_param(p))

    def Insert(self, definition, binding, group=None):
        self.calls.append(("Insert", definition.Name))
        if definition.Name in self._map:
            # Revit API: "If the parameter binding already exists, post an error and return false"
            self.doc.posted.append((FailureSeverity.Error, "Parameter '{}' is already bound".format(definition.Name),
                                    []))
            return False
        if not self.insert_result:
            return False
        self._set(definition.Name, (InternalDefinition(self.doc, definition.Name, getattr(definition, "GUID", None)),
                                    binding))
        self._sync_params(definition.Name, binding)
        return True

    def ReInsert(self, definition, binding, group=None):
        self.calls.append(("ReInsert", definition.Name))
        if not self.reinsert_result or self._bound_name(definition) is None:
            return False
        self._set(definition.Name, (self._map[definition.Name][0], binding))
        self._sync_params(definition.Name, binding)
        return True

    def Remove(self, definition):
        self.calls.append(("Remove", definition.Name))
        if definition.Name not in self._map:
            return False
        self._set(definition.Name, None)
        self._sync_params(definition.Name, None)
        return True

    def ForwardIterator(self):
        return ForwardIterator(list(self._map.values()))

    def bind_initial(self, name, binding, guid="same"):
        """Test setup: existing binding (outside of a transaction). guid: 'same' = the
        GUID of the fake shared parameter files, None = project parameter, or another GUID."""
        self._map[name] = (InternalDefinition(self.doc, name, shared_guid(name) if guid == "same" else guid),
                           binding)


class DefinitionGroup(object):
    def __init__(self, name, names=()):
        self.Name = name
        self.Definitions = Definitions([ExternalDefinition(n, shared_guid(n)) for n in names])


class Definitions(object):
    def __init__(self, items):
        self._items = list(items)

    def __iter__(self):
        return iter(list(self._items))

    def Create(self, options):
        definition = ExternalDefinition(options.Name, options.GUID)
        self._items.append(definition)
        return definition


class DefinitionGroups(object):
    def __init__(self, groups):
        self._groups = list(groups)

    def __iter__(self):
        return iter(list(self._groups))

    def Create(self, name):
        group = DefinitionGroup(name)
        self._groups.append(group)
        return group


class DefinitionFile(object):
    def __init__(self, names=()):
        self.Groups = DefinitionGroups([DefinitionGroup("IFC", names)])


class ExternalDefinitionCreationOptions(object):
    def __init__(self, name, spec):
        self.Name = name
        self.GUID = None
        self.Description = ""


class Creator(object):
    def NewCategorySet(self):
        return CategorySet()

    def NewInstanceBinding(self, categories):
        return InstanceBinding(categories)

    def NewTypeBinding(self, categories):
        return TypeBinding(categories)


class Application(object):
    def __init__(self):
        self.SharedParametersFilename = "C:/original/shared.txt"
        self.Create = Creator()
        self.definition_names = []

    def OpenSharedParameterFile(self):
        return DefinitionFile(self.definition_names)


# ---------------------------------------------------------------------------
# Filters and collectors
# ---------------------------------------------------------------------------

class ElementCategoryFilter(object):
    def __init__(self, bic):
        self.test = lambda el: el.Category is not None and el.Category.Id == ElementId(bic)


class ElementIsElementTypeFilter(object):
    def __init__(self, inverted=False):
        self.test = lambda el: isinstance(el, ElementType) != inverted


class LogicalAndFilter(object):
    def __init__(self, a, b):
        self.test = lambda el: a.test(el) and b.test(el)


class FilteredElementCollector(object):
    def __init__(self, doc, view_id=None):
        self.doc = doc
        self._tests = []

    def _add(self, test):
        self._tests.append(test)
        return self

    def OfClass(self, cls):
        return self._add(lambda el: isinstance(el, cls))

    def OfCategory(self, bic):
        return self._add(lambda el: el.Category is not None and el.Category.Id == ElementId(bic))

    def WhereElementIsNotElementType(self):
        return self._add(lambda el: not isinstance(el, ElementType))

    def WhereElementIsElementType(self):
        return self._add(lambda el: isinstance(el, ElementType))

    def WherePasses(self, element_filter):
        return self._add(element_filter.test)

    def ToElements(self):
        return [el for el in self.doc.all_elements() if all(t(el) for t in self._tests)]

    def FirstElement(self):
        items = self.ToElements()
        return items[0] if items else None

    def __iter__(self):
        return iter(self.ToElements())


# ---------------------------------------------------------------------------
# Schedules
# ---------------------------------------------------------------------------

class SchedulableField(object):
    def __init__(self, name):
        self.name = name

    def GetName(self, doc):
        return self.name


class ScheduleDefinition(object):
    def __init__(self, doc):
        self.doc = doc
        self.IncludeLinkedFiles = False
        self.fields = []

    def GetSchedulableFields(self):
        return [SchedulableField(n) for n in self.doc.schedulable_field_names]

    def AddField(self, field):
        self.fields.append(field.name)


class ViewScheduleExportOptions(object):
    pass


class ViewSchedule(Element):
    def __init__(self, doc, journal=False):
        Element.__init__(self, doc, "Material Takeoff", journal=journal)
        self.Definition = ScheduleDefinition(doc)

    @staticmethod
    def CreateMaterialTakeoff(doc, category_id):
        if not doc.tx_open:
            raise Exception("The document has no open transaction.")
        return ViewSchedule(doc, journal=True)

    def Export(self, folder, name, options):
        """Writes one row per model category: material name and category name."""
        lines = ["\t".join(self.Definition.fields)]
        for category in self.doc.Settings.Categories:
            if category.CategoryType == CategoryType.Model:
                material = category.Material
                lines.append("{}\t{}".format(material.Name if material else "", category.Name))
        with io.open(os.path.join(folder, name), "w", encoding="utf-8") as f:
            f.write(u"\n".join(lines))
        self.doc.exports.append(os.path.join(folder, name))


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------

class _TaskDialogShow(object):
    def __get__(self, instance, owner):
        if instance is None:
            def static_show(title, message, *args):
                World.current.task_dialogs.append((title, message))
                return TaskDialogResult.Ok
            return static_show

        def show():
            return World.current.task_dialog_result
        return show


class TaskDialog(object):
    Show = _TaskDialogShow()

    def __init__(self, title):
        self.Title = title
        self.links = []

    def AddCommandLink(self, link_id, text):
        self.links.append((link_id, text))


class RevitCommandId(object):
    @staticmethod
    def LookupPostableCommandId(command):
        return command


class UIApplication(object):
    def __init__(self, app=None):
        self.app = app

    def PostCommand(self, command_id):
        World.current.posted.append(str(command_id))

    @property
    def ActiveUIDocument(self):
        return World.current.uidoc


class Selection(object):
    def __init__(self):
        self.ids = []

    def GetElementIds(self):
        return list(self.ids)


class UIDocument(object):
    def __init__(self, doc):
        self.Document = doc
        self.Selection = Selection()
        self.Application = UIApplication()
        self.ActiveView = None


class RevitHost(object):
    """__revit__"""

    def __init__(self, uidoc, app):
        self.ActiveUIDocument = uidoc
        self.Application = app


# ---------------------------------------------------------------------------
# pyRevit
# ---------------------------------------------------------------------------

class Forms(object):
    def __init__(self):
        self.alerts = []      # [(title, message + sub message)]
        self.messages = []    # main message of each alert (without the sub message)
        self.options = []     # options (command links) of each alert, None = buttons
        self.answers = []     # answers for yes/no alerts and options, default True (= first option);
        #                       for options also False (dialog closed), an index or the option text
        self.choices = []     # answers for ask_for_one_item, default = default
        self.asked = []
        self.save_path = None

    def alert(self, msg, title=None, sub_msg=None, yes=False, no=False, options=None, exitscript=False,
              **kwargs):
        self.alerts.append((title, msg + ("\n" + sub_msg if sub_msg else "")))
        self.messages.append(msg)
        self.options.append(list(options) if options else None)
        if options:
            answer = self.answers.pop(0) if self.answers else True
            if answer is True:
                return options[0]
            if answer is False:
                return False
            if isinstance(answer, int):
                return options[answer]
            return answer
        answer = True
        if yes or no:
            answer = self.answers.pop(0) if self.answers else True
        if exitscript:
            raise SystemExit(0)
        return answer

    def ask_for_one_item(self, items, default=None, prompt=None, title=None, **kwargs):
        items = list(items)
        self.asked.append((items, default, title))
        if self.choices:
            return self.choices.pop(0)
        return default

    def save_file(self, **kwargs):
        return self.save_path


class Output(object):
    def print_md(self, text):
        print(text)

    def linkify(self, ids, title=None):
        """Records the link; returns its visible text (title)."""
        if isinstance(ids, ElementId):
            ids = [ids]
        World.current.links.append(([i.Value for i in ids], title))
        return title if title is not None else str([i.Value for i in ids])


class Logger(object):
    def _log(self, *args):
        print(" ".join(str(a) for a in args))

    error = warning = info = debug = _log


class PyRevitTransaction(object):
    """pyrevit.revit.Transaction: commits on exit and ignores the status."""

    def __init__(self, name=None, doc=None, **kwargs):
        self._tx = Transaction(doc or World.current.doc, name)

    def __enter__(self):
        self._tx.Start()
        return self._tx

    def __exit__(self, exc_type, exc, tb):
        if exc_type is not None:
            self._tx.RollBack()
            return False
        self._tx.Commit()
        return False


class HostApp(object):
    @property
    def doc(self):
        return World.current.doc

    @property
    def uiapp(self):
        return World.current.uidoc.Application


class Schema(object):
    def __init__(self, guid):
        self.guid = guid

    @staticmethod
    def Lookup(guid):
        return World.current.schemas.get(str(guid))


class SchemaBuilder(object):
    def __init__(self, guid):
        self.guid = guid

    def SetSchemaName(self, name):
        self.name = name

    def AddSimpleField(self, name, field_type):
        pass

    def Finish(self):
        schema = Schema(self.guid)
        World.current.schemas[str(self.guid)] = schema
        return schema


class _Indexer(object):
    def __init__(self, function):
        self.function = function

    def __getitem__(self, clr_type):
        return self.function


class Entity(object):
    def __init__(self, schema):
        self.schema = schema
        self.data = {}
        self.Set = _Indexer(lambda field, value: self.data.__setitem__(field, value))
        self.Get = _Indexer(lambda field: self.data.get(field))

    def IsValid(self):
        return True


class DataStorage(Element):
    def __init__(self, doc, journal=False):
        Element.__init__(self, doc, "DataStorage", journal=journal)
        self._entity = None

    @staticmethod
    def Create(doc):
        return DataStorage(doc, journal=True)

    def GetEntity(self, schema):
        if self._entity is not None and self._entity.schema is schema:
            return self._entity
        return None

    def SetEntity(self, entity):
        old = self._entity
        self.doc.record(lambda: setattr(self, "_entity", old))
        self._entity = entity


# ---------------------------------------------------------------------------
# World: one model + UI state, installed as fake modules
# ---------------------------------------------------------------------------

class World(object):
    current = None

    def __init__(self):
        World.current = self
        self.doc = Document()
        self.app = Application()
        self.doc.Application = self.app
        self.doc.vary_set = []
        self.doc.exports = []
        self.uidoc = UIDocument(self.doc)
        self.forms = Forms()
        self.posted = []
        self.links = []  # [(ids, text)] clickable links in the output window
        self.task_dialogs = []
        self.task_dialog_result = TaskDialogResult.Cancel
        self.stdout = ""
        self.exit_code = None
        self.categories = {}
        self.schemas = {}
        self.site = SiteLocation(self.doc)
        self.site.GeoCoordinateSystemId = ""
        self.doc.SiteLocation = self.site
        self.doc.project_base_point = BasePoint(self.doc)
        self.doc.project_base_point.SharedPosition = XYZ(0, 0, 0)
        position = types.SimpleNamespace(EastWest=-400000 / 0.3048, NorthSouth=-1200000 / 0.3048, Elevation=0.0)
        self.doc.ActiveProjectLocation = types.SimpleNamespace(GetProjectPosition=lambda xyz: position)

    # --- model building helpers ---
    def category(self, name, bic=None, **kwargs):
        category = Category(self.doc, name, bic=bic if bic is not None else getattr(BuiltInCategory, "OST_" + name),
                            **kwargs)
        self.doc.Settings.Categories.add(category)
        self.categories[name] = category
        return category

    def level(self, name, elevation, project_elevation=None):
        return Level(self.doc, name, elevation, elevation if project_elevation is None else project_elevation)

    def select(self, *elements):
        self.uidoc.Selection.ids = [e.Id for e in elements]

    def borrow(self, element, owner="colleague"):
        self.doc.IsWorkshared = True
        self.doc.checkout[element.Id.Value] = (CheckoutStatus.OwnedByOtherUser, owner)

    def fail_next_commit(self, text="Can't edit the element, it is owned by colleague", ids=(),
                         severity=None):
        self.doc.commit_failures.append([(severity or FailureSeverity.Error, text, list(ids))])

    def add_dependent(self, owner, element):
        """element belongs to owner (owner.GetDependentElements returns it)."""
        owner.dependent_ids.append(element.Id.Value)

    def refuse_on_commit(self, element, text="Can't edit the element, it is owned by colleague", report_ids=None):
        """Revit refuses every commit that changes this element (e.g. it was borrowed
        after the last reload, so the check before the transaction did not see it).
        report_ids: IDs in the Revit error, default the element itself."""
        ids = [element.Id.Value] if report_ids is None else list(report_ids)
        self.doc.refusals.append((element.Id.Value, text, ids))

    # --- fake modules ---
    def modules(self):
        db = types.ModuleType("Autodesk.Revit.DB")
        names = dict((k, v) for k, v in globals().items() if not k.startswith("_"))
        for key in ("World", "Forms", "Output", "Logger", "PyRevitTransaction", "HostApp", "RevitHost",
                    "UIDocument", "UIApplication", "Selection", "TaskDialog", "RevitCommandId",
                    "Schema", "SchemaBuilder", "Entity", "DataStorage", "shared_guid",
                    "io", "os", "runpy", "sys", "types", "redirect_stdout"):
            names.pop(key, None)
        db.__dict__.update(names)
        db.Architecture = types.SimpleNamespace(Stairs=Stairs, Room=Room)
        db.Mechanical = types.SimpleNamespace(Space=Space)
        db.__all__ = [k for k in db.__dict__ if not k.startswith("_")]

        ui = types.ModuleType("Autodesk.Revit.UI")
        for name in ("TaskDialog", "TaskDialogCommandLinkId", "TaskDialogCommonButtons", "TaskDialogResult",
                     "RevitCommandId", "PostableCommand", "UIApplication"):
            setattr(ui, name, globals()[name])
        ui.__all__ = [k for k in ui.__dict__ if not k.startswith("_")]

        storage = types.ModuleType("Autodesk.Revit.DB.ExtensibleStorage")
        for name in ("Schema", "SchemaBuilder", "Entity", "DataStorage"):
            setattr(storage, name, globals()[name])
        autodesk = types.ModuleType("Autodesk")
        revit_pkg = types.ModuleType("Autodesk.Revit")
        autodesk.Revit = revit_pkg
        revit_pkg.DB = db
        revit_pkg.UI = ui
        db.ExtensibleStorage = storage

        clr = types.ModuleType("clr")
        clr.AddReference = lambda *a: None
        clr.GetClrType = lambda t: t

        system = types.ModuleType("System")
        system.Guid = str
        system.String = str
        system.Enum = types.SimpleNamespace(ToObject=lambda t, v: EnumValue("IFCVersion", "IFC4X3"))
        generic = types.ModuleType("System.Collections.Generic")
        generic.List = list
        collections_mod = types.ModuleType("System.Collections")
        collections_mod.Generic = generic
        system.Collections = collections_mod

        world = self
        pyrevit = types.ModuleType("pyrevit")
        pyrevit.DB = db
        pyrevit.UI = ui
        pyrevit.forms = self.forms
        pyrevit.HOST_APP = HostApp()
        revit_ns = types.SimpleNamespace(
            doc=self.doc, uidoc=self.uidoc, Transaction=PyRevitTransaction, active_view=None,
            get_selection=lambda: None)
        pyrevit.revit = revit_ns

        def _exit(*args):
            raise SystemExit(0)
        pyrevit.script = types.SimpleNamespace(get_output=Output, get_logger=Logger, exit=_exit)

        return {
            "Autodesk": autodesk, "Autodesk.Revit": revit_pkg, "Autodesk.Revit.DB": db,
            "Autodesk.Revit.UI": ui, "Autodesk.Revit.DB.ExtensibleStorage": storage,
            "clr": clr, "System": system, "System.Collections": collections_mod,
            "System.Collections.Generic": generic, "pyrevit": pyrevit,
        }

    def run(self, script_path, lib_dir=None):
        """Run a button script like pyRevit does; returns the printed output."""
        saved_modules = dict((k, sys.modules.get(k)) for k in self.modules())
        sys.modules.update(self.modules())
        saved_path = list(sys.path)
        if lib_dir:
            sys.path.insert(0, lib_dir)
        buffer = io.StringIO()
        try:
            with redirect_stdout(buffer):
                try:
                    runpy.run_path(script_path, init_globals={"__revit__": RevitHost(self.uidoc, self.app)},
                                   run_name="__main__")
                except SystemExit as ex:
                    self.exit_code = ex.code
        finally:
            sys.path[:] = saved_path
            for key, module in saved_modules.items():
                if module is None:
                    sys.modules.pop(key, None)
                else:
                    sys.modules[key] = module
            self.stdout = buffer.getvalue()
        return self.stdout
