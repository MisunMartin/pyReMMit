# -*- coding: utf-8 -*-
"""Safe model edits shared by the buttons of this extension.

pyRevit puts the extension's lib folder on sys.path. The module works in
IronPython 2.7 (pyRevit default engine) and in CPython 3 (tests). The Revit API
namespace (Autodesk.Revit.DB) is passed in as DB, so the logic can be tested
outside Revit with fake objects (see tests/).

Rules:
- success is reported only after Revit returned TransactionStatus.Committed,
- every element that was not changed is listed with its ID and the reason,
- existing non-empty values are overwritten only after one confirmation,
- a level change must keep the absolute elevation of the element, otherwise
  the change of that element is rolled back.
"""

FT_TO_MM = 304.8
ELEVATION_TOL_FT = 0.0001  # 0.03 mm


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

def id_value(element_id):
    """Integer value of an ElementId (Revit 2024+: .Value)."""
    if element_id is None:
        return None
    value = getattr(element_id, "Value", None)
    if value is None:
        value = getattr(element_id, "IntegerValue", None)
    return value


def ids_text(ids):
    return ", ".join(str(i) for i in ids)


def status_name(status):
    if status is None:
        return "Unknown"
    return str(status)


def tx_outcome(status):
    """'committed', 'pending' (Revit waits for the user, result unknown) or 'failed'."""
    name = status_name(status)
    if name == "Committed":
        return "committed"
    if name == "Pending":
        return "pending"
    return "failed"


def group_by_reason(items):
    """[(id, reason)] -> [(reason, [ids])] in order of first appearance."""
    order = []
    groups = {}
    for eid, reason in items:
        if reason not in groups:
            groups[reason] = []
            order.append(reason)
        groups[reason].append(eid)
    return [(reason, groups[reason]) for reason in order]


def reason_lines(items, indent="  "):
    """[(id, reason)] -> printable lines, one per reason with all IDs."""
    lines = []
    for reason, ids in group_by_reason(items):
        lines.append("{}{} ({}): IDs {}".format(indent, reason, len(ids), ids_text(ids)))
    return lines


# ---------------------------------------------------------------------------
# Transactions
# ---------------------------------------------------------------------------

class TxResult(object):
    """Outcome of run_transaction."""

    def __init__(self, name):
        self.name = name
        self.status = None
        self.value = None
        self.exception = None
        self.errors = []    # [(text, [ids])] errors posted by Revit
        self.warnings = []  # [(text, [ids])] warnings posted by Revit

    @property
    def outcome(self):
        if self.exception is not None and tx_outcome(self.status) == "committed":
            return "failed"
        return tx_outcome(self.status)

    @property
    def committed(self):
        return self.outcome == "committed" and self.exception is None

    @property
    def rolled_back(self):
        return status_name(self.status) == "RolledBack"

    def failure_lines(self):
        """Why nothing was changed. Empty list when the transaction was committed."""
        if self.committed:
            return []
        if self.outcome == "pending":
            lines = ["RESULT UNKNOWN: Revit has not finished '{}' (status Pending) and waits for a "
                     "decision in a Revit dialog. Check the model before you continue.".format(self.name)]
        else:
            lines = ["NOTHING WAS CHANGED: Revit did not commit '{}' (status {}).".format(
                self.name, status_name(self.status))]
        for text, ids in self.errors:
            lines.append("  Revit error: {}{}".format(text, " (IDs {})".format(ids_text(ids)) if ids else ""))
        if self.exception is not None:
            lines.append("  Script error: {}".format(self.exception))
        return lines

    def warning_lines(self):
        lines = []
        for text, ids in self.warnings:
            lines.append("  Revit warning: {}{}".format(text, " (IDs {})".format(ids_text(ids)) if ids else ""))
        return lines


def make_failure_collector(DB):
    """IFailuresPreprocessor that records Revit failures. Errors roll the
    transaction back (no Revit dialog such as 'Ungroup'); warnings stay visible."""

    class FailureCollector(DB.IFailuresPreprocessor):
        def __init__(self):
            self.errors = []
            self.warnings = []

        def PreprocessFailures(self, accessor):
            has_error = False
            for message in accessor.GetFailureMessages():
                try:
                    severity = message.GetSeverity()
                    text = message.GetDescriptionText()
                    ids = [id_value(i) for i in message.GetFailingElementIds()]
                except Exception as ex:
                    severity, text, ids = None, "unreadable Revit failure ({})".format(ex), []
                if severity == DB.FailureSeverity.Warning:
                    self.warnings.append((text, ids))
                else:
                    self.errors.append((text, ids))
                    has_error = True
            if has_error:
                return DB.FailureProcessingResult.ProceedWithRollBack
            return DB.FailureProcessingResult.Continue

    return FailureCollector()


def run_transaction(DB, doc, name, action, temporary=False):
    """Run action() in a Transaction and return TxResult.

    temporary=True: the transaction is always rolled back (the model stays
    unchanged), e.g. for an export that needs temporary elements.
    """
    result = TxResult(name)
    collector = make_failure_collector(DB)
    t = DB.Transaction(doc, name)
    try:
        t.Start()
        options = t.GetFailureHandlingOptions()
        options.SetFailuresPreprocessor(collector)
        options.SetClearAfterRollback(True)
        t.SetFailureHandlingOptions(options)
        try:
            result.value = action()
        except Exception as ex:
            result.exception = ex
        if result.exception is not None or temporary:
            t.RollBack()
            result.status = t.GetStatus()
        else:
            result.status = t.Commit()
    except Exception as ex:
        if result.exception is None:
            result.exception = ex
        try:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
        except Exception:
            pass
        try:
            result.status = t.GetStatus()
        except Exception:
            result.status = None
    finally:
        result.errors = list(collector.errors)
        result.warnings = list(collector.warnings)
        try:
            t.Dispose()
        except Exception:
            pass
    return result


# ---------------------------------------------------------------------------
# Can the element be changed?
# ---------------------------------------------------------------------------

def edit_block_reason(DB, doc, element, param=None):
    """Reason why the element (or its parameter) cannot be changed now, None = can try.

    The worksharing status is the locally cached one; the final check is the
    commit of the transaction (TxResult).
    """
    if element is None:
        return "element not found"
    if getattr(doc, "IsWorkshared", False):
        try:
            status = DB.WorksharingUtils.GetCheckoutStatus(doc, element.Id)
            if status == DB.CheckoutStatus.OwnedByOtherUser:
                owner = ""
                try:
                    owner = DB.WorksharingUtils.GetWorksharingTooltipInfo(doc, element.Id).Owner
                except Exception:
                    owner = ""
                return "borrowed by another user" + (" ({})".format(owner) if owner else "")
            updates = DB.WorksharingUtils.GetModelUpdatesStatus(doc, element.Id)
            if updates == DB.ModelUpdatesStatus.UpdatedInCentral:
                return "changed in the central model - Reload Latest first"
            if updates == DB.ModelUpdatesStatus.DeletedInCentral:
                return "deleted in the central model - Reload Latest first"
        except Exception as ex:
            return "worksharing status could not be read ({})".format(ex)
    group_id = getattr(element, "GroupId", None)
    if group_id is not None and id_value(group_id) not in (None, -1):
        varies = False
        if param is not None:
            varies = bool(getattr(param.Definition, "VariesAcrossGroups", False))
        if not varies:
            return "member of group ID {}".format(id_value(group_id))
    if param is not None and param.IsReadOnly:
        return "parameter is read-only"
    return None


# ---------------------------------------------------------------------------
# Levels (Change Level buttons)
# ---------------------------------------------------------------------------

def offset_for_level(old_level_elevation, old_offset, new_level_elevation):
    """Offset from the new level that keeps the absolute elevation.
    Use Level.ProjectElevation for both levels (same origin for every level,
    unlike Level.Elevation, which depends on the Elevation Base of the level type)."""
    return old_level_elevation + old_offset - new_level_elevation


def sort_levels(levels):
    """Highest first, by ProjectElevation."""
    return sorted(levels, key=lambda lvl: lvl.ProjectElevation, reverse=True)


def level_of(DB, doc, element, level_bip):
    """(level, None) or (None, reason)."""
    param = element.get_Parameter(level_bip)
    if param is None:
        return None, "parameter {} not found".format(level_bip)
    level_id = param.AsElementId()
    if level_id is None or id_value(level_id) == -1:
        return None, "no level set"
    level = doc.GetElement(level_id)
    if level is None:
        return None, "level ID {} not found".format(id_value(level_id))
    return level, None


def _z_range(element):
    try:
        box = element.get_BoundingBox(None)
    except Exception:
        return None
    if box is None:
        return None
    return (box.Min.Z, box.Max.Z)


def _level_moved_reason(DB, doc, element, step, old_abs, tol):
    now_level, reason = level_of(DB, doc, element, step.level_bip)
    if now_level is None or id_value(now_level.Id) != id_value(step.target.Id):
        return "level was not changed ({})".format(reason or "other level")
    now_abs = now_level.ProjectElevation + element.get_Parameter(step.offset_bip).AsDouble()
    if abs(now_abs - old_abs) > tol:
        return "element would move by {:.1f} mm".format((now_abs - old_abs) * FT_TO_MM)
    return None


def _geometry_moved_reason(element, z_before, tol):
    z_after = _z_range(element)
    if z_before is not None and z_after is not None:
        dz = max(abs(z_after[0] - z_before[0]), abs(z_after[1] - z_before[1]))
        if dz > tol:
            return "geometry would move by {:.1f} mm".format(dz * FT_TO_MM)
    return None


class LevelStep(object):
    """One level constraint to change: base (required) or top (optional)."""

    def __init__(self, label, level_bip, offset_bip, target, required=True):
        self.label = label
        self.level_bip = level_bip
        self.offset_bip = offset_bip
        self.target = target
        self.required = required
        self.changed = []         # ids
        self.unchanged = []       # ids already on target
        self.not_applicable = []  # (id, reason)
        self.failed = []          # (id, reason)


def change_element_levels(DB, doc, element, steps, tol=ELEVATION_TOL_FT):
    """Inside an open Transaction: move the level constraints (steps) of one
    element to their target levels and compensate the offsets, so the element
    stays where it is.

    All changes of the element run in ONE SubTransaction, which is rolled back
    as a whole when Revit refuses a value, an error occurs or the element would
    move (absolute elevation from Level.ProjectElevation + offset, and the
    bounding box). Returns a list of (step, outcome, reason); outcome is
    'changed', 'unchanged', 'not_applicable' or 'failed'.
    """
    results = []
    planned = []  # (step, old absolute elevation, new offset)
    blocking = None  # reason why nothing may be changed on this element
    for step in steps:
        current, reason = level_of(DB, doc, element, step.level_bip)
        if current is None:
            if step.required:
                results.append((step, "failed", reason))
                blocking = blocking or "{}: {}".format(step.label, reason)
            else:
                results.append((step, "not_applicable", reason))
            continue
        if id_value(current.Id) == id_value(step.target.Id):
            results.append((step, "unchanged", None))
            continue
        offset_param = element.get_Parameter(step.offset_bip)
        if offset_param is None:
            reason = "parameter {} not found".format(step.offset_bip)
            results.append((step, "failed", reason))
            blocking = blocking or "{}: {}".format(step.label, reason)
            continue
        old_offset = offset_param.AsDouble()
        new_offset = offset_for_level(current.ProjectElevation, old_offset, step.target.ProjectElevation)
        planned.append((step, current.ProjectElevation + old_offset, new_offset))

    if blocking is not None:
        for step, _old_abs, _new_offset in planned:
            results.append((step, "failed", "not changed - " + blocking))
        return results
    if not planned:
        return results

    z_before = _z_range(element)
    sub = DB.SubTransaction(doc)
    sub.Start()
    failed_step = None
    reason = None
    try:
        for step, _old_abs, new_offset in planned:
            if not element.get_Parameter(step.level_bip).Set(step.target.Id):
                failed_step, reason = step, "Revit did not accept the new level"
                break
            if not element.get_Parameter(step.offset_bip).Set(new_offset):
                failed_step, reason = step, "Revit did not accept the new offset"
                break
        if reason is None:
            doc.Regenerate()
            for step, old_abs, _new_offset in planned:
                reason = _level_moved_reason(DB, doc, element, step, old_abs, tol)
                if reason is not None:
                    failed_step = step
                    break
        if reason is None:
            reason = _geometry_moved_reason(element, z_before, tol)
    except Exception as ex:
        reason = "error: {}".format(ex)

    if reason is None:
        try:
            status = sub.Commit()
            if tx_outcome(status) != "committed":
                reason = "sub-transaction not committed (status {})".format(status_name(status))
        except Exception as ex:
            reason = "sub-transaction not committed: {}".format(ex)
    if reason is None:
        for step, _old_abs, _new_offset in planned:
            results.append((step, "changed", None))
        return results

    try:
        if sub.HasStarted() and not sub.HasEnded():
            sub.RollBack()
    except Exception as ex:
        reason += " (rollback failed: {})".format(ex)
    if failed_step is not None and len(planned) > 1:
        reason = "{}: {}".format(failed_step.label, reason)
    for step, _old_abs, _new_offset in planned:
        results.append((step, "failed", reason + " - element rolled back"))
    return results


def change_levels(DB, doc, elements, steps, tx_name):
    """Change level constraints of elements (one SubTransaction per element).

    Elements that cannot be edited (borrowed, member of a group...) are skipped
    before the transaction. Returns (tx_result or None when nothing to do, skipped).
    Results per element are in the steps; they are valid only if tx_result.committed.
    """
    skipped = []
    todo = []
    for element in elements:
        reason = edit_block_reason(DB, doc, element)
        if reason:
            skipped.append((id_value(element.Id), reason))
        else:
            todo.append(element)

    def work():
        for element in todo:
            eid = id_value(element.Id)
            for step, outcome, reason in change_element_levels(DB, doc, element, steps):
                if outcome == "changed":
                    step.changed.append(eid)
                elif outcome == "unchanged":
                    step.unchanged.append(eid)
                elif outcome == "not_applicable":
                    step.not_applicable.append((eid, reason))
                else:
                    step.failed.append((eid, reason))

    if not todo:
        return None, skipped
    return run_transaction(DB, doc, tx_name, work), skipped


def level_report(kind, steps, tx, skipped, ignored_count=0, ignored_text="not selected type"):
    """(summary for a dialog, detail lines for the output window)."""
    summary = []
    details = []
    if tx is not None and not tx.committed:
        summary.extend(tx.failure_lines())
        details.extend(tx.failure_lines())
    elif tx is None:
        summary.append("NOTHING WAS CHANGED: no selected {} can be edited.".format(kind))
    else:
        for step in steps:
            summary.append("{} {}: {} changed to '{}'".format(
                len(step.changed), kind, step.label, step.target.Name))
            if step.unchanged:
                summary.append("{} {} already had {} '{}'".format(
                    len(step.unchanged), kind, step.label, step.target.Name))
            if step.failed:
                summary.append("{} {}: {} could NOT be changed (see output)".format(
                    len(step.failed), kind, step.label))
            if step.not_applicable:
                summary.append("{} {} have no {} level constraint - not changed".format(
                    len(step.not_applicable), kind, step.label))
            if step.changed:
                details.append("{} changed to '{}': IDs {}".format(
                    step.label, step.target.Name, ids_text(step.changed)))
            if step.failed:
                details.append("{} NOT changed:".format(step.label))
                details.extend(reason_lines(step.failed))
            if step.not_applicable:
                details.append("{} not applicable:".format(step.label))
                details.extend(reason_lines(step.not_applicable))
        details.extend(tx.warning_lines())
    if skipped:
        summary.append("{} {} skipped - cannot be edited (see output)".format(len(skipped), kind))
        details.append("Skipped, nothing changed on these elements:")
        details.extend(reason_lines(skipped))
    if ignored_count:
        summary.append("{} selected elements ignored ({})".format(ignored_count, ignored_text))
    return "\n".join(summary), details


# ---------------------------------------------------------------------------
# Parameter values (Assign Storey, Level Stair Runs)
# ---------------------------------------------------------------------------

def classify_change(old, new):
    """'same', 'fill' (empty -> value) or 'overwrite' (existing value -> other value)."""
    old = old or ""
    new = new or ""
    if old == new:
        return "same"
    if old == "":
        return "fill"
    return "overwrite"


class Write(object):
    def __init__(self, element, label, old, new):
        self.element = element
        self.id = id_value(element.Id)
        self.label = label
        self.old = old or ""
        self.new = new or ""
        self.kind = classify_change(old, new)


class WritePlan(object):
    """Planned writes of one text parameter, with everything that is not written."""

    def __init__(self, param_name):
        self.param_name = param_name
        self.writes = []      # [Write] fill or overwrite
        self.unchanged = []   # ids with the same value already
        self.skipped = []     # [(id, reason)] not written, known before the transaction
        self.notes = []       # [(id, text)] reported, nothing written (e.g. empty source)
        self.written = []     # [Write] after apply()
        self.failed = []      # [(id, reason)] after apply()

    def add(self, element, label, old, new):
        write = Write(element, label, old, new)
        if write.kind == "same":
            self.unchanged.append(write.id)
        else:
            self.writes.append(write)

    def skip(self, eid, reason):
        self.skipped.append((eid, reason))

    def note(self, eid, text):
        self.notes.append((eid, text))

    @property
    def overwrites(self):
        return [w for w in self.writes if w.kind == "overwrite"]

    @property
    def fills(self):
        return [w for w in self.writes if w.kind == "fill"]

    def apply(self):
        """Call inside an open transaction."""
        for write in self.writes:
            try:
                param = write.element.LookupParameter(self.param_name)
                if param is None:
                    self.failed.append((write.id, "parameter not found"))
                elif param.Set(write.new):
                    self.written.append(write)
                else:
                    self.failed.append((write.id, "Revit did not accept the value"))
            except Exception as ex:
                self.failed.append((write.id, "error: {}".format(ex)))


def plan_value(DB, doc, plan, element, label, param, new):
    """Add one planned write to the plan, or skip it with the reason."""
    eid = id_value(element.Id)
    if param is None:
        plan.skip(eid, "no {} parameter".format(plan.param_name))
        return
    old = param.AsString() or ""
    if classify_change(old, new) != "same":
        reason = edit_block_reason(DB, doc, element, param)
        if reason:
            plan.skip(eid, reason)
            return
    plan.add(element, label, old, new)


def execute_plans(DB, doc, plans, tx_name, confirm, show=None):
    """Confirm overwrites once, then write all plans in one transaction.

    confirm(text) -> bool; show(line) prints the full list of overwrites before
    the question. Returns (tx_result or None when nothing to write, cancelled).
    """
    question = overwrite_question(plans)
    if question is not None:
        if show is not None:
            show("Planned overwrites (old -> new):")
            for line in plan_preview_lines(plans):
                show(line)
        if not confirm(question):
            return None, True
    if not any(plan.writes for plan in plans):
        return None, False

    def work():
        for plan in plans:
            plan.apply()

    return run_transaction(DB, doc, tx_name, work), False


def plans_report_lines(plans, tx, cancelled):
    lines = []
    if cancelled:
        lines.append("CANCELLED: existing values were not confirmed for overwriting - nothing was changed.")
    elif tx is not None and not tx.committed:
        lines.extend(tx.failure_lines())
    for plan in plans:
        lines.extend(plan_report_lines(plan, None if cancelled else tx))
    if tx is not None and tx.committed:
        lines.extend(tx.warning_lines())
    return lines


def plans_ok(plans, tx, cancelled):
    """True when the transaction committed (or there was nothing to write)."""
    if cancelled:
        return False
    return tx is None or tx.committed


def plans_problem_count(plans):
    """Elements that were not updated or need a check."""
    return sum(len(p.skipped) + len(p.failed) + len(p.notes) for p in plans)


def group_changes(writes):
    """[Write] -> [(old, new, [ids])], most frequent first."""
    order = []
    groups = {}
    for write in writes:
        key = (write.old, write.new)
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(write.id)
    keys = sorted(order, key=lambda k: -len(groups[k]))
    return [(k[0], k[1], groups[k]) for k in keys]


def overwrite_question(plans, limit=12):
    """Text of one confirmation before existing values are overwritten, or None."""
    total = sum(len(p.overwrites) for p in plans)
    if not total:
        return None
    lines = ["{} existing values will be OVERWRITTEN:".format(total)]
    shown = 0
    for plan in plans:
        for old, new, ids in group_changes(plan.overwrites):
            if shown < limit:
                lines.append("  {}: '{}' -> '{}' ({}x)".format(plan.param_name, old, new, len(ids)))
            shown += 1
    if shown > limit:
        lines.append("  ... and {} more combinations (full list in the output window)".format(shown - limit))
    fills = sum(len(p.fills) for p in plans)
    if fills:
        lines.append("{} empty values will be filled.".format(fills))
    lines.append("")
    lines.append("Overwrite? (No = cancel, nothing is changed)")
    return "\n".join(lines)


def plan_preview_lines(plans):
    """Full list of planned overwrites (printed before the confirmation)."""
    lines = []
    for plan in plans:
        for old, new, ids in group_changes(plan.overwrites):
            lines.append("  {}: '{}' -> '{}': IDs {}".format(plan.param_name, old, new, ids_text(ids)))
    return lines


def plan_report_lines(plan, tx):
    """Lines for the output window after the transaction."""
    lines = []
    name = plan.param_name
    if tx is not None and tx.committed:
        written_over = [w for w in plan.written if w.kind == "overwrite"]
        lines.append("{}: {} written ({} empty filled, {} overwritten), {} already correct, "
                     "{} NOT written, {} skipped".format(
                         name, len(plan.written), len(plan.written) - len(written_over),
                         len(written_over), len(plan.unchanged), len(plan.failed), len(plan.skipped)))
        if written_over:
            lines.append("  Overwritten values (old -> new):")
            for old, new, ids in group_changes(written_over):
                lines.append("    '{}' -> '{}': IDs {}".format(old, new, ids_text(ids)))
        if plan.failed:
            lines.append("  NOT written:")
            lines.extend(reason_lines(plan.failed, "    "))
    elif tx is None:
        lines.append("{}: nothing written ({} already correct, {} skipped)".format(
            name, len(plan.unchanged), len(plan.skipped)))
    else:
        lines.append("{}: NOTHING written - the transaction was not committed ({} values planned).".format(
            name, len(plan.writes)))
    if plan.skipped:
        lines.append("  Skipped (not written):")
        lines.extend(reason_lines(plan.skipped, "    "))
    if plan.notes:
        lines.append("  Check:")
        lines.extend(reason_lines(plan.notes, "    "))
    return lines


# ---------------------------------------------------------------------------
# Parameter bindings (IFC Shared Parameters)
# ---------------------------------------------------------------------------

def plan_binding(existing_kind, wanted_kind, existing_ids, target_ids):
    """Decide how to bind a parameter. Categories are never removed.

    existing_kind: None (not bound), 'instance' or 'type'.
    Returns (action, added_ids); action is 'insert', 'reinsert' (existing plus
    added categories), 'keep' or 'kind_conflict' (bound as the other kind - not
    changed, changing it would drop the values).
    """
    if existing_kind is None:
        return "insert", list(target_ids)
    if existing_kind != wanted_kind:
        return "kind_conflict", []
    existing = set(existing_ids)
    added = [i for i in target_ids if i not in existing]
    if not added:
        return "keep", []
    return "reinsert", added
