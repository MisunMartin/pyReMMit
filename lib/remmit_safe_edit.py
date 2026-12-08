# -*- coding: utf-8 -*-
"""Safe model edits shared by the buttons of this extension.

pyRevit puts the extension's lib folder on sys.path. The module works in
IronPython 2.7 (pyRevit default engine) and in CPython 3 (tests). The Revit API
namespace (Autodesk.Revit.DB) is passed in as DB, so the logic can be tested
outside Revit with fake objects (see tests/).

Rules:
- success is reported only after Revit returned TransactionStatus.Committed,
- every element that was not changed is listed with its ID and the reason,
- existing non-empty values are overwritten only after one confirmation
  (overwrite all / fill only empty values / cancel),
- when Revit refuses the commit because of some of the edited elements (or of
  their dependent elements), the change is repeated once without them; if that
  fails too, nothing is changed,
- a level change must keep the absolute elevation of the element, otherwise
  the change of that element is rolled back.
"""
import re

FT_TO_MM = 304.8
ELEVATION_TOL_FT = 0.0001  # 0.03 mm
LINK_BATCH = 50      # IDs per clickable link (a pyRevit link is a URL, max. ~2000 characters)
LINK_BUDGET = 1000   # clickable IDs in the whole output of one run, more IDs are printed as text
LINK_RESERVE = 500   # more clickable IDs only for problem lines (NOT changed / NOT written, skipped, Revit errors)
SCAN_NOTICE = 500    # edited elements: a longer lookup of dependent elements prints its progress
PREVIEW_LINKS = 200  # clickable IDs in the list of planned overwrites before the question (own budget)
DIALOG_LINES = 5     # lines of a result dialog, the rest is in the output window
DIALOG_WIDTH = 160   # characters per dialog line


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
    """IDs separated by '; ' - can be pasted into Revit Manage > Select by ID."""
    return "; ".join(str(i) for i in ids)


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


class ProblemLine(str):
    """A report line about elements that were NOT changed / NOT written or
    about Revit errors. Printer keeps its IDs clickable also after the
    ordinary budget of links is used up (LINK_RESERVE)."""


def problem_lines(lines):
    return [ProblemLine(line) for line in lines]


def dialog_text(lines, limit=DIALOG_LINES, width=DIALOG_WIDTH):
    """Text for forms.alert / TaskDialog: at most `limit` lines of at most
    `width` characters. The full text belongs to the output window."""
    lines = list(lines)
    if len(lines) > limit:
        hidden = len(lines) - (limit - 1)
        lines = lines[:limit - 1] + ["... {} more lines - see the output window".format(hidden)]
    short = []
    for line in lines:
        if len(line) > width:
            line = line[:width - 3] + "..."
        short.append(line)
    return "\n".join(short)


_IDS_PATTERN = re.compile(r"IDs (\d+(?:; \d+)*)")


class Printer(object):
    """Prints report lines to the pyRevit output window. 'IDs 1; 2; 3' become
    clickable links (output.linkify) that select the elements in Revit, in
    batches of LINK_BATCH IDs; the text of a link stays the IDs separated by
    '; ' (can be copied to Select by ID).

    One Printer = one run of a button. At most `budget` IDs of the whole output
    are clickable, problem lines (ProblemLine: NOT changed / NOT written,
    skipped, Revit errors) may use `reserve` more. Further IDs are printed as
    text with their number (a link has about 600 characters of HTML plus
    about 10 per ID, thousands of links slow the window down). Without an output window, or
    when a link cannot be made, the IDs are printed as text. text(line) prints
    a line without links."""

    def __init__(self, output=None, DB=None, batch=LINK_BATCH, budget=LINK_BUDGET, reserve=LINK_RESERVE,
                 scope="output"):
        self.output = output
        self.DB = DB
        self.batch = batch
        self.budget = budget
        self.reserve = reserve
        self.scope = scope  # what the budget covers, named in the note on IDs printed as text
        self.used = 0  # clickable IDs printed so far

    def _available(self, problem):
        limit = self.budget + (self.reserve if problem else 0)
        return max(0, limit - self.used)

    def _links(self, match, problem):
        ids = [int(text) for text in match.group(1).split("; ")]
        count = min(len(ids), self._available(problem))
        clickable = ids[:count]
        rest = ids[count:]
        self.used += count
        if not clickable:
            return "IDs {} (as text - limit of clickable IDs in this {} reached)".format(ids_text(ids), self.scope)
        parts = []
        for start in range(0, len(clickable), self.batch):
            chunk = clickable[start:start + self.batch]
            title = ids_text(chunk)
            try:
                parts.append(self.output.linkify([self.DB.ElementId(i) for i in chunk], title))
            except Exception:
                parts.append(title)
        text = "IDs " + "; ".join(parts)
        if rest:
            text += "; {} (first {} IDs clickable, {} more as text)".format(ids_text(rest), len(clickable), len(rest))
        return text

    def format(self, line):
        if self.output is None or self.DB is None:
            return line
        problem = isinstance(line, ProblemLine)
        return _IDS_PATTERN.sub(lambda match: self._links(match, problem), line)

    def __call__(self, line):
        print(self.format(line))

    def text(self, line):
        """Print without links (e.g. views and annotations - not model elements)."""
        print(line)

    def with_budget(self, budget):
        """Printer for the same output with its own budget of clickable IDs and
        no reserve (e.g. the list of planned overwrites before the question)."""
        return Printer(self.output, self.DB, self.batch, budget, 0, "list")


# ---------------------------------------------------------------------------
# Transactions
# ---------------------------------------------------------------------------

class TxResult(object):
    """Outcome of run_transaction / run_with_retry."""

    def __init__(self, name):
        self.name = name
        self.status = None
        self.value = None
        self.exception = None
        self.errors = []     # [(text, [ids])] errors posted by Revit
        self.warnings = []   # [(text, [ids])] warnings posted by Revit
        self.first = None    # TxResult of the first attempt when this is the second attempt
        self.refused = {}    # {id: reason} edited elements left out of the second attempt
        self.dependent = []  # [(id, text)] reported elements that the command does not edit
        self.own_count = 0   # number of edited elements (run_with_retry)
        self.no_retry = None  # why there was no second attempt after a refused commit
        self.set_aside = None  # label of the elements left out of the second attempt (set_aside)
        self.aside_ids = []    # IDs of those set-aside elements (part of refused)
        self.narrow = None     # TxResult of a refused second attempt that kept the related elements
        self.widened = []      # IDs left out only after that narrower second attempt was refused

    @property
    def outcome(self):
        if self.exception is not None and tx_outcome(self.status) == "committed":
            return "failed"
        return tx_outcome(self.status)

    @property
    def committed(self):
        return self.outcome == "committed" and self.exception is None

    @property
    def all_refused(self):
        """The second attempt left out every edited element: committed, but nothing changed."""
        return self.first is not None and self.own_count > 0 and len(self.refused) >= self.own_count

    @property
    def rolled_back(self):
        return status_name(self.status) == "RolledBack"

    def error_lines(self, indent="  "):
        lines = []
        for text, ids in self.errors:
            lines.append("{}Revit error: {}{}".format(indent, text, " (IDs {})".format(ids_text(ids)) if ids else ""))
        return problem_lines(lines)

    def dependent_lines(self):
        if not self.dependent:
            return []
        lines = ["  Elements reported by Revit that this command does not edit (dependent elements, parents) - "
                 "check them:"]
        lines.extend(problem_lines(reason_lines(self.dependent, "    ")))
        return lines

    def _without(self):
        """What the second attempt left out, for the result texts."""
        others = len(self.refused) - len(self.aside_ids)
        parts = []
        if others:
            parts.append("the {} edited elements it reported or related to them".format(others))
        if self.set_aside:
            parts.append(self.set_aside)
        return " and without ".join(parts) or "the elements it reported"

    def narrow_lines(self):
        """The refused second attempt that kept the related edited elements (see run_with_retry)."""
        if self.narrow is None:
            return []
        lines = problem_lines([
            "  Second attempt that kept the related edited elements IDs {} (the edited type explains the error) "
            "- Revit refused it too, so they were left out as well:".format(ids_text(self.widened))])
        lines.extend(self.narrow.error_lines("    "))
        return lines

    def failure_lines(self):
        """Why nothing was changed. Empty list when the transaction was committed."""
        if self.committed:
            return []
        if self.outcome == "pending":
            lines = ["RESULT UNKNOWN: Revit has not finished '{}' (status Pending) and waits for a "
                     "decision in a Revit dialog. Check the model before you continue.".format(self.name)]
        elif self.first is not None:
            lines = ["NOTHING WAS CHANGED: Revit did not commit '{}' (status {}), not even in the second "
                     "attempt without {}.".format(self.name, status_name(self.status), self._without())]
        else:
            lines = ["NOTHING WAS CHANGED: Revit did not commit '{}' (status {}).".format(
                self.name, status_name(self.status))]
        if self.no_retry:
            lines.append(self.no_retry)
        lines.extend(self.error_lines())
        if self.exception is not None:
            lines.append("  Script error: {}".format(self.exception))
        if self.first is not None:
            lines.append("  First attempt - Revit errors:")
            lines.extend(self.first.error_lines("    "))
        lines.extend(self.narrow_lines())
        lines.extend(self.dependent_lines())
        return lines

    def retry_lines(self):
        """After a committed second attempt: what happened in the first one."""
        if not self.committed or self.first is None:
            return []
        others = len(self.refused) - len(self.aside_ids)
        if self.all_refused and self.set_aside and not others:
            lines = ["NOTHING WAS CHANGED: Revit refused the change and its error names no edited element; the "
                     "second attempt without {} had nothing else to save.".format(self.set_aside)]
        elif self.all_refused:
            lines = ["NOTHING WAS CHANGED: Revit refused the change because of all {} edited elements (listed as "
                     "NOT changed / NOT written); the second attempt without them had nothing to save.".format(
                         len(self.refused))]
        elif self.set_aside and not others:
            lines = ["SECOND ATTEMPT: Revit refused the first attempt and its error names no edited element; the "
                     "change was saved without {} (listed as NOT written).".format(self.set_aside)]
        elif self.set_aside:
            lines = ["SECOND ATTEMPT: Revit refused the first attempt; the change was saved without the {} edited "
                     "elements it reported or related to them and without {}, because an element in the error is "
                     "not related to any edited element (listed as NOT changed / NOT written).".format(
                         others, self.set_aside)]
        else:
            lines = ["SECOND ATTEMPT: Revit refused the first attempt; the change was saved without the {} edited "
                     "elements it reported or related to them (listed as NOT changed / NOT written).".format(
                         len(self.refused))]
        lines.append("  First attempt - Revit errors:")
        lines.extend(self.first.error_lines("    "))
        lines.extend(self.narrow_lines())
        lines.extend(self.dependent_lines())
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


NO_RETRY_NO_IDS = "NO SECOND ATTEMPT: the Revit error names no element, so the same change would fail again."
# at most DIALOG_WIDTH characters: the advice is shown in the result dialog
NO_RETRY_DEPENDENT = ("NO SECOND ATTEMPT: Revit names elements joined or attached to the selection - Reload Latest, "
                      "ask the colleague to relinquish them or deselect joined elements.")
NO_RETRY_DEPENDENT_MODEL = ("NO SECOND ATTEMPT: the Revit error names only elements this command does not edit - "
                            "Reload Latest or ask the colleague to relinquish them, then run again.")


def _element_id_of(value):
    """ID of an Element or of an ElementId; None for nothing / InvalidElementId."""
    if value is None:
        return None
    element_id = getattr(value, "Id", None)
    vid = id_value(element_id if element_id is not None else value)
    if vid in (None, -1):
        return None
    return vid


def parent_ids(element):
    """IDs of the elements that `element` belongs to, from its own properties
    (cheap, no search in the model): its type, host (FamilyInstance.Host,
    Opening.Host, Rebar.GetHostId...), super component (nested family), stair
    (StairsRun / StairsLanding.GetStairs), sketch owner (Sketch.OwnerId) and
    tagged elements (IndependentTag)."""
    getters = (
        lambda: [element.GetTypeId()],
        lambda: [getattr(element, "Host", None)],
        lambda: [element.GetHostId()],
        lambda: [getattr(element, "SuperComponent", None)],
        lambda: [element.GetStairs()],
        lambda: [getattr(element, "OwnerId", None)],
        lambda: list(element.GetTaggedLocalElementIds()),
        lambda: [getattr(element, "TaggedLocalElementId", None)],
    )
    ids = []
    for getter in getters:
        try:
            values = getter()
        except Exception:
            continue
        for value in values:
            vid = _element_id_of(value)
            if vid is not None and vid not in ids:
                ids.append(vid)
    return ids


def is_element_type(DB, element):
    cls = getattr(DB, "ElementType", None)
    try:
        return cls is not None and isinstance(element, cls)
    except Exception:
        return False


def is_model_element(DB, element):
    """False for an element that is not a model element: Project Information,
    project / site location, no category or a category that is not a model
    category. When it cannot be decided: True."""
    for name in ("ProjectInfo", "ProjectLocation", "SiteLocation"):
        cls = getattr(DB, name, None)
        try:
            if cls is not None and isinstance(element, cls):
                return False
        except Exception:
            pass
    try:
        category = element.Category
    except Exception:
        return True
    if category is None:
        return False
    try:
        return category.CategoryType == DB.CategoryType.Model
    except Exception:
        return True


def is_level(DB, element):
    cls = getattr(DB, "Level", None)
    try:
        return cls is not None and isinstance(element, cls)
    except Exception:
        return False


def edited_parts(DB, own, element, eid):
    """Edited elements that belong to the edited element eid (its
    GetDependentElements, e.g. the runs of a stair). None for a type, a level
    or another element that is not a model element: their dependent elements
    are all their instances / all elements on the level."""
    if is_element_type(DB, element) or is_level(DB, element) or not is_model_element(DB, element):
        return []
    try:
        children = element.GetDependentElements(None)
    except Exception:
        return []
    parts = []
    for child in children:
        cid = id_value(child)
        if cid in own and cid != eid and cid not in parts:
            parts.append(cid)
    return parts


def related_edited(DB, doc, own, reported_ids, progress=None, kept=None):
    """{reported id: [(edited id, relation)]} for elements in a Revit error that
    the command does not edit (own = {id: element} of the edited elements).

    Starts from the reported elements (there are few of them):
    - relation 'parent': the reported element is the parent of an edited
      element - its GetDependentElements contains the edited element (e.g. the
      stair of an edited stair run),
    - relation 'child': the reported element belongs to an edited element -
      its type, host, stair... (parent_ids, e.g. a door in an edited wall).
    When the type of the reported element is edited, the type explains the
    error: only the type is returned, the other related edited elements (host,
    hosted elements...) go to kept[reported id] (when kept is a dict).
    Only for a reported model element that neither relation explains, the
    dependent elements of the edited elements are searched (GetDependentElements
    of each edited element); with more than SCAN_NOTICE edited elements its
    progress goes to progress(line). Reported elements that are not in the
    local model or are not model elements (Project Information, location) are
    not searched for."""
    found = {}
    unresolved = []
    for rid in reported_ids:
        try:
            reported = doc.GetElement(DB.ElementId(rid))
        except Exception:
            reported = None
        if reported is None:
            continue
        related = []
        try:
            children = reported.GetDependentElements(None)
        except Exception:
            children = []
        for child in children:
            cid = id_value(child)
            if cid in own and cid != rid and (cid, "parent") not in related:
                related.append((cid, "parent"))
        for pid in parent_ids(reported):
            if pid in own and pid != rid and (pid, "child") not in related:
                related.append((pid, "child"))
        try:
            type_id = _element_id_of(reported.GetTypeId())
        except Exception:
            type_id = None
        if type_id is not None and (type_id, "child") in related:
            others = [item for item in related if item != (type_id, "child")]
            related = [(type_id, "child")]
            if others and kept is not None:
                kept[rid] = others
        if related:
            found[rid] = related
        elif is_model_element(DB, reported):
            unresolved.append(rid)
    if not unresolved:
        return found
    wanted = set(unresolved)
    notice = progress is not None and len(own) > SCAN_NOTICE
    if notice:
        progress("Looking up the dependent elements of {} edited elements (Revit error IDs {}) - this may take "
                 "a while...".format(len(own), ids_text(unresolved)))
    for done, eid in enumerate(sorted(own), 1):
        try:
            children = own[eid].GetDependentElements(None)
        except Exception:
            children = []
        for child in children:
            cid = id_value(child)
            if cid in wanted and cid != eid:
                found.setdefault(cid, []).append((eid, "child"))
        if notice and (done % 5000 == 0 or done == len(own)):
            progress("  ... {} of {} edited elements checked".format(done, len(own)))
    return found


def _relation_reason(relation, eid, text):
    if relation == "child":
        return "refused by Revit at commit - its dependent element IDs {}: {}".format(eid, text)
    return "refused by Revit at commit - it belongs to element IDs {}: {}".format(eid, text)


def _dependent_entries(reported, related, kept, widened, refused):
    """[(id, text)] of the reported elements that the command does not edit."""
    entries = []
    for eid, text in reported:
        owners = [oid for oid, relation in related.get(eid, []) if relation == "child"]
        members = [oid for oid, relation in related.get(eid, []) if relation == "parent"]
        parts = []
        if owners:
            parts.append("belongs to edited elements IDs {} (left out)".format(ids_text(owners)))
        if members:
            parts.append("edited elements IDs {} belong to it (left out)".format(ids_text(members)))
        others = [oid for oid, _relation in kept.get(eid, [])]
        later = [oid for oid in others if oid in widened]
        stayed = [oid for oid in others if oid not in refused]
        if later:
            parts.append("related edited elements IDs {} left out too - the second attempt that kept them was "
                         "refused as well".format(ids_text(later)))
        if stayed:
            parts.append("related edited elements IDs {} kept - the edited type explains the error".format(
                ids_text(stayed)))
        entries.append((eid, "{} - {}".format(text, "; ".join(parts) or "does not belong to any edited element")))
    return entries


def run_with_retry(DB, doc, name, attempt, own_elements, whole_model=False, set_aside=None, progress=None):
    """Run attempt(excluded) in a transaction; excluded = {id: reason} of the
    edited elements to leave out (empty in the first attempt). attempt must
    start from a clean state, it may be called more than once. own_elements =
    the elements that attempt may change.

    When Revit refuses the commit, the transaction is repeated ONCE (second
    attempt) without:
    - the edited elements that its errors name and their edited parts (their
      GetDependentElements, e.g. the runs of a named stair; not for a type,
      a level or a non-model element),
    - the edited elements related to the other elements it names (dependent or
      parent elements, see related_edited; looked up after the first attempt
      was rolled back, i.e. on the unchanged model),
    - set_aside = (label, {id: reason}): special edited elements (e.g. the
      project location) when an element in the errors is related to no edited
      element, or the errors name no edited element.
    All reported elements that the command does not edit are listed in
    TxResult.dependent. The second attempt runs also when no edited element is
    left (it saves nothing, all_refused). When the edited type explains an
    error and the second attempt is refused, it is repeated once more without
    the other related edited elements too (TxResult.narrow / widened), so the
    narrower choice never leaves the whole change unsaved.
    Without anything to leave out there is no second attempt and
    TxResult.no_retry says why (whole_model: the advice for buttons that do not
    work on a selection). There is no second attempt after a script error or a
    Pending status. If the second attempt fails too, nothing is changed.
    """
    first = run_transaction(DB, doc, name, lambda: attempt({}))
    if first.committed or first.exception is not None or first.outcome == "pending":
        return first
    own = {}
    for element in own_elements:
        own.setdefault(id_value(element.Id), element)
    refused = {}
    named = []     # [(id, Revit error)] edited elements in the errors (first error per element)
    reported = []  # [(id, Revit error)] elements in the errors that the command does not edit
    for text, ids in first.errors:
        for eid in ids:
            if eid in own:
                if eid not in refused:
                    refused[eid] = "refused by Revit at commit: {}".format(text)
                    named.append((eid, text))
            elif (eid, text) not in reported:
                reported.append((eid, text))
    # an edited element in the error: leave out also its edited parts (e.g. the runs of a named stair)
    notice = progress is not None and len(named) > SCAN_NOTICE
    if notice:
        progress("Looking up the edited parts of {} edited elements named by Revit - this may take a "
                 "while...".format(len(named)))
    for done, (eid, text) in enumerate(named, 1):
        for pid in edited_parts(DB, own, own[eid], eid):
            if pid not in refused:
                refused[pid] = _relation_reason("parent", eid, text)
        if notice and (done % 5000 == 0 or done == len(named)):
            progress("  ... {} of {} edited elements checked".format(done, len(named)))
    kept = {}
    related = related_edited(DB, doc, own, [eid for eid, _text in reported], progress, kept) if reported else {}
    unrelated = False
    for eid, text in reported:
        for oid, relation in related.get(eid, []):
            if oid not in refused:
                refused[oid] = _relation_reason(relation, eid, text)
        if not related.get(eid):
            unrelated = True
    aside_ids = []
    if set_aside is not None and (unrelated or not refused):
        _label, aside = set_aside
        for eid in sorted(aside):
            if eid in own and eid not in refused:
                refused[eid] = aside[eid]
                aside_ids.append(eid)
    first.own_count = len(own)
    if not refused:
        first.dependent = _dependent_entries(reported, related, kept, [], refused)
        if not reported:
            first.no_retry = NO_RETRY_NO_IDS
        elif whole_model:
            first.no_retry = NO_RETRY_DEPENDENT_MODEL
        else:
            first.no_retry = NO_RETRY_DEPENDENT
        return first
    second = run_transaction(DB, doc, name, lambda: attempt(dict(refused)))
    narrow = None
    widened = []
    if not second.committed and second.exception is None and second.outcome != "pending" and kept:
        wider = dict(refused)
        for eid, text in reported:
            for oid, relation in kept.get(eid, []):
                if oid not in wider:
                    wider[oid] = _relation_reason(relation, eid, text)
                    widened.append(oid)
        if widened:
            narrow = second
            refused = wider
            second = run_transaction(DB, doc, name, lambda: attempt(dict(refused)))
    dependent = _dependent_entries(reported, related, kept, widened, refused)
    first.dependent = dependent
    second.first = first
    second.refused = refused
    second.dependent = dependent
    second.own_count = len(own)
    second.set_aside = set_aside[0] if aside_ids else None
    second.aside_ids = aside_ids
    second.narrow = narrow
    second.widened = widened
    return second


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
        self.reset()

    def reset(self):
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
    before the transaction. When Revit refuses the commit because of some
    elements, the change is repeated once without them (run_with_retry; they
    are in tx_result.refused). Returns (tx_result or None when nothing to do,
    skipped). Results per element are in the steps; they are valid only if
    tx_result.committed.
    """
    skipped = []
    todo = []
    for element in elements:
        reason = edit_block_reason(DB, doc, element)
        if reason:
            skipped.append((id_value(element.Id), reason))
        else:
            todo.append(element)

    def attempt(excluded):
        for step in steps:
            step.reset()
        for element in todo:
            eid = id_value(element.Id)
            if eid in excluded:
                continue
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
    return run_with_retry(DB, doc, tx_name, attempt, todo), skipped


def level_report(kind, steps, tx, skipped, ignored=(), ignored_text="not selected type"):
    """(summary for a dialog - at most DIALOG_LINES lines, detail lines for the
    output window). ignored = IDs of selected elements of another kind."""
    summary = []
    details = []
    if tx is not None and not tx.committed:
        failure = tx.failure_lines()
        summary.append(failure[0])
        if tx.no_retry:
            summary.append(tx.no_retry)
        details.extend(failure)
    elif tx is None:
        summary.append("NOTHING WAS CHANGED: no selected {} can be edited.".format(kind))
    else:
        if tx.all_refused:
            summary.append("NOTHING WAS CHANGED: Revit refused all {} {} at commit.".format(len(tx.refused), kind))
            details.extend(tx.retry_lines())
        elif tx.first is not None:
            summary.append("SECOND ATTEMPT: Revit refused {} {} - they were left out, the others were saved.".format(
                len(tx.refused), kind))
            details.extend(tx.retry_lines())
        for step in ([] if tx.all_refused else steps):
            parts = ["{} changed".format(len(step.changed))]
            if step.unchanged:
                parts.append("{} already there".format(len(step.unchanged)))
            if step.failed:
                parts.append("{} could NOT be changed".format(len(step.failed)))
            if step.not_applicable:
                parts.append("{} have no {} (not changed)".format(len(step.not_applicable), step.label))
            summary.append("{} {} -> '{}': {}".format(kind, step.label, step.target.Name, ", ".join(parts)))
            if step.changed:
                details.append("{} changed to '{}': IDs {}".format(
                    step.label, step.target.Name, ids_text(step.changed)))
            if step.failed:
                details.append("{} NOT changed:".format(step.label))
                details.extend(problem_lines(reason_lines(step.failed)))
            if step.not_applicable:
                details.append("{} not applicable:".format(step.label))
                details.extend(reason_lines(step.not_applicable))
        if tx.refused:
            details.append("NOT changed - left out of the second attempt:")
            details.extend(problem_lines(reason_lines(sorted(tx.refused.items()))))
        details.extend(tx.warning_lines())
    not_edited = []
    if skipped:
        not_edited.append("{} skipped - cannot be edited".format(len(skipped)))
        details.append("Skipped, nothing changed on these elements:")
        details.extend(problem_lines(reason_lines(skipped)))
    ignored = list(ignored)
    if ignored:
        not_edited.append("{} selected elements ignored ({})".format(len(ignored), ignored_text))
        details.append("Selected elements ignored, nothing changed on them:")
        details.extend(reason_lines([(eid, ignored_text) for eid in ignored]))
    if not_edited:
        summary.append("Not edited: {}.".format(", ".join(not_edited)))
    if details:
        summary.append("IDs and reasons: see the output window.")
    return dialog_text(summary), details


# ---------------------------------------------------------------------------
# Parameter values (Assign Storey, Level Stair Runs)
# ---------------------------------------------------------------------------

OVERWRITE_ALL = "Overwrite all"
FILL_ONLY = "Fill only empty values, keep existing"
CANCEL = "Cancel - change nothing"
OVERWRITE_OPTIONS = [OVERWRITE_ALL, FILL_ONLY, CANCEL]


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
    def __init__(self, element, label, old, new, setter=None):
        self.element = element
        self.id = id_value(element.Id)
        self.label = label
        self.old = old or ""
        self.new = new or ""
        self.kind = classify_change(old, new)
        self.setter = setter  # setter() -> bool, instead of LookupParameter(param_name).Set(new)


class WritePlan(object):
    """Planned writes of one value (text parameter), with everything that is not written."""

    def __init__(self, param_name, headline=None):
        self.param_name = param_name
        # headline: not None = every change of this plan is shown in the main message of the
        # confirmation, above the list of changes (e.g. the GPS location); the text is a note to it
        self.headline = headline
        self.writes = []      # [Write] fill or overwrite
        self.unchanged = []   # ids with the same value already
        self.skipped = []     # [(id, reason)] not written, known before the transaction
        self.notes = []       # [(id, text)] reported, nothing written (e.g. empty source)
        self.kept = []        # [Write] existing values kept ('fill only' chosen)
        self.written = []     # [Write] after apply()
        self.failed = []      # [(id, reason)] after apply()

    def add(self, element, label, old, new, setter=None):
        write = Write(element, label, old, new, setter)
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

    def keep_existing(self):
        """'Fill only': existing values are kept, only empty values are written."""
        self.kept.extend(self.overwrites)
        self.writes = self.fills

    def apply(self, excluded=None):
        """Call inside an open transaction. Starts from a clean state (it runs
        again in a second attempt); excluded = {id: reason} is not written."""
        excluded = excluded or {}
        self.written = []
        self.failed = []
        for write in self.writes:
            if write.id in excluded:
                self.failed.append((write.id, excluded[write.id]))
                continue
            try:
                if write.setter is not None:
                    accepted = write.setter()
                else:
                    param = write.element.LookupParameter(self.param_name)
                    if param is None:
                        self.failed.append((write.id, "parameter not found"))
                        continue
                    accepted = param.Set(write.new)
                if accepted:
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


def execute_plans(DB, doc, plans, tx_name, choose, show=None, whole_model=False, set_aside=None):
    """Ask once before existing values are overwritten, then write all plans in
    one transaction (with a second attempt without the elements that Revit
    refused at commit, see run_with_retry).

    choose(message, details, options) -> chosen option (forms.alert with
    options=OVERWRITE_OPTIONS); anything else than OVERWRITE_ALL or FILL_ONLY
    cancels. show(line) prints the full list of overwrites before the question
    (a Printer: with its own budget of PREVIEW_LINKS clickable IDs) and the
    progress of a long lookup.
    whole_model: the button works on the whole model, not on a selection.
    set_aside: a plan whose writes are left out of the second attempt when
    Revit's error cannot be assigned to an edited element (see run_with_retry).
    Returns (tx_result or None when nothing to write, cancelled).
    """
    question = overwrite_question(plans)
    if question is not None:
        if show is not None:
            # own small budget of links: the list stays clickable after Cancel, the report keeps its budget
            preview = show.with_budget(PREVIEW_LINKS) if isinstance(show, Printer) else show
            preview("Planned overwrites (old -> new), rarest first:")
            for line in plan_preview_lines(plans):
                preview(line)
        answer = choose(question[0], question[1], list(OVERWRITE_OPTIONS))
        if answer == FILL_ONLY:
            for plan in plans:
                plan.keep_existing()
        elif answer != OVERWRITE_ALL:
            return None, True
    if not any(plan.writes for plan in plans):
        return None, False
    own_elements = [write.element for plan in plans for write in plan.writes]

    def attempt(excluded):
        for plan in plans:
            plan.apply(excluded)

    aside = None
    if set_aside is not None and set_aside.writes:
        reason = ("left out of the second attempt - the Revit error cannot be assigned to an edited element, "
                  "so {} was left out".format(set_aside.param_name))
        aside = (set_aside.param_name, dict((write.id, reason) for write in set_aside.writes))
    return run_with_retry(DB, doc, tx_name, attempt, own_elements, whole_model=whole_model, set_aside=aside,
                          progress=show), False


def plans_report_lines(plans, tx, cancelled):
    lines = []
    if cancelled:
        lines.append("CANCELLED: existing values were not confirmed for overwriting - nothing was changed.")
    elif tx is not None and not tx.committed:
        lines.extend(tx.failure_lines())
    elif tx is not None:
        lines.extend(tx.retry_lines())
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
    """Elements that were not updated: skipped before the transaction or NOT
    written in it. Notes and kept values are only reported ('Check')."""
    return sum(len(p.skipped) + len(p.failed) for p in plans)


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


def overwrite_combinations(plans):
    """[(param_name, old, new, [ids])] of all planned overwrites, rarest first
    (manual values are usually rare, so they are on top)."""
    combos = []
    for plan in plans:
        for old, new, ids in group_changes(plan.overwrites):
            combos.append((plan.param_name, old, new, ids))
    return sorted(combos, key=lambda combo: len(combo[3]))


def _short(value, width=60):
    if len(value) > width:
        return value[:width - 3] + "..."
    return value


def headline_lines(plans):
    """Changes of the plans with a headline (e.g. the GPS location) for the main
    message of the confirmation - never hidden in the list of changes."""
    lines = []
    for plan in plans:
        if plan.headline is None:
            continue
        for write in plan.writes:
            if write.kind == "overwrite":
                lines.append("{}: '{}' -> '{}' - Overwrite all changes it, Fill only keeps it.".format(
                    plan.param_name, write.old, write.new))
            else:
                lines.append("{}: not set -> '{}' - set with either write option.".format(plan.param_name, write.new))
            if plan.headline:
                lines.append("  " + plan.headline)
    return lines


def overwrite_question(plans, limit=12):
    """(message, details) of the one confirmation before existing values are
    overwritten, or None when nothing would be overwritten. The changes of
    plans with a headline are in the message, the others in the details."""
    combos = overwrite_combinations(plans)
    if not combos:
        return None
    total = sum(len(combo[3]) for combo in combos)
    old_values = len(set((combo[0], combo[1]) for combo in combos))
    message = headline_lines(plans)
    message.append("{} existing values will be OVERWRITTEN ({} different old values).".format(total, old_values))
    headline_names = set(plan.param_name for plan in plans if plan.headline is not None)
    listed = [combo for combo in combos if combo[0] not in headline_names]
    details = []
    if listed:
        details.append("Rarest first (manual values are usually at the top):")
    for name, old, new, ids in listed[:limit]:
        details.append("{}: '{}' -> '{}' ({}x)".format(name, _short(old), _short(new), len(ids)))
    if len(listed) > limit:
        details.append("... and {} more combinations - full list with IDs in the output window".format(
            len(listed) - limit))
    fills = sum(len(p.fills) for p in plans if p.headline is None)
    if fills:
        details.append("{} empty values will be filled with either write option.".format(fills))
    return "\n".join(message), "\n".join(details)


def plan_preview_lines(plans):
    """Full list of planned overwrites, rarest first (printed before the confirmation)."""
    return ["  {}: '{}' -> '{}' ({}x): IDs {}".format(name, old, new, len(ids), ids_text(ids))
            for name, old, new, ids in overwrite_combinations(plans)]


def plan_report_lines(plan, tx):
    """Lines for the output window after the transaction."""
    lines = []
    name = plan.param_name
    if tx is not None and tx.committed:
        written_over = [w for w in plan.written if w.kind == "overwrite"]
        lines.append("{}: {} written ({} empty filled, {} overwritten), {} already correct, "
                     "{} existing kept, {} NOT written, {} skipped".format(
                         name, len(plan.written), len(plan.written) - len(written_over),
                         len(written_over), len(plan.unchanged), len(plan.kept), len(plan.failed),
                         len(plan.skipped)))
        if written_over:
            lines.append("  Overwritten values (old -> new):")
            for old, new, ids in group_changes(written_over):
                lines.append("    '{}' -> '{}': IDs {}".format(old, new, ids_text(ids)))
        if plan.failed:
            lines.append("  NOT written:")
            lines.extend(problem_lines(reason_lines(plan.failed, "    ")))
    elif tx is None:
        lines.append("{}: nothing written ({} already correct, {} existing kept, {} skipped)".format(
            name, len(plan.unchanged), len(plan.kept), len(plan.skipped)))
    else:
        lines.append("{}: NOTHING written - the transaction was not committed ({} values planned).".format(
            name, len(plan.writes)))
    if plan.skipped:
        lines.append("  Skipped (not written):")
        lines.extend(problem_lines(reason_lines(plan.skipped, "    ")))
    checks = list(plan.notes)
    for write in plan.kept:
        checks.append((write.id, "existing value kept: '{}' (not changed to '{}')".format(write.old, write.new)))
    if checks:
        lines.append("  Check:")
        lines.extend(reason_lines(checks, "    "))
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


def _binding_of(bindings, definition):
    if definition is None:
        return None
    try:
        return bindings.get_Item(definition)
    except Exception:
        return None


def find_binding(DB, doc, definition):
    """Existing binding of a parameter definition, looked up BEFORE Insert
    (BindingMap.Insert of a bound parameter posts an error, and the error rolls
    back the whole transaction).

    Returns (key, binding, conflict):
    - key: the definition to use for ReInsert / Insert,
    - binding: the existing binding, None when the parameter is not bound yet,
    - conflict: text when another parameter with the same name is bound
      (other GUID or a project parameter) - then nothing may be changed.
    Lookup: get_Item(definition), then the shared parameter with the same GUID
    (SharedParameterElement), then the names of all bound parameters.
    """
    bindings = doc.ParameterBindings
    binding = _binding_of(bindings, definition)
    if binding is not None:
        return definition, binding, None
    guid = getattr(definition, "GUID", None)
    if guid is not None:
        try:
            shared = DB.SharedParameterElement.Lookup(doc, guid)
        except Exception:
            shared = None
        if shared is not None:
            internal = shared.GetDefinition()
            binding = _binding_of(bindings, internal)
            if binding is not None:
                return internal, binding, None
    iterator = bindings.ForwardIterator()
    while iterator.MoveNext():
        key = iterator.Key
        if key is not None and key.Name == definition.Name:
            return None, None, ("another parameter named '{}' is already bound (other GUID or a project "
                                "parameter)".format(definition.Name))
    return definition, None, None
