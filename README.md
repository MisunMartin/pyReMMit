# pyReMMit

pyRevit extension for Revit 2024–2026 (IronPython 2.7 engine, scripts without a shebang).

## Safe model edits

The buttons that change the model use the shared library `lib/remmit_safe_edit.py`:

- success is reported only after Revit returned `TransactionStatus.Committed`; otherwise the output says
  `NOTHING WAS CHANGED` with the reason reported by Revit,
- elements that cannot be changed (borrowed by another user, changed or deleted in the central model, member of
  a group, read-only parameter) are listed with their ID and the reason; the other elements are changed,
- existing (manual) values are overwritten only after one confirmation that lists `old -> new`;
  "No" = nothing is changed,
- Change Level changes all level constraints of one element in one SubTransaction and checks afterwards that the
  element kept its absolute elevation (`Level.ProjectElevation` + offset, and the bounding box); otherwise the
  element is rolled back and reported.

## Automated tests (no Revit needed)

In a terminal in the repository root (CPython 3.8 or newer):

```
python -B -m unittest discover -s tests -v
```

The tests run the real button scripts against a fake Revit API (`tests/fake_revit.py`): failed commit, borrowed
element, element in a group, refused value, level with Elevation Base = Survey Point and more. The environment
variable `BUTTONS_ROOT=<folder>` runs the same tests against another copy of the extension (e.g. older code).

## Manual test in Revit

Always on a **copy of a model** (Save As to a test folder; for a workshared model Detach from Central, or a new
test central model with two local copies under different user names – Options → General → Username).
After a code change run pyRevit → Reload first.

### IFC Shared Parameters keeps existing categories and values (PY-01)

1. Manage → Project Parameters → `IfcName` → Edit: add a category that is not in the script's list and has an
   element in the model (e.g. Structural Rebar or Parts), and remove one category of the script's list (e.g. Doors).
2. On an element of the added category set `IfcName` = `TEST`.
3. Run **IFC Shared Parameters → Instance Parameters**.
4. Expected: output `UPDATED instance parameter: IfcName - added categories: Doors; all N existing categories kept`;
   in Project Parameters `IfcName` still has the added category and the element still has `IfcName` = `TEST`.
5. A parameter bound as a type parameter instead of an instance parameter is not changed: output `NOT CHANGED '…'`.

### Change Level uses Project Elevation (PY-02)

1. Prepare two levels with a different Elevation Base: level type 1 = Survey Point, level type 2 = Project Base
   Point (Type Properties → Elevation Base), with the Survey Point at an elevation ≠ 0.
2. Select a floor on level 1 with Height Offset From Level = 500 mm and note its Elevation at Top (or place a
   Spot Elevation).
3. Run **Floors Level** and choose level 2.
4. Expected: the level list is sorted by the real elevation (highest first); the floor has Level = level 2, the
   offset changed by the difference of the level elevations and Elevation at Top / Spot Elevation is the same as
   before; dialog `1 floors: Level changed to '…'`.
5. Repeat with Ceilings, Roofs, Walls (also "Change top constraint") and Stairs (also "Change Top Level").

### An element that would move or is refused by Revit is rolled back (PY-05)

1. Select different elements at once: a plain wall, a wall with Attach Top/Base to a roof or floor, a stair with
   Multistory Top Level, an element whose base is attached to another element.
2. Run the matching **… Level** button.
3. Expected: no element moved vertically (Spot Elevation before and after). Elements listed under
   `… NOT changed:` (reason e.g. `geometry would move by … mm - element rolled back` or
   `Revit did not accept the new offset - element rolled back`) keep their original level and offset – also their
   other (top) constraint is unchanged.

### Report only after the commit, borrowed elements and groups (PY-04)

1. **Group:** put a floor into a model group; select it (Tab) together with a free floor and run **Floors Level**.
   Expected: the free floor is changed, the floor in the group is not and the output lists it:
   `member of group ID … (1): IDs …`; dialog `1 floors skipped - cannot be edited (see output)`.
2. **Borrowed element (workshared):** in local copy B change a wall (the element gets borrowed) and do not
   synchronize. In local copy A select it and run **Walls Level**. Expected: `borrowed by another user (<user B>)`
   with the ID; the wall is not changed.
3. **Assign Storey / Level Stair Runs:** a borrowed element, or an element in a group whose parameter does not have
   "Values can vary by group instance", is listed under `Skipped (not written):` with the ID and the reason.

### Nothing is skipped or overwritten silently (PY-07)

1. **Assign Storey:** on one wall set `IfcSpatialContainer` = `IFCSITE` manually. Select it with other walls (also
   one without a level, if there is one) and run the button.
   Expected: one dialog `1 existing values will be OVERWRITTEN: IfcSpatialContainer: 'IFCSITE' -> '…' (1x)`.
   **No** → output `CANCELLED … nothing was changed`, the value stays `IFCSITE`. Run again and **Yes** → output
   `Overwritten values (old -> new): 'IFCSITE' -> '…': IDs …` and the list of skipped elements with the reason.
2. **Level Stair Runs & Landings:** the same with a manual value on a stair run; a stair without Base Level and
   components without the parameter are listed in the output with the ID and the reason.
