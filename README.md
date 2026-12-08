# pyReMMit

pyRevit extension for Revit 2024–2026 (IronPython 2.7 engine, scripts without a shebang).

## Safe model edits

The buttons that change the model use the shared library `lib/remmit_safe_edit.py`:

- success is reported only after Revit returned `TransactionStatus.Committed`; otherwise the output says
  `NOTHING WAS CHANGED` with the reason reported by Revit,
- elements that cannot be changed according to the check before writing (borrowed by another user, changed or
  deleted in the central model, member of a group, read-only parameter) are not written and are listed with their
  ID and the reason,
- Revit may refuse the batch only when it is saved (commit), e.g. an element was borrowed by a colleague after the
  last Reload Latest (the check before writing uses the locally cached status). Then nothing is changed and the button
  repeats the change once, automatically, without the elements that Revit reported in the error (`SECOND ATTEMPT`). So
  the other elements are changed only in the second attempt; the left-out elements are listed with their ID and the
  Revit error (`refused by Revit at commit: …`). The changed parts of a reported changed element are left out too (its
  `GetDependentElements`, e.g. a selected door in a selected wall: `… - it belongs to element IDs <wall>`); not for a
  type, a level or a non-model element, all instances of the type or all elements on the level would drop out.
  Elements in the error that the button does not change are listed separately (`dependent elements, parents`). For
  each of them the button checks both directions: it belongs to a changed element – its type, host (a door in a wall),
  stair (a run), nested family, sketch owner or the element of a tag (`refused by Revit at commit - its dependent
  element IDs …`) – or a changed element belongs to it – `GetDependentElements` of the reported element, e.g. a
  changed run of a reported stair (`… - it belongs to element IDs …`). The second attempt leaves out such related
  changed elements too. When the type of the reported element is changed (the type change regenerated the element),
  only the type is left out; the host of the element and the elements hosted in it are written (`related edited
  elements IDs … kept - the edited type explains the error`). If Revit refuses that second attempt too, it is repeated
  once more without them (`Second attempt that kept the related edited elements IDs … - Revit refused it too, so they
  were left out as well:`); there is still one Undo step. The lookup starts from the reported elements (there are few
  of them), after the first attempt was rolled back, on the unchanged model. Only a model element that neither
  direction explains is searched for among the dependent elements of all changed elements; with more than 500 changed
  elements the output prints the progress (`Looking up the dependent elements of N edited elements …`, `… N of N
  edited elements checked`; with more than 500 reported changed elements `Looking up the edited parts of N edited
  elements named by Revit …`). Elements of the error that are not in the local model, and elements that are not model
  elements (Project Information, project location, an element without a category or with a non-model category), are
  not looked up (they stay listed). If the error names neither a changed nor a related element, there is no second
  attempt and the output says so (`NO SECOND ATTEMPT: …`) with advice: for buttons that work on the selection `Revit
  names elements joined or attached to the selection - Reload Latest, ask the colleague to relinquish them or deselect
  joined elements.` (joined geometry, a wall attached to a roof…), for buttons that work on the whole model (Level
  Stair Runs & Landings) `Reload Latest or ask the colleague to relinquish them, then run again`. If Revit refuses all
  changed elements, the second attempt saves nothing (`NOTHING WAS CHANGED: Revit refused the change because of all N
  edited elements`). If the second attempt fails too, nothing is changed (`NOTHING WAS CHANGED`),
- existing (manual) values are overwritten only after one confirmation with three options: `Overwrite all`,
  `Fill only empty values, keep existing` (only empty values are filled; the kept values are listed under `Check:`
  with their ID) and `Cancel - change nothing`. The dialog shows the changes rarest first (manual values are at the
  top) and the number of different old values; the full list with IDs is printed before the question,
- the result dialog has at most 5 lines, the details are in the output window. IDs in the output are clickable
  (they select the elements in Revit, 50 per link) and separated by `; ` – they can be copied to Manage → Select
  by ID. At most 1000 IDs of one run of a button are clickable; lines about problems (`NOT written`, `NOT changed`,
  skipped elements, Revit errors, `dependent elements`) may have 500 more, so they stay clickable also after a long
  list of overwrites. Further IDs are printed as text with their number (`first N IDs clickable, M more as text`,
  or `as text - limit of clickable IDs in this output reached`). The list of planned overwrites before the
  question (`Planned overwrites (old -> new), rarest first:`) has its own 200 clickable IDs, further IDs are text
  (`as text - limit of clickable IDs in this list reached`); it stays clickable also after `Cancel` and does not
  reduce the budget of the output,
- Change Level changes all level constraints of one element in one SubTransaction and checks afterwards that the
  element kept its absolute elevation (`Level.ProjectElevation` + offset, and the bounding box); otherwise the
  element is rolled back and reported. Selected elements of another kind (e.g. walls for Floors Level) are listed
  with their ID as `not floors`.

### Known limitations of the second attempt

- Non-model elements that depend on a changed element (room and space tags, dimensions, a stair path) are not
  looked up: they are listed under `dependent elements, parents` with `does not belong to any edited element`, and
  there is no second attempt (`NO SECOND ATTEMPT`). Element tags (IndependentTag) are related to the tagged element.
- The advice for buttons that work on the selection always says `joined or attached to the selection`, also when
  Revit names another unrelated element. Reload Latest or asking the colleague to relinquish the elements helps
  in that case too.
- When Revit refuses a changed host when saving (a wall, a ceiling, a toposolid), its changed parts (doors,
  windows, curtain panels, light fixtures, hosted elements) are not written either; each is listed with its ID and
  the reason `it belongs to element IDs …`. For a refused changed level or type, the elements on the level and
  the instances of the type are not left out.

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
6. The existing binding is looked up before writing (also by the GUID of the shared parameter), so a bound
   parameter is only extended (ReInsert), never inserted again. A project parameter or another shared parameter
   with the same name is not changed: output `NOT CHANGED '…': another parameter named '…' is already bound …`.

### Change Level uses Project Elevation (PY-02)

1. Prepare two levels with a different Elevation Base: level type 1 = Survey Point, level type 2 = Project Base
   Point (Type Properties → Elevation Base), with the Survey Point at an elevation ≠ 0.
2. Select a floor on level 1 with Height Offset From Level = 500 mm and note its Elevation at Top (or place a
   Spot Elevation).
3. Run **Floors Level** and choose level 2.
4. Expected: the level list is sorted by the real elevation (highest first); the floor has Level = level 2, the
   offset changed by the difference of the level elevations and Elevation at Top / Spot Elevation is the same as
   before; dialog `floors Level -> '…': 1 changed`.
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
   `member of group ID … (1): IDs …`; dialog `Not edited: 1 skipped - cannot be edited.`
2. **Borrowed element (workshared):** in local copy B change a wall (the element gets borrowed) and do not
   synchronize. In local copy A select it and run **Walls Level**. Expected: `borrowed by another user (<user B>)`
   with the ID; the wall is not changed.
3. **Assign Storey / Level Stair Runs:** a borrowed element, or an element in a group whose parameter does not have
   "Values can vary by group instance", is listed under `Skipped (not written):` with the ID and the reason.

### Nothing is skipped or overwritten silently (PY-07)

1. **Assign Storey:** on one wall set `IfcSpatialContainer` = `IFCSITE` manually. Select it with other walls (also
   one without a level, if there is one) and run the button.
   Expected: one dialog `1 existing values will be OVERWRITTEN (1 different old values).` with the line
   `IfcSpatialContainer: 'IFCSITE' -> '…' (1x)` and three options.
   **Cancel - change nothing** → output `CANCELLED … nothing was changed`, the value stays `IFCSITE`.
   **Fill only empty values, keep existing** → empty values are filled, `IFCSITE` stays and is listed under
   `Check:` as `existing value kept: 'IFCSITE' (not changed to '…') (1): IDs …`.
   **Overwrite all** → output `Overwritten values (old -> new): 'IFCSITE' -> '…': IDs …` and the list of skipped
   elements with the reason.
2. **Level Stair Runs & Landings:** the same with a manual value on a stair run; a stair without Base Level and
   components without the parameter are listed in the output with the ID and the reason.

### Second attempt and clickable IDs

1. **Second attempt (workshared, two local copies A and B):** in copy B change wall 2 (it gets borrowed) and
   Synchronize with Central without relinquishing borrowed elements. In copy A, **without Reload Latest**, select
   walls 1 and 2 and run **Walls Level**. Expected: wall 1 is changed. Wall 2 is either listed under
   `NOT changed - left out of the second attempt:` with `refused by Revit at commit: …` and the dialog starts with
   `SECOND ATTEMPT` (Revit refused it only when saving), or under `Skipped …` with `borrowed by another user (…)`
   (the check before writing found it). In both cases wall 2 is unchanged. You can try the same with
   **Assign Storey** (wall 2 is listed under `NOT written:`).
2. **Result dialog:** the dialog after Change Level has at most 5 lines; ID lists are only in the output window.
3. **Clickable IDs:** click an ID in the output (e.g. under `Overwritten values` or `Selected elements ignored`) –
   Revit selects the elements. Copy the link text to Manage → Select by ID – the elements are found.
4. **Selected elements of another kind:** select a floor and a wall and run **Floors Level**. Expected: output
   `Selected elements ignored, nothing changed on them:` / `not floors (1): IDs <wall>`.
5. **Dependent element (workshared, copies A and B):** in copy B change a run of stair 1 (only the run gets
   borrowed, not the stair) and Synchronize without relinquishing. In copy A, **without Reload Latest**, select
   stairs 1 and 2 and run **Stairs Level**. Expected: stair 2 is changed; stair 1 is listed under
   `NOT changed - left out of the second attempt:` with `its dependent element IDs <run>`, the dialog starts with
   `SECOND ATTEMPT`. If Revit names the stair itself in the error, it is listed with `refused by Revit at commit: …`.
   Try the same with a door in a wall (borrowed door, **Walls Level**). If Revit names only an element that is not
   related to the selected ones (e.g. a wall joined to a selected one), the dialog says `NO SECOND ATTEMPT: Revit
   names elements joined or attached to the selection - Reload Latest, ask the colleague to relinquish them or
   deselect joined elements.` and nothing is changed (see step 9).
6. **Many IDs:** with more than 1000 overwritten elements (e.g. **Assign Storey** with **Overwrite all** on many
   walls) the list `Planned overwrites (old -> new), rarest first:` before the question has 200 clickable IDs, the
   others are text (`… in this list reached`). After writing, the rest of the output has at most 1000 more
   clickable IDs, the others are text (`first N IDs clickable, M more as text` or `as text - limit of clickable IDs
   in this output reached`); the output window stays responsive. If a borrowed element is
   among them, its line under `Skipped (not written):` or `NOT written:` still has clickable IDs.
7. **Reported stair (Level Stair Runs & Landings, copies A and B):** in copy B change stair 1 itself (not a run)
   and Synchronize without relinquishing. In copy A, without Reload Latest, run **Level Stair Runs & Landings**
   (the runs have a value other than the level, so they are changed). Expected: if Revit names the stair in the
   error, the runs and landings of stair 1 are listed under `NOT written:` with `it belongs to element IDs <stair>`,
   the stair is listed under `dependent elements, parents` with `edited elements IDs … belong to it (left out)`,
   the other stairs are written and the output has the line `SECOND ATTEMPT: Revit refused the first attempt …`
   (the button has no result dialog). If Revit names an element that is not related to the stairs, the output has
   the line `NO SECOND ATTEMPT: … Reload Latest or ask the colleague to relinquish them, then run again` (not
   `deselect`).
8. **Long lookup (large model, if it happens):** when Revit names, with more than 500 changed elements, a model
   element that is not a type, host, stair or parent of the changed elements, the output prints `Looking up the
   dependent elements of N edited elements …` and `… N of N edited elements checked` before the second attempt;
   note how long it takes.
9. **Joined element with a selection button (copies A and B):** join wall 1 with wall 3 (Join Geometry). In copy B
   change wall 3 and Synchronize without relinquishing. In copy A, without Reload Latest, select walls 1 and 2 and
   run **Walls Level**. Expected, if Revit names only wall 3: the dialog `NO SECOND ATTEMPT: Revit names elements
   joined or attached to the selection - Reload Latest, ask the colleague to relinquish them or deselect joined
   elements.`, nothing is changed; wall 3 is listed in the output with its ID.
10. **Clickable list after Cancel (Assign Storey):** set `IfcSpatialContainer` manually on two walls, select them,
    run the button and choose **Cancel - change nothing**. Expected: the IDs in `Planned overwrites (old -> new),
    rarest first:` are clickable (they select the elements), the values stay.
11. **Selected door in a selected wall (Assign Storey, copies A and B, if it happens):** in copy B change wall 1
    and Synchronize without relinquishing. In copy A, without Reload Latest, select wall 1, its door and wall 2
    (with values to change) and run **Assign Storey**. Expected, if Revit names wall 1: wall 1 is listed under `NOT
    written:` with `refused by Revit at commit: …`, its door with `it belongs to element IDs <wall 1>`, wall 2 is
    written and the output has the line `SECOND ATTEMPT: Revit refused the first attempt …` (the button has no
    result dialog).
