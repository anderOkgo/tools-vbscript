# Tests

VBScript has no unit test framework. This folder implements the approach
that works best for this kind of script: **golden-master / characterization
testing** with `cscript` + PowerShell as the runner.

## How to run it

```powershell
powershell -File tests\run-tests.ps1
```

It ends with exit code `0` if everything passes, `1` if anything fails. It does not modify anything inside
the repo: the fixtures are created in a temporary folder (`$env:TEMP`) that is deleted
at the end.

## Structure

```
tests/
  run-tests.ps1          runner: builds fixtures, calls each test, summarizes results
  predicate_test.vbs      self-contained test (does not depend on any real script)
  mirrors/                 copies of the logic of a real script that cannot be
                           tested by calling the script directly (see below
                           for the specific reason for each one)
    video_fallback_test.vbs
    wait_rename_test.vbs
```

## What each test checks

| Test | What it validates | How |
|---|---|---|
| Exclusion predicate | `ChangeExt.vbs`, `CopyScanFiles.vbs` and `CSFAviJpg.vbs` do not process files inside `C:\Windows` (and `CSFAviJpg.vbs` neither inside `Program Files`) | Table of test paths against the real logic, with an explicit expected result |
| `ChangeExt.vbs` - filters by extension | Only the files whose extension matches the requested one are renamed; the rest of the folder stays intact | Fixture with mixed `.jpg/.JPG/.txt/.md/.csv`, running the real `ChangeExt.vbs` (non-interactive mode, see below) |
| `ChangeExt.vbs` - typical case | When the folder already has only files with the requested extension, the result does not change | Fixture with only `.jpg`, running the real `ChangeExt.vbs` |
| `InventarioPC.vbs` - video fallback | If the primary WMI query returns nothing, `Win32_VideoController` is used as a fallback | Forces the "empty" scenario and verifies that the fallback fills in the data |
| `RenamerDinamico.vbs` - synchronous rename | The first `WshShell.Run` waits for the rename to finish before continuing (there is no longer a race condition) | Runs the real `Run` against a test file and confirms the result exists before continuing |
| `CambiarIcono.vbs` - command without pipe | The generated command chains `label` and `attrib` with `&`, not with `\|` | Text check on the real file |

## Why "golden-master" and not classic unit tests

These scripts are interactive (`InputBox`/`MsgBox`) and operate on the real file
system (they rename, copy, delete). There is no clean way to mock that in
VBScript. The alternative we use:

1. **Before touching a script**, the previous version is extracted from git
   (`git show HEAD:file.vbs`) — it is the only way to have a reliable "before",
   so it should be done *before* editing, not after.
2. A fixture is built (isolated test folder, with example files
   representative of the real case).
3. The old version is run against a copy of the fixture and the new one against another
   identical copy.
4. The result is compared against what is **explicitly expected** (not just
   old-vs-new): a blind diff only tells you that something changed, not whether the change is
   correct. This already happened once in this repo: the first version of the expectations table
   for the exclusion predicate gave "FAIL" because it assumed that
   `ChangeExt.vbs` and `CopyScanFiles.vbs` should also exclude `Program Files`,
   when in fact those two scripts never protected that folder (only
   `CSFAviJpg.vbs` does). The test caught the error in my assumption, not in the
   code.

## Non-interactive mode: testing the real script instead of a mirror

`ChangeExt.vbs`, `CopyScanFiles.vbs` and `CSFAviJpg.vbs` ask for their parameters with
`InputBox`, which opens a modal dialog and cannot be automated
reliably without resorting to `SendKeys` (precisely the fragile technique that was avoided in
`RenamerDinamico.vbs`). The solution, applied so far only in `ChangeExt.vbs`:
add a non-interactive shortcut to the real script.

```vbscript
If WScript.Arguments.Count >= 3 Then
    ext     = WScript.Arguments(0)
    new_ext = WScript.Arguments(1)
Else
    ext     = inputbox("Digite la extension ")
    new_ext = inputbox("Digite la nueva extension.")
End If
```

It is 100% backward compatible (without arguments, it behaves exactly as
before) and lets the test call `ChangeExt.vbs` directly, with no
intermediate copy to keep in sync. That is why `ChangeExt_regression.vbs` no longer exists.

`CopyScanFiles.vbs` and `CSFAviJpg.vbs` do not have this shortcut yet — they are only
covered by the exclusion predicate test (which checks the boolean
logic, not the full file copying). If they are touched often, it is
worth applying the same pattern to them.

## Why `video_fallback_test.vbs` and `wait_rename_test.vbs` are still mirrors

These two cases are not solved with the `WScript.Arguments` shortcut, for
different reasons in each one:

- **`InventarioPC.vbs`**: `videoInfo()` has no `InputBox` at all — the
  problem is not interactivity, it is that the primary WMI query
  (`Win32_DisplayConfiguration`) returns data on most machines
  (including the one used to test this), so there is no way to trigger
  the fallback branch (`Win32_VideoController`) by running the real script without
  control over what WMI returns. `video_fallback_test.vbs` isolates that branch
  and forces the "the primary query returned nothing" scenario.
- **`RenamerDinamico.vbs`**: even adding a shortcut for the 4 `InputBox` calls,
  the real script goes straight on to the Notepad + `SendKeys` block (which is
  not conditioned on how the data was obtained), and that is not safe to
  run automatically inside a test: it opens a real window and sends keys
  blindly. `wait_rename_test.vbs` tests in isolation only the line that was
  fixed (the `Run` with `wait=True`), without reaching that part.

**Cost of these two mirrors**: if `videoInfo()` is modified in
`InventarioPC.vbs` or the `Run` line in `RenamerDinamico.vbs`, the
corresponding mirror has to be updated by hand, or the test ends up validating old code
without warning.

## Adding a test for a new change

1. Extract the "before" with `git show HEAD:file.vbs > /tmp/before.vbs` **before**
   editing (or from the corresponding commit if it was already edited).
2. Write a minimal fixture that specifically triggers the case being
   fixed (there is no need to cover the whole script, only the part that changes).
3. If the script is interactive, first evaluate whether it is worth adding a
   `WScript.Arguments` shortcut (as in `ChangeExt.vbs`) to test the real
   file. If the script has later effects that are not safe to
   automate (windows, `SendKeys`, uncontrollable external dependencies
   such as WMI), isolate only the relevant part in a mirror inside
   `tests/mirrors/`.
4. Run the fixture against the "before" and against the "after", and write the
   expected result explicitly — do not assume that "different from the old one"
   already means "correct".
5. Add the test to `run-tests.ps1` following the pattern of the ones already there.
