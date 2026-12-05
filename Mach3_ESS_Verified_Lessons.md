# Mach3 and Ethernet SmoothStepper: verified lessons learned

**Revision 0.2 | 2026-12-05 | Living technical reference**

## 1. Purpose and scope

A hardware-tested record of CNC macro development, troubleshooting and measurement practices, intended for human developers and AI coding assistants. Findings are installation-specific unless independently reproduced. This is not an official Mach3 or Warp9 manual. Personal identifiers, network hostnames and profile names are omitted for eventual public sharing.

Status vocabulary: **Verified** = successful test on this installation; **Observed** = recorded behavior; **Hypothesis** = explanation not established; **Pending** = not fully tested; **Superseded** = replaced approach. User reports are distinguished from source inspection and recorded output.

## 2. Reference environment

- Windows 10 22H2; Mach3 R3.043.062; Warp9 Ethernet SmoothStepper (ESS). ESS plugin version not recorded.
- Custom PCB CNC mill, SFU1605 ball screws (5 mm lead), 200 full steps/revolution, 16 microsteps/full step, 16,256 steps/inch. Nominal command increment: 0.00006152 inch; not a guarantee of physical accuracy.
- X backlash compensation initially 0.001 inch, speed 2%; Y and Z compensation zero. NPN normally-open 3D touch probe. AutoLevellerAE 0.9.3.
- Intended work: 0.007-inch traces, 0.027-inch holes, SSOP packages; overall finished-board dimensional error objective 0.001 inch. Repeatability prioritized over throughput.

## 3. Mach3 macro development

### MC-001 — Procedure structure and MDI invocation [Verified / hypothesis]

M130 ran in the editor but had MDI invocation problems (operator report). M131 and M150 subsequently ran from MDI. Working M151 source uses this structure:

```vb
Function BacklashTest()
    ' Procedure body
End Function
Call BacklashTest()
```

Preserve known working invocation structure when troubleshooting. The evidence does not prove that `Sub Main` is universally unsupported or that procedure type alone caused M130's failure. Change one variable at a time.

### MC-002 — Replace() compatibility [Observed failure; verified workaround]

M151 v0.1 reported line 23, "sub or function not defined." The filename expression used nested `Replace()` calls. v0.1a substituted explicit date/time components and completed all 14 readings. This strongly implicates `Replace()` on this installation; it is not a universal compatibility claim.

Working filename timestamp expression (from v0.1a):

```vb
CStr(Year(Now)) & Right("0" & CStr(Month(Now)), 2) & Right("0" & CStr(Day(Now)), 2) & "_" & Right("0" & CStr(Hour(Now)), 2) & Right("0" & CStr(Minute(Now)), 2) & Right("0" & CStr(Second(Now)), 2)
```

Use the expression as part of a filename assignment. Do not assume all modern VBScript/VBA functions exist in Mach3's scripting engine.

### MC-003 — Motion completion with ESS [Verified in limited test; pending generalization]

M151 v0.1a and v0.2 completed their short X moves using `Code`, `Sleep(500)`, polling `IsMoving()` and `GetOEMDRO(800)`, a 15-second timeout, then a 200-ms settling delay and final DRO check. Target tolerance was 0.00015 inch. M131's earlier immediate polling was a timing concern; a fixed delay alone is not proof of completion.

M150 v0.1 diagnostic output showed `IsMoving: 1` while reporting work DROs. Operator noted that Mach3 can report execution activity during file loading. Do not label this flag as a physical motion sensor. DRO agreement is not independent position feedback. The M151 timeout exits the script; it does not issue a hardware stop. Keep emergency stop accessible and verify machine state after any timeout.

### MC-004 — Absolute targets and modal state [Verified in M151]

M151 uses absolute targets (`G90 G1 X... F1`) rather than incremental moves to avoid leaving G91 active on cancellation. Operator confirms inch mode, G69, clear travel and disabled tools before starting. The macro checks X work DRO near zero; it does not independently verify all those preconditions. It leaves G90 and changes feed rate. Do not assume modal state is restored. Decimal formatting and locale compatibility remain untested.

### MC-005 — Interactive data collection [Verified]

M151 v0.1a uses InputBox for signed indicator readings, numeric validation and cancellation. v0.2 uses MsgBox OK/Cancel after each move, logs position before the prompt and leaves measurement fields blank with `PHOTO_PENDING`. A canceled step can therefore appear in the CSV without a photo. Both versions use FileSystemObject and timestamped filenames; CreateTextFile(path, False) prevents overwrite but a same-second name collision would fail. Append and close each row to preserve partial results. Compensation ON/OFF is operator-entered metadata, not a queried setting.

## 4. File-only macro deployment

### DEP-001 — PowerShell approval comparison [Verified by operator]

Installer v0.1 used `-cne 'INSTALL'`, so lowercase input silently skipped installation. v0.1a changed to `-ne 'INSTALL'`; operator confirmed success. Use case-insensitive comparison when case is not meaningful, and report rejected input clearly.

### DEP-002 — File.Replace null argument [Verified workaround]

v0.2 repeatedly failed with `Exception calling "Replace" with "3" argument(s): "The path is not of a legal form."` The log showed redundant backups on successive retries. Source used `[System.IO.File]::Replace($temp,$target,$null)`.

v0.2a used:

```powershell
[System.IO.File]::Replace($temp,$target,([System.Management.Automation.Language.NullString]::Value))
```

The 2026-12-04 17:22:29 log confirms backup verification, destination verification and inbox removal after the change. Inner installation errors now halt the installer instead of retrying indefinitely; that failure path has not been deliberately retested. Outer watcher errors can still be retried.

### DEP-003 — Live replacement and network inbox [Verified in limited use]

v0.3 accepts names matching `^M[0-9]+\.m1s$`, removes the Mach3-closed requirement, stages files in the destination directory, verifies SHA-256, backs up changed targets, skips identical files, verifies destination and removes unchanged inbox copies. Operator reported installation and subsequently ran corrected M151 versions successfully. No general guarantee about macro caching or replacement during execution. Filename validation is not code review. The five-second file-age check is not a complete transfer lock.

Use an explicitly reviewed submission to authorize installation only. **Never execute a macro, initiate motion or activate a tool without separate explicit operator approval.** The installer has no machine-control commands and cannot detect idle state. Submit only when Mach3 is idle, never during a running macro or program. Keep backups and logs; verify destination profile before use.

## 5. Measurement and calibration

### CAL-001 — Backlash configuration [Observed]

Operator reports restarting Mach3 is necessary for the backlash setting change to take effect in this setup. Re-establish the same approach direction and zero after restart. Do not reuse a pre-restart reference photograph. ESS debounce changes also reportedly require restart; exact debounce units and effect remain to be verified.

### CAL-002 — M151 reversal sequence [Verified]

Inches, F1 (1 inch/minute), preloaded indicator, X+ approach, zero work DRO and indicator. Absolute X targets:

`-.001, -.002, -.003, -.005, -.010, -.009, -.008, -.007, -.005, 0, +.001, +.002, +.001, 0`

Direction reversals occur at steps 1, 6 and 13. In this mounting, positive indicator displacement corresponds to negative X travel; expected indicator = negative target X. Indicator error = actual indicator minus expected indicator. Ensure sufficient travel on both sides of zero and clear machine travel before approval.

### CAL-003 — Photographic indicator reading [Observed; accuracy pending]

Use a zero reference and one numbered photograph per stopped move. Include full dial and pivot, keep camera perpendicular, avoid glare and distinguish needle from shadow. Calibrate local graduation spacing for each image rather than using one pixels-per-inch scale. Use correct scale direction (red scale positive in this setup). Retain original CSV and photos; store derived readings separately as `PHOTO_ESTIMATE`. The initial estimates contained sign and interpolation errors that were revised. The completed estimates were manually interpolated, not validated automated subpixel metrology. A 0.001-inch dial cannot be assumed accurate to 0.0001 inch merely because the photo has sufficient pixels.

### CAL-004 — Initial comparison [Observed; hypothesis]

2026-12-04: M151 manual ON test (0.001-inch compensation) and photographic OFF test each completed 14 steps. Maximum absolute indicator errors were 0.0010 and 0.0007 inch respectively. Final indicator errors were 0 and -0.0003 inch. OFF initial negative travel averaged -0.00050 inch error; return positive travel averaged about +0.00029 inch. The approximately 0.00079-inch directional difference suggests effective backlash but is not a confirmed mechanical measurement. Different reading methods confound comparison. Do not optimize compensation based on these two runs alone.

Backlash is normally bounded directional lost motion, unlike accumulated lost steps. Test repeated reversals and return to zero; a single closed path does not establish repeatability. Independent geometry, probing and tool-offset errors may compound. Double-sided drilling can double certain offset errors.

### CAL-005 — M152 cumulative X-axis repeatability [Verified under test conditions]

2026-12-05: M152 v0.1 commanded absolute X targets -0.050, +0.050 and 0 inch at F1 for 500 cycles. Operator confirmed backlash compensation ON at 0.001 inch. Starting reference: X-negative approach to zero, preloaded indicator, zero work DRO; no re-zeroing or setting changes during the run (operator report). The macro requires operator confirmation of inch mode, G90, G69, idle machine, disabled tools and clear travel; it does not independently verify these conditions.

The sequence comprises 1,500 commanded moves, 1,000 direction reversals within the repeated sequence and 100 inches of nominal travel (excluding compensation motion). The macro waits 500 ms after each Code command, polls IsMoving and target DRO within 0.00015 inch, applies a 15-second timeout and checks the DRO again after 200 ms. These are software checks, not physical feedback.

| Cycle | Reversals | Indicator return (visual estimate) |
|---:|---:|---:|
| 0 | 0 | Reference zero |
| 1 | 2 | Near zero |
| 10 | 20 | Near zero |
| 25 | 50 | Near zero |
| 50 | 100 | Near zero |
| 100 | 200 | Near zero |
| 250 | 500 | Near zero |
| 500 | 1000 | Near zero |

CSV inspection: 501 records, consecutive cycles 0–500, correct reversal counts, identical Actual_X values of 1.7322834645677e-009 inch, no recorded MOTION_TIMEOUT or DRO_ERROR. All eight photo records remain PHOTO_PENDING; physical readings are not entered in the raw CSV. Operator photographs independently show no detectable cumulative return error at the checkpoints, within the 0.001-inch test objective. The indicator has 0.001-inch graduations; exact zero, sub-graduation accuracy and intermediate positioning accuracy are not established. The test does not prove absence of transient or mutually canceling lost steps, full-travel accuracy, loaded cutting accuracy or total PCB dimensional accuracy.

Retain the tested X settings and M152 v0.1 baseline. Next test Y independently before squareness and combined PCB validation. Do not infer that backlash compensation is optimal from a closed-path test.

### MC-004 — M152 checkpoint and reporting lessons [Observed; improvements pending]

The M152 message box displayed concatenated lines despite vbCrLf and printed near-zero DRO in scientific notation. The operator initially expected the test to end at cycle 100; the actual checkpoint array was 1, 10, 25, 50, 100, 250, 500. Future versions should announce the full schedule, clearly state that OK permits further motion, distinguish the final checkpoint, format DRO in fixed decimals (verify compatibility), and log acknowledgments and final completion separately. The raw CSV establishes the final motion checkpoint, not final dialog acknowledgment. Cancel exits the macro at a checkpoint; it is not an emergency stop. Never access or replace an executing macro; the operator reported previous errors from accessing in-use files. No revised macro has been tested for these reporting changes.

## 6. Open investigations and next steps

- M151 photographic ON rerun performed; quantitative comparison remains separate from M152. X cumulative return test passed; retain settings and test Y next.
- Determine whether compensation behavior is distributed across moves; currently a hypothesis, not a documented controller behavior.
- Investigate probe repeatability and possible mechanical/drive contributions without changing multiple variables. M130 diagnostic history is based on operator discussion; raw earlier logs not inspected for this revision.
- Verify X/Y squareness, PCB alignment and individual tool offsets, then validate combined error on a test PCB. The proposed 0.0002-inch per-source error allocations are planning targets, not demonstrated capabilities.
- Validate installer error-stop behavior and broader Mach3/ESS motion-completion behavior before reuse on other systems.

## 7. Evidence register

Local project records inspected for revision 0.1 (not publicly hosted): `M131.m1s`; `M151.m1s`; `M151_v01a/M151.m1s`; `M151_v02/M151.m1s`; `M150_Diagnostic.txt`; `Mach3MacroInstaller.ps1` and versions 0.1a, 0.2, 0.2a, 0.3; `MacroInstaller(2).log`; `M151_Backlash_ON_20261204_182111.csv`; `M151_Photo_OFF_20261204_202708.csv`; `M151_Photo_OFF_20261204_202708_completed.csv`. Additional environment and test history comes from operator reports in project discussions. No independent external documentation verification or new machine testing was performed for this revision.

Revision 0.2 additional evidence inspected: `M152(2).m1s` (v0.1), `M152_Photo_ON_20261205_072333.csv`, and operator-supplied reference/checkpoint photographs through cycle 500. No new machine execution or independent external verification performed.

## 8. Maintenance protocol

For each new finding record: ID, date, environment/version, problem, exact error, minimal change, test procedure, result, evidence filename, limitations and status. Keep failed approaches and mark superseded guidance rather than silently deleting it. Recheck source and actual logs before promoting hypotheses to verified findings. Preserve raw data and distinguish derived estimates. Review for personal information and obtain permission before public publication. For AI reuse, treat this document as evidence, not authority to execute machine commands.

## Revision history

- 0.1 — 2026-12-05: Initial compilation of macro compatibility, ESS motion observations, installer development and backlash measurement lessons. No public publication performed.

- 0.2 — 2026-12-05: Added M152 500-cycle X repeatability evidence, reporting limitations and next steps. Public upload pending.
