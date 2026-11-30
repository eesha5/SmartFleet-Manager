# UiPath implementation guide: `Main.xaml` (Part 1: RPA Orchestrator)

**Honest scope note.** I wrote this as a build blueprint. I could not create or run a UiPath project from my environment (it needs your UiPath installation), so the `.xaml` itself is not included. What I did test is everything the bot touches: the Python engine and its output workbook, the e-mail template, and a Python stand-in for your bot (`reference_dispatch_simulator.py`) that makes the same decisions. Its results are the "expected results" in section 9. Activity and property names below match UiPath Studio's usual wording, but they shift slightly between versions. If a name differs, search for the nearest one.

## 0. What you need before you start

| Item | Detail |
|---|---|
| UiPath **Studio** (desktop) | **Python Scope** exists only in Studio (Windows). It does **not** exist in Studio Web. The brief for this team asks for Python Scope, so use Studio. If your faculty requires Studio Web only, use the Google Sheets hand-off from the earlier package instead |
| Packages (Manage Packages) | `UiPath.Python.Activities`, `UiPath.Excel.Activities`, `UiPath.Mail.Activities`, `UiPath.System.Activities` (already there) |
| Python | 64-bit **3.10 or 3.11** recommended (very new versions such as 3.12 or 3.13 are often not accepted by the Python activities pack). Install the libraries into that same Python: `pip install pandas numpy openpyxl` |
| Folder | One project folder, for example `C:\FleetProject\`, containing `fleet_engine.py`, `raw_fleet_data.xlsx` and `email_template.html` |
| E-mail account | Outlook desktop, **or** SMTP. For Gmail SMTP turn on 2-step verification and create an **app password** (a normal password is rejected) |

## 1. Workflow architecture

### 1.1 Variables (Main.xaml, scope = Main sequence)

| Name | Type | Default / meaning |
|---|---|---|
| `projectFolder` | String | `"C:\FleetProject"` |
| `inputPath` | String | `System.IO.Path.Combine(projectFolder, "raw_fleet_data.xlsx")` |
| `scriptPath` | String | `System.IO.Path.Combine(projectFolder, "fleet_engine.py")` |
| `outputPath` | String | `System.IO.Path.Combine(projectFolder, "fleet_processed_report.xlsx")` |
| `templatePath` | String | `System.IO.Path.Combine(projectFolder, "email_template.html")` |
| `logPath` | String | `System.IO.Path.Combine(projectFolder, "Email_Dispatch_Log.xlsx")` |
| `pythonFolder` | String | folder that contains `python.exe`, e.g. `"C:\Users\<you>\AppData\Local\Programs\Python\Python311"` |
| `managerEmail` | String | Fleet Operations Manager's address |
| `senderEmail` | String | the sending account |
| `smtpHost`, `smtpPort` | String, Int32 | `"smtp.gmail.com"`, `587` |
| `dryRun` | Boolean | `True` while testing (writes e-mails to disk, sends nothing) |
| `pyScript`, `pyResult` | PythonObject | script handle and result handle |
| `resultJson` | String | JSON string returned by `process_fleet` |
| `dtFleet`, `dtFiltered`, `dtKpi`, `dtLog` | DataTable | overview, filtered rows, KPIs, dispatch log |
| `templateHtml`, `bodyHtml` | String | template text, personalised text |
| `custEmail` | String | recipient of the current row |
| `emailRegex` | String | `"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$"` |
| `sentCount`, `skippedCount`, `failedCount`, `netFailStreak` | Int32 | counters (start at 0) |
| `runStatus`, `errorMessage` | String | `"OK"` until something fails |
| `stdOut`, `stdErr` | String; `exitCode` Int32; `timedOut` Boolean | only for the Start Process fallback |

Once it works, move the paths and addresses to a `Config.xlsx` (Settings sheet: Name, Value) read at the start. Do not hard-code the SMTP password anywhere; use **Get Credential** (Windows Credential Manager target `FleetSMTP`) or an Orchestrator asset.

### 1.2 Sequence layout

```
Main  (Sequence)
 |- Log Message            "Fleet automation started"
 |- Assign                 runStatus = "OK", counters = 0
 |- Try Catch   <- GLOBAL error handling (section 7)
 |   |- Try
 |   |   |- Sequence "1 Pre-condition checks"        (section 2)
 |   |   |- Sequence "2 Run analytics engine"         (sections 3 and 4)
 |   |   |- Sequence "3 Verify output"
 |   |   |- Sequence "4 Customer e-mail dispatch"     (section 5)
 |   |   |- Sequence "5 Executive report"             (section 6)
 |   |- Catches   BusinessRuleException | FileNotFoundException | IOException | TimeoutException | Exception
 |   |- Finally   Log summary; if runStatus <> "OK" send failure e-mail to manager
```

Build in this order and test after each step: 1 (checks), 2 (Python), 3 (read and filter), 4 (loop with `dryRun = True`), 5 (real sending), 6 (executive report), 7 (exception tests).

## 2. Step 1: Pre-condition checks

Inside Sequence "1 Pre-condition checks". Each check is an **If** activity; the **Then** branch throws.

| # | If condition | Then (Throw) |
|---|---|---|
| a | `Not System.IO.File.Exists(inputPath)` | `New UiPath.Core.BusinessRuleException("Input file raw_fleet_data.xlsx not found: " & inputPath)` |
| b | `Not System.IO.File.Exists(scriptPath)` | `New UiPath.Core.BusinessRuleException("Python script fleet_engine.py not found: " & scriptPath)` |
| c | `Not System.IO.File.Exists(templatePath)` | `New UiPath.Core.BusinessRuleException("E-mail template not found: " & templatePath)` |
| d | `Not System.IO.File.Exists(System.IO.Path.Combine(pythonFolder, "python.exe"))` | `New UiPath.Core.BusinessRuleException("python.exe not found in " & pythonFolder)` |
| e | `New System.IO.FileInfo(inputPath).Length = 0` | `New UiPath.Core.BusinessRuleException("Input file is empty")` |

Then clear any old output so a stale report can never be mistaken for a fresh one:
**If** `System.IO.File.Exists(outputPath)` **Then** `System.IO.File.Delete(outputPath)` (use **Invoke Code** or the **Delete File** activity). If the old report is open in Excel this raises `IOException`; the global catch reports "close the report in Excel".

Why `BusinessRuleException`: it marks a known, fixable data/setup problem, as opposed to a system fault. Keep that distinction in the catch blocks.

## 3. Step 2: Python Scope configuration

Drag **Python Scope** into Sequence "2 Run analytics engine".

| Property | Value |
|---|---|
| **Path** | `pythonFolder` (the folder that contains `python.exe`, not the exe itself) |
| **Target** | `x64` if your Python is 64-bit (check with `python -c "import struct;print(struct.calcsize('P')*8)"`). Must match the Python install |
| **Version** | `Auto`. If Auto fails choose the exact version (for example `Python_311`) |
| **WorkingFolder** | `projectFolder` (where `fleet_engine.py` lives) |
| Everything else | leave at default |

Inside the scope, three activities in this order:

1. **Load Python Script**
   * **File** = `scriptPath`
   * **Output (Result)** = `pyScript` (type `PythonObject`)
2. **Invoke Python Method**
   * **Instance** = `pyScript`
   * **Name** = `"process_fleet"`
   * **InputParameters** = `New Object() {inputPath, outputPath}` (a list of two items: `input_path`, then `output_path`, in that order)
   * **Result** = `pyResult`
3. **Get Python Object**
   * **Python Object** = `pyResult`
   * **TypeArgument** = `System.String`
   * **Result** = `resultJson`

`process_fleet` returns a **JSON string** on purpose (easy to convert). Example:
`{"status": "SUCCESS", "vehicles_processed": 50, "overdue": 4, "critical": 4, "customers_to_notify": 19, "anomalies": 3, ...}`.

After the scope add **Assign** `jo = Newtonsoft.Json.Linq.JObject.Parse(resultJson)` (variable `jo` of type `JObject`) and an **If** `jo("status").ToString <> "SUCCESS"` that throws a `BusinessRuleException` with `resultJson`.

If `process_fleet` fails (missing sheet, missing column, empty file) Python raises `FleetEngineError`; Invoke Python Method then throws a normal .NET exception whose **Message contains the Python text**. Section 7 shows how to recognise it.

## 4. Fallback: Start Process (if Python Scope has environment or bitness problems)

Typical Python Scope failures: "could not find Python", DLL or bitness mismatch, an unsupported newest Python version, or a company-managed machine that blocks the pack. The engine also works as a command line program, so the bot can simply run it.

**Option A: `Start Process` activity**

| Property | Value |
|---|---|
| FileName | `System.IO.Path.Combine(pythonFolder, "python.exe")` (or just `"python"` if it is on PATH) |
| Arguments | `"""" & scriptPath & """ """ & inputPath & """ """ & outputPath & """"` (quotes protect folder names that contain spaces) |
| WorkingDirectory | `projectFolder` |
| Output | a String variable for the standard output, if your version offers it |

**Option B: `Invoke Code` (VB.NET), recommended because it also gives the exit code and a timeout**

Arguments pane: In `pythonExe`, `scriptPath`, `inputPath`, `outputPath`, `projectFolder` (String); Out `stdOut`, `stdErr` (String), `exitCode` (Int32), `timedOut` (Boolean).

```vbnet
Dim psi As New System.Diagnostics.ProcessStartInfo()
psi.FileName = pythonExe
psi.Arguments = """" & scriptPath & """ """ & inputPath & """ """ & outputPath & """"
psi.WorkingDirectory = projectFolder
psi.UseShellExecute = False
psi.CreateNoWindow = True
psi.RedirectStandardOutput = True
psi.RedirectStandardError = True
timedOut = False
Using p As System.Diagnostics.Process = System.Diagnostics.Process.Start(psi)
    Dim outTask = p.StandardOutput.ReadToEndAsync()
    Dim errTask = p.StandardError.ReadToEndAsync()
    If Not p.WaitForExit(180000) Then          ' 3 minutes
        p.Kill()
        timedOut = True
    End If
    p.WaitForExit()
    stdOut = outTask.Result
    stdErr = errTask.Result
    exitCode = p.ExitCode
End Using
```

After it, an **If / Else If** on the result:

| Condition | Action |
|---|---|
| `timedOut` | `Throw New System.TimeoutException("fleet_engine.py did not finish within 3 minutes")` |
| `exitCode = 2` | `Throw New UiPath.Core.BusinessRuleException("Input data problem: " & stdOut)` (the engine prints one JSON line with the reason) |
| `exitCode <> 0` | `Throw New System.Exception("Python error (exit " & exitCode.ToString & "): " & stdErr)` |
| otherwise | `resultJson = stdOut.Trim` and continue as in section 3 |

Exit codes of `fleet_engine.py`: `0` success, `2` input problem, `1` unexpected error.

## 5. Step 4: Customer e-mail dispatch

### 5.1 Read, filter, load the template

1. **Read Range Workbook**: WorkbookPath `outputPath`, SheetName `"Fleet_Overview"`, Range empty (whole sheet), **Add Headers** ticked, Output `dtFleet`. (This activity does not need Excel installed.)
2. **Filter Data Table** (Input `dtFleet`, Output `dtFiltered`). Open the **Filter Wizard**:
   * Keep rows (not Remove rows)
   * Row 1: Column `Service_Status`, Operation `=`, Value `Overdue`
   * Add row, boolean operator **Or**: `Service_Status` `=` `Due This Week`
   * Add row, **Or**: `Service_Status` `=` `1 Month Reminder`
   * Add row, **Or**: `Service_Status` `=` `6 Month Reminder`
   * Output columns: keep **all** columns
3. **If** `dtFiltered.Rows.Count = 0`: Log "No customers to notify today", skip the loop, go to the executive report.
4. **Read Text File**: FileName `templatePath`, Encoding `UTF-8`, Output `templateHtml`.
5. **Build Data Table** `dtLog` with columns: `Vehicle_ID`, `Customer_Email`, `Service_Status`, `Result`, `Detail`, `Timestamp` (all String).

The filtered rows still include customers with a bad address (the engine sets `Notify_Customer = No` for those). The loop validates the address itself (5.2), which is the exception-handling the brief asks for. You may also tighten the filter with `Notify_Customer = Yes`, but then the invalid-address path is never exercised, so leave it out during testing.

LINQ alternative to the wizard (put the guard in front, `CopyToDataTable` throws on an empty set):
```vbnet
dtFleet.AsEnumerable().Where(Function(r) {"Overdue","Due This Week","1 Month Reminder","6 Month Reminder"}.Contains(r("Service_Status").ToString)).Any()
```
then `dtFiltered = dtFleet.AsEnumerable().Where(...same...).CopyToDataTable()`.

### 5.2 For Each Row in Data Table (`dtFiltered`, loop variable `row`)

Inside the loop, one **Try Catch** per row so one bad row never stops the rest.

**Try**
1. `custEmail = row("Customer_Email").ToString.Trim`  (an empty cell gives `""`, no null check needed)
2. **If** `System.Text.RegularExpressions.Regex.IsMatch(custEmail, emailRegex) AndAlso Not custEmail.Contains("@@")`
   * **Else branch** (invalid address): **Add Data Row** to `dtLog` = `{row("Vehicle_ID").ToString, custEmail, row("Service_Status").ToString, "SKIPPED", "Invalid or missing recipient e-mail", Now.ToString("yyyy-MM-dd HH:mm:ss")}`; `skippedCount = skippedCount + 1`; Log Message (Warn).
   * **Then branch** (valid): steps 3 to 6 below.
3. **Inject the values into the template.** Nine **Assign** activities in a row. HTML-encode the values, because customer names can contain `&` or `<`:
   ```
   bodyHtml = templateHtml
   bodyHtml = bodyHtml.Replace("{{CustomerName}}",      System.Net.WebUtility.HtmlEncode(row("Customer_Name").ToString))
   bodyHtml = bodyHtml.Replace("{{VehicleID}}",         System.Net.WebUtility.HtmlEncode(row("Vehicle_ID").ToString))
   bodyHtml = bodyHtml.Replace("{{VehicleType}}",       System.Net.WebUtility.HtmlEncode(row("Vehicle_Type").ToString))
   bodyHtml = bodyHtml.Replace("{{ServiceStatus}}",     System.Net.WebUtility.HtmlEncode(row("Service_Status").ToString))
   bodyHtml = bodyHtml.Replace("{{NextServiceDate}}",   System.Net.WebUtility.HtmlEncode(row("Next_Service_Date_Text").ToString))
   bodyHtml = bodyHtml.Replace("{{RecommendedAction}}", System.Net.WebUtility.HtmlEncode(row("Recommended_Action").ToString))
   bodyHtml = bodyHtml.Replace("{{StatusColor}}",       row("Status_Color").ToString)
   bodyHtml = bodyHtml.Replace("{{DaysMessage}}",       System.Net.WebUtility.HtmlEncode(row("Days_Message").ToString))
   ```
   `NextServiceDate` comes from the text column `Next_Service_Date_Text` (for example `17 Oct 2026`), so you never have to format a DateTime. `String.Replace` replaces **every** occurrence, which matters because `{{VehicleID}}` appears several times in the template.
4. **If** `dryRun`: **Write Text File** `System.IO.Path.Combine(projectFolder, "dryrun_" & row("Vehicle_ID").ToString & ".html")` with `bodyHtml`; **Else**: step 5.
5. **Retry Scope** (NumberOfRetries `3`, RetryInterval `00:00:10`, Condition empty) containing **one** of:

   *Send SMTP Mail Message*

   | Property | Value |
   |---|---|
   | Server / Port | `smtpHost` / `smtpPort` (Gmail: `smtp.gmail.com` / `587`) |
   | Secure connection | `StartTLS` (or `Auto`) |
   | Email (login) / Password | from **Get Credential** (`Username`, `Password`) |
   | From | `senderEmail` |
   | To | `custEmail` |
   | Subject | `"[Fleet Service] " & row("Service_Status").ToString & " - " & row("Vehicle_ID").ToString` |
   | Body | `bodyHtml` |
   | IsBodyHtml | **ticked** |
   | Timeout | `30000` (ms) |

   *or Send Outlook Mail Message* (needs the Outlook desktop app signed in): Account `senderEmail`, To `custEmail`, Subject as above, Body `bodyHtml`, **IsBodyHtml** ticked.
6. **Add Data Row** `SENT`; `sentCount = sentCount + 1`; `netFailStreak = 0`.

**Catches (order matters, most specific first)**

| Exception type | Meaning | Handler |
|---|---|---|
| `System.Net.Mail.SmtpFailedRecipientException` | server refused this address | Add Data Row `FAILED`, Detail `"Recipient refused: " & exception.Message`; `failedCount + 1`. Continue with next row |
| `System.FormatException` | address has an illegal format that got past the check | same as above |
| `System.TimeoutException`, `System.Net.Mail.SmtpException`, `System.Net.Sockets.SocketException`, `System.Net.WebException` | network or SMTP outage (reached only after the Retry Scope used all 3 attempts) | Add Data Row `FAILED`, Detail `"Network/SMTP: " & exception.Message`; `failedCount + 1`; `netFailStreak = netFailStreak + 1`; **If** `netFailStreak >= 3` **Throw** `New System.TimeoutException("3 network failures in a row - stopping dispatch")` (the global catch handles it: an outage will not fix itself by looping through 15 more rows) |
| `System.Exception` | anything else | Add Data Row `FAILED`, Detail `exception.Message`; `failedCount + 1` |

### 5.3 After the loop

**Write Range Workbook**: WorkbookPath `logPath`, SheetName `"Log"`, DataTable `dtLog`, Add Headers ticked. Log Message: `"Sent " & sentCount & ", skipped " & skippedCount & ", failed " & failedCount`.

## 6. Step 5: Executive fleet report

1. **Read Range Workbook**: `outputPath`, sheet `"Executive_KPIs"`, Add Headers ticked, Output `dtKpi`. The sheet is a flat table `Section | Metric | Value`.
2. Variables of type String: `kTotal`, `kCritical`, `kHigh`, `kAnomalies`, `kDataIssues`, `kDate`. Fill each with one **Assign**. Template (change the two strings):
   ```vbnet
   kTotal = dtKpi.AsEnumerable().Where(Function(r) r("Section").ToString = "Overview" AndAlso r("Metric").ToString = "Total Vehicles").Select(Function(r) r("Value").ToString).FirstOrDefault()
   ```
   Metrics to read, all in Section `Overview`: `Total Vehicles`, `Critical / Overdue Count`, `High Priority Count`, `Anomaly Count`, `Vehicles With Data Issues`, `Report Date`.
   If a result is `Nothing`, **Throw** `New UiPath.Core.BusinessRuleException("Executive_KPIs is missing metric ...")`.
3. Build the body with an **Assign** to `execBody` (String), plain text or simple HTML:
   ```
   "Fleet status summary - " & kDate & vbCrLf & vbCrLf &
   "Total vehicles: " & kTotal & vbCrLf &
   "Critical / overdue: " & kCritical & vbCrLf &
   "High priority: " & kHigh & vbCrLf &
   "Anomalies detected: " & kAnomalies & vbCrLf &
   "Vehicles with data issues: " & kDataIssues & vbCrLf & vbCrLf &
   "Customer notifications - sent: " & sentCount & ", skipped: " & skippedCount & ", failed: " & failedCount & vbCrLf &
   "Full details are in the attached workbook (Fleet_Overview and Executive_KPIs)."
   ```
4. **Send SMTP Mail Message** (or Outlook) to `managerEmail`: Subject `"Fleet status report - " & kDate & " (" & kCritical & " critical)"`, Body `execBody`, **Attachments** = `{outputPath}` (a list of file paths). Wrap in the same **Retry Scope** as 5.2.
   If `dryRun`, write `execBody` to `dryrun_executive.txt` instead.

## 7. Robust exception handling

### 7.1 Global Try Catch around steps 1 to 5 (Catches in this order)

| # | Exception | Typical cause | Handler |
|---|---|---|---|
| 1 | `UiPath.Core.BusinessRuleException` | pre-check failed; the engine reported `FAILED`; KPI metric missing | `runStatus = "DATA/SETUP ERROR"`, `errorMessage = exception.Message`, Log Message (Error) |
| 2 | `System.IO.FileNotFoundException` | an Excel file or the template disappeared after the pre-check, or Read Range Workbook could not find the file | `runStatus = "MISSING FILE"`, `errorMessage = "File not found: " & exception.Message` |
| 3 | `System.IO.DirectoryNotFoundException` | project folder wrong | `runStatus = "MISSING FOLDER"` |
| 4 | `System.IO.IOException` (put **after** FileNotFound, which is a subclass) | output or log workbook is open in Excel (locked) | `runStatus = "FILE LOCKED"`, `errorMessage = "Close the Excel file and run again: " & exception.Message` |
| 5 | `System.TimeoutException`, `System.Net.Mail.SmtpException`, `System.Net.WebException` | SMTP down, Python timeout, circuit breaker | `runStatus = "NETWORK/TIMEOUT"`, `errorMessage = exception.Message` |
| 6 | `System.Exception` | everything else, including **Python runtime errors** | classify by message (below) |

Python error classification inside catch 6:
```vbnet
If exception.Message.Contains("FleetEngineError") OrElse exception.Message.Contains("Sheet 'FleetData'") Then
    runStatus = "PYTHON: INPUT DATA PROBLEM"      ' fixable by editing raw_fleet_data.xlsx
ElseIf exception.Message.Contains("ModuleNotFoundError") OrElse exception.Message.Contains("ImportError") Then
    runStatus = "PYTHON: LIBRARY MISSING"         ' run: pip install pandas numpy openpyxl
ElseIf exception.Message.Contains("PermissionError") Then
    runStatus = "FILE LOCKED"
Else
    runStatus = "PYTHON RUNTIME ERROR"
End If
errorMessage = exception.Message
```
In every catch: **Log Message** at level Error with `runStatus & ": " & errorMessage`. Do **not** rethrow; the Finally block sends the notice.

### 7.2 Finally block

1. Log Message: `"Run finished: " & runStatus & " | sent=" & sentCount & " skipped=" & skippedCount & " failed=" & failedCount`.
2. **If** `runStatus <> "OK"`: a **nested Try Catch** that sends the manager a failure e-mail (Subject `"Fleet automation FAILED: " & runStatus`, Body `errorMessage`). Its own Catch only logs, so a mail outage during failure reporting cannot hide the original error.
3. If you wrote the `dtLog` after a partial run, write it here too, so the log survives a crash in the middle of the loop (put **Write Range Workbook** for `dtLog` inside a small Try Catch in Finally).

### 7.3 Retry Scope settings

| Where | Retries | Interval | Why |
|---|---|---|---|
| Around each Send Mail | 3 | 10 s | transient network faults |
| Around Python Scope | **none** | | a data error will not fix itself, retrying wastes time |
| Around Write Range Workbook for the log | 2 | 5 s | file briefly locked by a sync tool |

## 8. Build checklist

- [ ] Packages installed, Python libraries installed in the same Python
- [ ] Project folder holds the three input files
- [ ] `dryRun = True` first, check `dryrun_*.html` files, then switch to real sending
- [ ] Gmail app password stored via Get Credential (not typed into the workflow)
- [ ] Every Try Catch has a Log Message in each Catch

## 9. Expected results for testing

Use the data generated on the day you test (`python generate_mock_data.py`, default seed). For that dataset the engine, and the reference simulator that mimics your bot, give:

| # | Test | How | Expected |
|---|---|---|---|
| T1 | Happy path | normal run | `fleet_processed_report.xlsx` created; `resultJson` shows 50 vehicles, 4 overdue, 4 critical, 3 anomalies; filter returns **21** rows; **19** e-mails sent, **2** skipped; log has 21 rows; manager e-mail has the workbook attached and says 50 / 4 / 7 / 3 / 3 |
| T2 | Missing input file | rename `raw_fleet_data.xlsx` | pre-check (a) throws, `runStatus = "DATA/SETUP ERROR"`, failure e-mail, nothing else runs |
| T3 | Missing script | rename `fleet_engine.py` | pre-check (b), same behaviour |
| T4 | Python data error | delete the `Next_Service_Date` column in the input | Python raises `FleetEngineError` ("missing column(s): Next_Service_Date"), `runStatus = "PYTHON: INPUT DATA PROBLEM"` |
| T5 | Invalid e-mail | seeded in the data: `PT-001` (blank), `PT-003` (`accounts@@blueleaf-rentals`) | both appear in the log as `SKIPPED`; the other 19 are sent |
| T6 | Network failure | set `smtpHost` to `smtp.invalid.example` | each send retried 3 times, rows `FAILED`, after 3 in a row the run stops with `NETWORK/TIMEOUT` and the failure notice is attempted |
| T7 | Locked output | open `fleet_processed_report.xlsx` in Excel, run again | pre-check `File.Delete` or the engine raises a lock error, `runStatus = "FILE LOCKED"`, message tells the user to close Excel |
| T8 | Nothing to notify | change all `Next_Service_Date` values in the input to the far future | filter returns 0 rows, log says "No customers to notify", the executive report is still sent |

Run the simulator to compare numbers: `python reference_dispatch_simulator.py ..\02_Analytics_Python\fleet_processed_report.xlsx ..\01_Data_Excel\email_template.html simulator_output`. It writes the rendered e-mails to `simulator_output\emails`, so you can compare your bot's `dryrun_*.html` files with them.

## 10. Common problems

| Symptom | Fix |
|---|---|
| Python Scope: "Python not found" or DLL error | Path must be the folder, Target must match Python's bitness; try an explicit Version; or use the Start Process fallback (section 4) |
| `ModuleNotFoundError: pandas` | the Python that UiPath uses is not the one you installed packages into: run `<pythonFolder>\python.exe -m pip install pandas numpy openpyxl` |
| Invoke Python Method returns nothing | check **Name** is exactly `process_fleet` and InputParameters has two items |
| Dates look like numbers | you read a date column; use the `_Text` and `Days_Message` columns instead |
| Gmail "authentication failed" | use an app password, not the account password |
| E-mail arrives with raw `{{...}}` text | a placeholder was misspelled in an Assign; names are case sensitive |
| Template looks broken in Outlook | **IsBodyHtml** not ticked |
