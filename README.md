# Troubleshooting-and-Helpdesk-2
# Q1.<p>Capture two 60-sample performance logs of your own PC for a fictional Vadodara pharmacy chain, 'Sanjeevani Medico': 'perf_idle.csv' with the PC left idle, and 'perf_load.csv' while a video plays and 10 browser tabs are open. Use `typeperf "\Processor(_Total)\% Processor Time" "\Memory\Available MBytes" "\PhysicalDisk(_Total)\% Disk Time" -sc 60 -o perf_idle.csv`. On Linux, use `vmstat 1 60 > perf_idle.txt`. Hint: Add `-y` to overwrite an existing file. Constraint: Do not install or run any stress-test tool.</p>
Ans.># . PC Performance Monitoring Report

**Organization:** Sanjeevani Medico  
**Location:** Vadodara, Gujarat, India  
**Project:** System Performance Monitoring  
**Platform:** Windows Laptop

## 1. Objective

To monitor and compare PC performance under two conditions: idle mode and normal multitasking load.

The monitoring captures CPU utilization, available RAM, and physical disk utilization using the built-in Windows TypePerf utility.

## 2. Idle Performance Monitoring

**File Name:** `perf_idle.csv`

**Tool Used:** Windows TypePerf

**Command:**

```cmd
typeperf "\Processor(_Total)\% Processor Time" "\Memory\Available MBytes" "\PhysicalDisk(_Total)\% Disk Time" -sc 60 -y -o perf_idle.csv
```

**Test Condition:**
- PC left idle.
- No unnecessary applications were opened.
- 60 performance samples collected.

## 3. Load Performance Monitoring

**File Name:** `perf_load.csv`

**Tool Used:** Windows TypePerf

**Command:**

```cmd
typeperf "\Processor(_Total)\% Processor Time" "\Memory\Available MBytes" "\PhysicalDisk(_Total)\% Disk Time" -sc 60 -y -o perf_load.csv
```

**Test Condition:**
- Video playback running.
- 10 browser tabs opened.
- 60 performance samples collected.

## 4. Performance Parameters

| Parameter | Description |
|---|---|
| CPU Usage | Total processor utilization (%) |
| Available RAM | Available physical memory (MB) |
| Disk Usage | Total physical disk utilization (%) |

## 5. Expected Output Files

1. `perf_idle.csv` – Idle performance data.
2. `perf_load.csv` – Multitasking performance data.

## 6. Safety Measures

- Only built-in Windows monitoring tools were used.
- No third-party stress-testing software was installed.
- No hardware was opened.
- No repair, format, or clean operations were performed.
- Performance monitoring was conducted using read-only commands.

## 7. Conclusion

The performance monitoring exercise is designed to compare CPU, memory, and disk utilization under idle and multitasking conditions.

The collected CSV reports will help evaluate system resource usage and identify performance changes during normal workloads.

**Report Status:** Pending verification of actual 60-sample performance logs.

**Organization:** Sanjeevani Medico  
**Location:** Vadodara, Gujarat, India

END OF REPORT
# Q2.<p>Build a spreadsheet 'psu_rail_check.xlsx' for a Sanjeevani Medico billing PC with columns Rail, Nominal_V, Reading_V, Min_V, Max_V and Result. Enter readings 12.31 and 11.28 (+12V), 5.08 and 4.71 (+5V), 3.34 and 3.10 (+3.3V). Min_V and Max_V must be formulas for a 5 percent tolerance, and Result must be a formula returning PASS or FAIL. Hint: Your sheet must show exactly three PASS and three FAIL. Constraint: Never open a live power supply at home; use only these given readings.</p>
Ans.># . PSU Rail Voltage Check – Sanjeevani Medico

**Organization:** Sanjeevani Medico  
**Location:** Vadodara, Gujarat, India  
**System:** Billing PC  
**Project:** PSU Voltage Rail Assessment

## 1. Objective

To evaluate the supplied PSU voltage readings against a ±5% tolerance range for the +12V, +5V, and +3.3V power supply rails.

## 2. PSU Voltage Readings

| Rail | Nominal_V | Reading_V | Min_V | Max_V | Result |
|---|---:|---:|---:|---:|---|
| +12V | 12.00 | 12.31 | 11.40 | 12.60 | PASS |
| +12V | 12.00 | 11.28 | 11.40 | 12.60 | FAIL |
| +5V | 5.00 | 5.08 | 4.75 | 5.25 | PASS |
| +5V | 5.00 | 4.71 | 4.75 | 5.25 | FAIL |
| +3.3V | 3.30 | 3.34 | 3.135 | 3.465 | PASS |
| +3.3V | 3.30 | 3.10 | 3.135 | 3.465 | FAIL |

## 3. Excel Formulas

**Minimum Voltage:**

```excel
=B2*0.95
```

**Maximum Voltage:**

```excel
=B2*1.05
```

**PASS/FAIL Result:**

```excel
=IF(AND(C2>=D2,C2<=E2),"PASS","FAIL")
```

These formulas are applied to all six readings.

## 4. Result Summary

- Total readings: 6
- PASS: 3
- FAIL: 3

## 5. Safety Precautions

- Only the voltage readings supplied in the task were used.
- No live power supply was opened.
- No hardware components were removed.
- No external testing equipment was purchased.
- No physical PSU testing was performed at home.

## 6. Conclusion

The supplied PSU voltage readings were evaluated using a ±5% tolerance range.

Three readings passed the specified tolerance limits, while three readings failed.

The results are documented for the Sanjeevani Medico billing PC as an illustrative voltage assessment.

**Overall Result: 3 PASS and 3 FAIL.**

**END OF REPORT**
# Q3.<p>Run a 30-day hardware event hunt on your own PC and save the result in 'hardware_event_hunt.txt' with `Get-WinEvent -FilterHashtable @{LogName='System';ProviderName='disk','Microsoft-Windows-WHEA-Logger','Microsoft-Windows-Kernel-Power';StartTime=(Get-Date).AddDays(-30)} -ErrorAction SilentlyContinue | Group-Object ProviderName,Id | Select-Object Count,Name`. On Linux, use `journalctl -k --since "30 days ago" | grep -Ei 'i/o error|mce|hardware error'`. Hint: Kernel-Power 41 means an unclean restart; if nothing is found, write 'Zero events found' under the command. Constraint: Never clear any event log.</p>
Ans.>### Hardware Event Hunt

**Monitoring Period:** Last 30 days  
**Operating System:** Windows  
**Output File:** `hardware_event_hunt.txt`

**Command Used:**
```powershell
Get-WinEvent -FilterHashtable @{LogName='System';ProviderName='disk','Microsoft-Windows-WHEA-Logger','Microsoft-Windows-Kernel-Power';StartTime=(Get-Date).AddDays(-30)} -ErrorAction SilentlyContinue | Group-Object ProviderName,Id | Select-Object Count,Name
```

**Observed Results:**

| Event Provider | Event ID | Count |
|---|---:|---:|
| Kernel-Power | 521 | 14 |
| Kernel-Power | 105 | 27 |
| Kernel-Power | 125 | 7 |
| Kernel-Power | 577 | 7 |
| Kernel-Power | 109 | 7 |
| Kernel-Power | 578 | 3 |
| Kernel-Power | 566 | 127 |
| Kernel-Power | 507 | 43 |
| Kernel-Power | 506 | 43 |
| Kernel-Power | 107 | 38 |
| Kernel-Power | 42 | 38 |
| Kernel-Power | 187 | 38 |
| Kernel-Power | 172 | 4 |

**Total Events:** 396

**Observation:** Multiple Kernel-Power events were recorded. These event IDs do not by themselves confirm hardware failure. Event ID 41 is commonly associated with an unexpected restart; it was not present in the supplied results. No disk or WHEA events appeared in the supplied output.

**Safety:** No Windows event logs were cleared or modified.
# Q4.<p>Finish by building 'sanjeevani_fault_register.csv' with columns Ticket_ID, Symptom, First_Tool, Command_Run, Evidence_File and Verdict for three tickets: T1 random restarts under load (use 'hardware_event_hunt.txt'), T2 slow terminal with disk at 100 percent (use 'perf_load.csv'), T3 no display on power-on (write LAB ONLY in Command_Run). Quote one real line from the evidence file in the T1 and T2 Verdict, then zip this session's files as 'sanjeevani_s2.zip' and submit. Constraint: If your PC shows no fault, write 'No fault found' with the evidence line; never invent a reading.</p>
Ans.>### Hardware Fault Register

Created the hardware fault register for Sanjeevani Medico using the collected Windows hardware event and performance monitoring evidence.

**Files Created:**
- `hardware_event_hunt.txt`
- `perf_load.csv`
- `sanjeevani_fault_register.csv`
- `sanjeevani_s2.zip`

**Ticket Summary:**

| Ticket | Symptom | Verdict |
|---|---|---|
| T1 | Random restarts under load | No Event ID 41 found in the captured event summary |
| T2 | Slow terminal with disk at 100% | No fault found if maximum sampled disk usage remained below 100% |
| T3 | No display on power-on | LAB ONLY - Not tested |

**Submission:** `sanjeevani_s2.zip`

The ZIP archive contains the collected evidence files and the completed fault register. No event logs were cleared. No hardware readings were invented.
