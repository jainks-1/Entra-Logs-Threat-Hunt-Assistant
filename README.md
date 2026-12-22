# Entra Logs Threat Hunt Assistant

A desktop threat-hunting tool for reviewing exported Microsoft Entra sign-in logs and Microsoft Purview unified audit logs. It provides a Tkinter GUI for selecting a CSV or `.xlsx` file, choosing a detection profile, and writing a text report beside the source file. It can also create a copy of an Excel workbook with each `Session ID` highlighted using a consistent random color.

**Author:** Kaden Jain

> [!IMPORTANT]
> This tool is an investigation aid, not a complete security detection system. Findings should be validated against your environment before action is taken.

## Features

### Interactive sign-in checks

- Shared sessions: finds one `Session ID` used by multiple users and multiple IP addresses.
- Location checks: finds consecutive sign-ins for the same user in different states within 30 minutes and successful sign-ins detected outside the United States.
- Suspicious sign-in errors: identifies error codes `50199`, `500119`, and `90014`.
- General indicators: identifies legacy clients in `Exchange ActiveSync`, `IMAP4`, `POP3`, or `Legacy` and successful sign-ins using `python-requests`, `curl`, `wget`, `nmap`, `powershell`, or `httpclient` user agents.

### Non-interactive sign-in checks

- Location checks: finds impossible travel between states and successful sign-ins outside the United States.
- Scripting agents: identifies member-account sign-ins using `python`, `curl`, `wget`, `nmap`, `powershell`, `httpclient`, or `go-http-client` user agents.
- Unmanaged devices: identifies sign-ins where both `Compliant` and `Managed` equal `No`.
- Refresh failures: identifies sign-in error codes `50089` and `50173`.
- Legacy protocols: identifies `Exchange ActiveSync`, `IMAP4`, `POP3`, or `Legacy` clients.

### Single-user views

- **Single User Interactive (SUI)** and **Single User Non-Interactive (SUNI)** use the same check logic as their broader profiles.
- If a `Location` column is present, SUI and SUNI also create a location profile. The profile counts each location and lists the unique IPs seen at that location.
- A location profile is informational and does not require any of the optional detection checkboxes to be enabled.

### Microsoft Purview audit checks

All Purview analyses require `UserId`, `Operation`, `CreationDate`, and `AuditData`. The app parses JSON fields from `AuditData`, including client IP, logon type, mailbox owner, and client process where available.

- Inbox rules: finds `New-InboxRule`, `Set-InboxRule`, and `UpdateInboxRules` operations.
- Mass operations: groups file or mailbox operations by user, IP, and operation and flags clusters containing more than 20 events.
- eDiscovery and admin searches: identifies operations containing `SearchQueryInitiated`, `eDiscoverySearchStarted`, `eDiscoveryExport`, or `Search-Mailbox`.
- Mailbox access: identifies `MailItemsAccessed`, `MailboxLogin`, or `FolderBind` operations with an `Admin` or `Delegate` logon type.

### Session ID color sort

- Reads the first worksheet of an existing Excel workbook, or converts a CSV to an Excel workbook.
- Finds the column named `Session ID` and assigns the same light random fill color to each matching value.
- Writes `<source-name>_ColorSorted.xlsx` beside the source file.
- Adds no report or finding analysis.

## Requirements

- Python 3
- A CSV or `.xlsx` export containing the relevant Entra or Purview columns
- Required Python packages:
  - `pandas`
  - `openpyxl`

Tkinter is included with most standard Python installations. On Linux, it may need to be installed separately through your distribution's packages.

## Installation

### Windows

Double-click `WINDOWS_install_dependencies.bat`, or run:

```powershell
py -m pip install pandas openpyxl
```

### Linux and macOS

From the project directory, run:

```bash
chmod +x install_dependencies.sh
./install_dependencies.sh
```

Or install the packages directly:

```bash
python3 -m pip install pandas openpyxl
```

## Usage

1. Start the application:

   ```bash
   # Windows
   py ThreatHunt.py

   # Linux/macOS
   python3 ThreatHunt.py
   ```

   Alternatively, double-click `ThreatHunt.py` if Python file associations are configured.

2. Select a `.csv` or `.xlsx` log export.
3. Choose the log dataset type.
4. Enable or disable the checks you want to run.
5. Click **Run Analysis**.

Reports are created next to the selected input file. Text reports use names based on the selected profile, such as `Interactive_ThreatHunt_QuickReport.txt`, `SUNI_ThreatHunt_QuickReport.txt`, or `Purview_ThreatHunt_QuickReport.txt`. The Session ID Color Sort creates `<source-name>_ColorSorted.xlsx`.

Each report contains an executive summary followed by detailed findings for enabled detections. If no selected check finds activity, the report contains an all-clear message. SUI and SUNI location profiles may mark the report as informational rather than as a detection-only result.

## Export format considerations

Columns are matched by name and should not be renamed before analysis. The app validates some required columns based on the selected dataset type.

Common requirements include:

| Log type | Common required columns |
| --- | --- |
| Interactive | `User` and `Session ID` always; `IP address` for shared-session checks; `Date (UTC)` and `Location` for location checks; `Sign-in error code` for suspicious-error checks; `Client app` and `User agent` for indicator checks |
| Non-interactive | `User` always; `User agent`, `User type`, and `Application` for scripting-agent checks; `Compliant` and `Managed` for device checks; `Sign-in error code` for refresh checks; `Client app` for legacy checks; `Date (UTC)` and `Location` for location checks |
| SUI | `User` always; plus the interactive columns required by each enabled check |
| SUNI | `User` always; plus the non-interactive columns required by each enabled check |
| Purview | `UserId`, `Operation`, `CreationDate`, and `AuditData` always |
| Color Sort | `Session ID` |

Column names must match after surrounding whitespace is removed. For detection profiles, missing columns are reported only for enabled checks that require them. Purview JSON parsing falls back to an empty object for malformed `AuditData`; fields missing from that JSON are shown as `Unknown`.

Before running interactive checks on a dataset, the app warns if it detects non-interactive-only columns such as `Client Credential Type`, `Managed Identity Type`, or `Federated Token Id`. Before running Purview checks, it warns if the file appears to lack common Purview fields.

## Output

- **Threat report:** A text report containing an executive summary and detailed findings.
- **Finding categories:** Critical, Suspicious, or Info.
- **All-clear result:** Generated when no selected check identifies a finding.
- **Session color sort:** A new `.xlsx` workbook with matching `Session ID` values highlighted using the same fill color.

The original input file is not modified by the analysis or color-sort features.

## Troubleshooting

### Missing module errors

Install the dependencies again using the method for your operating system.

### Missing required columns

Confirm that the selected log type matches the export and that the source columns have not been renamed or removed.

### No sign-in locations detected

Verify that the export contains `Location` values. The location parser splits a location by commas, uses the second segment as the state, and uses the final segment as the country. For example, `Virginia, US` is treated as state `Virginia` and country `US`.

### Purview audit mismatch

Confirm that the export contains unified audit records and that `AuditData` contains JSON. Excel and CSV exports may contain truncated fields if the source export is too large.

## Data handling

Log exports can contain user identities, IP addresses, mailbox information, and other sensitive data. Process files on approved systems, restrict access to generated reports, and follow your organization's retention and handling policies.
