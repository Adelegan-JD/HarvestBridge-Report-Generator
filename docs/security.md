# Security Architecture — HarvestBridge Report Generator

## Security Posture

This application handles **confidential portfolio company financial data**.
The following controls ensure that data is processed safely and never exposed.

## Data Flow Controls

| Control                   | Implementation                                                                                                          |
| ------------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| No external API calls     | Zero network calls during report generation. No OpenAI, Claude, or any cloud service.                                   |
| No cloud storage          | Files are never written to S3, GCS, Azure, or any cloud store.                                                          |
| No database               | No SQL, NoSQL, or vector store. All data lives only in Python process memory.                                           |
| Temporary file deletion   | Uploaded Excel is written to`tempfile.NamedTemporaryFile`; deleted immediately after `DataLoader.load()` completes. |
| In-memory PPTX generation | The output PPTX is built as`bytes` in RAM and returned directly to Streamlit; never written to disk.                  |
| No telemetry              | No analytics, crash reporting, or usage tracking of any kind.                                                           |
| No log leakage            | Log files record action type and status only — no cell values, no financial figures, no KPI data.                      |

## Streamlit Deployment Security

When deployed as a Streamlit web application:

- Deploy behind a corporate VPN or intranet — do not expose to the public internet.
- Use Streamlit's built-in authentication (or a reverse proxy with auth) to restrict access.
- Set `server.enableCORS = false` and `server.enableXsrfProtection = true` in `.streamlit/config.toml`.
- Run on HTTPS only.
- Restrict file system access with OS-level permissions so the process can only write to `logs/`.

## PyInstaller Deployment Security

When deployed as a standalone `.exe`:

- Distribute via internal software management systems only.
- Code-sign the executable.
- The executable runs entirely offline — no internet access required or attempted.

## Log File Security

- Log files contain: timestamp, action type, validation status, quarter label.
- Log files **do not** contain: revenue figures, net income, KPI values, or any cell content.
- Log files should be stored on access-controlled drives and rotated by policy.

## Threat Model

| Threat                    | Mitigation                                               |
| ------------------------- | -------------------------------------------------------- |
| Data exfiltration via API | No external API calls; blocked at code and network level |
| Data persistence          | Temp files deleted immediately; no database              |
| Injection via Excel       | `openpyxl` parses as data only; no macro execution     |
| PPTX macro injection      | `python-pptx` writes OOXML only; no VBA macros         |
| Unauthorised access       | Deploy on VPN/intranet with Streamlit auth               |
| Log leakage               | Logs contain no financial data                           |

## Recommended Controls for Production Deployment

1. Run inside a Docker container with no outbound internet access.
2. Mount `outputs/reports/` and `logs/` as external volumes for audit trail.
3. Enable OS-level audit logging for file access on the server.
4. Rotate log files weekly; archive for 12 months per typical PE firm policy.
5. Conduct quarterly review of the dependency list (`requirements.txt`) for CVEs.
