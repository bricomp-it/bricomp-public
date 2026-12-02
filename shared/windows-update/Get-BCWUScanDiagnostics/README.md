# Get-BCWUScanDiagnostics

**Version:** 1.4.0  
**Author:** BriComp IT Consulting Services — [bricomp.com](https://bricomp.com)

A read-only Windows Update diagnostic that answers one question in a single run: **why does Windows Update say there is nothing to install?**

The Settings page is a poor place to answer that. "You're up to date" does not tell you whether the scan succeeded, whether a policy is steering it, or whether the device is simply current on a build number you did not expect. And on devices where another program installs updates through the Windows Update API, **Settings > Windows Update > Update history** lists only a fraction of what was actually installed.

This script asks the Windows Update Agent directly, reads every place update policy can come from (and who set each MDM value), checks the network path to Windows Update, and summarizes the device's real update history. It was built for Microsoft Teams Rooms on Windows, where all of the above apply at once, but it runs on any Windows 10 or Windows 11 device.

---

## Requirements

- Windows PowerShell 5.1
- Windows 10 or Windows 11
- Must run **elevated** — enforced by `#Requires -RunAsAdministrator`
- Network access to Windows Update for the scans and the TLS check, and UDP 123 to `time.windows.com` for the clock check
- Microsoft Defender cmdlets for the definitions section (optional — the section reports the error and the rest of the run continues)

The script makes **no configuration changes**. It runs ordinary Windows Update scans and writes its report, plus the decoded Windows Update log, to the output folder.

---

## What It Collects

| Section | What it shows |
|---|---|
| Operating system | Edition, version, build and revision (UBR), last boot |
| Teams Rooms app | `Microsoft.SkypeRoomSystem` version, if installed |
| Policy locations | Every value under the Group Policy key, the `AU` key, the MDM `PolicyManager` key, the effective `PolicyState`, and both pause-state keys |
| Policy sources | For each MDM value, which provider set it — Intune, ConfigMgr, the WMI bridge, or an unidentified provider — resolved from the enrollment records |
| Update services | Services registered with the Windows Update Agent, and which one is the default |
| Searches | Three searches through the Windows Update Agent COM API, each with result code, HRESULT and elapsed time (see below) |
| Update history | Windows, driver and other updates with the **program that installed each one**, a per-installer summary, every entry that did not succeed, and Microsoft Store app installs summarized |
| Defender definitions | The definition version Defender is running and when it was last updated (`Get-MpComputerStatus`), plus counts and the three most recent from the update history |
| Installed hotfixes | `Get-HotFix`, newest 10 |
| Events | The newest 50 `WindowsUpdateClient/Operational` events |
| Proxy | WinHTTP proxy, and the BITS proxy for LocalSystem and NetworkService |
| TLS | The certificate issuer presented by two Windows Update endpoints over a direct connection — a non-Microsoft issuer means something in the path is decrypting the traffic |
| Time, disk, reboot, services | Clock offset against `time.windows.com`, free space, pending-reboot indicators, and the state of the update-related services |
| WindowsUpdate.log | Decoded with `Get-WindowsUpdateLog` (skip with `-SkipWindowsUpdateLog`) |
| Findings | Plain-language conclusions drawn from everything above |

---

## Parameters

| Parameter | Type | Required | Description |
|---|---|---|---|
| `-OutputPath` | String | No | Folder for the report and decoded log. Default `<SystemDrive>\Temp\BC-WUScanDiag`. |
| `-SkipWindowsUpdateLog` | Switch | No | Skip `Get-WindowsUpdateLog`, which can take a minute or two. |

---

## Usage

From an elevated PowerShell prompt:

```powershell
.\Get-BCWUScanDiagnostics.ps1
```

On a Teams Rooms device, switch to Admin mode, open an elevated prompt, and run:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Get-BCWUScanDiagnostics.ps1
```

### Output

```
<OutputPath>\<COMPUTER>_WUScanDiag_<timestamp>.txt       the report
<OutputPath>\<COMPUTER>_WindowsUpdate_<timestamp>.log    decoded WindowsUpdate.log
```

The report is also written to the console as it runs.

---

## Reading the Results

### The three searches

| Search | What it asks |
|---|---|
| 1 | Default update source, not installed, not hidden — what Settings would show |
| 2 | Default update source, not installed, **hidden** — updates someone hid, which never appear in Settings |
| 3 | Windows Update directly (`ServerSelection=2`), not installed, hidden or not |

| Outcome | What it means |
|---|---|
| A search returns an HRESULT | The problem is the path — proxy, TLS interception, clock, or a damaged update component — not what is being offered |
| Search 2 finds an update | It was hidden on this device |
| Search 3 finds more than searches 1 and 2 combined | The default update service or a scan-source policy is steering scans away from Windows Update |
| All succeed and find nothing | Compare the build with the latest release for that Windows version. If it matches, there is nothing to install. If it is behind, the answer is in the policy summary or the decoded log |

### Findings the script can raise

- **OS is 23H2** — no longer serviced; no further cumulative updates exist for it
- **Default update service is not Windows Update or Microsoft Update**
- **TLS issued by a non-Microsoft CA**, or the TLS handshake failed
- **A search failed**, with its HRESULT
- **Hidden updates exist**
- **Windows Update direct found more than the default source**
- **All scans succeeded and returned nothing**, with the build to compare
- **Hotpatch is enabled**, with the provider that set it (see below)
- **Feature version set by Intune or ConfigMgr** on a Teams Rooms device
- **Defender definitions older than 24 hours**, or the most recent definition install did not succeed
- **Updates that failed in the last 7 days** with no later successful install of the same update

### Policy source labels

| Label | Meaning |
|---|---|
| `Intune (MDM enrollment)` | Enrollment `ProviderID` is `MS DM Server` |
| `ConfigMgr client (WMI bridge)` | Enrollment `ProviderID` is `WMI_Bridge_SCCM_Server` and the ConfigMgr client (`CcmExec`) is installed |
| `WMI bridge, ConfigMgr ID (no ConfigMgr client)` | Same `ProviderID`, but no ConfigMgr client on the device |
| `WMI bridge (script or management agent)` | Enrollment `ProviderID` is `WMI_Bridge_Server` |
| `Unknown (enrollment has no ProviderID)` | An enrollment record exists but names no provider |
| `Unknown (no enrollment key)` | No enrollment record for that provider |

---

## Notes for Teams Rooms on Windows

These are observations from Teams Rooms devices we manage, not Microsoft documentation unless a link says otherwise.

- **Update history in Settings is not the record.** The Teams Rooms Pro agent (`ServicePortalAgent.exe`) installs Windows updates, drivers and Defender definitions through the Windows Update API. Those installs do not appear in Settings > Update history. The report's per-installer table shows who actually installs updates on the device.
- **The Teams Rooms app holds feature updates.** Microsoft documents that the app uses Windows Update for Business policy to delay Windows feature updates during validation. On the devices we have examined, `TargetReleaseVersion` and `ProductVersion` are written through the WMI bridge with no ConfigMgr client present, which the report labels `WMI bridge, ConfigMgr ID (no ConfigMgr client)`. Leave those alone. If Intune or ConfigMgr sets them instead, the script raises a finding.
- **Hotpatch changes the build number.** Starting with the May 2026 security update, Windows Autopatch turned on hotpatch by default for eligible Intune-managed devices that are not in a quality update policy. In hotpatch months a device installs the hotpatch update instead of the standard cumulative update, so its build will not match the standard Patch Tuesday build. Compare it against the [hotpatch release notes](https://support.microsoft.com/en-US/servicing/os/hotpatch/windows-11/2025/release-notes-for-hotpatch-on-windows-11-enterprise-version-25h2) for that Windows version instead. On the devices we have examined, the hotpatch value shows as `Unknown (enrollment has no ProviderID)`.
- **`NoAutoUpdate = 1` is normal here.** We have found it under the `AU` policy key on Teams Rooms devices regardless of how they are managed, and updates still install because the Pro agent drives them. Do not remove it just because the report lists it.

---

## What This Script Does Not Do

- **Fix anything** — it is diagnostic only
- **Test through a configured proxy** — the TLS check connects directly to `fe3cr.delivery.mp.microsoft.com` and `slscr.update.microsoft.com` on TCP 443, so it shows what the device sees without a proxy in the path
- **Explain every applicability decision** — when an update is not offered, the reason is in the decoded `WindowsUpdate.log`, which the script collects but does not interpret

---

## Signature and Execution Policy

The script is Authenticode-signed with the BriComp Computers, LLC code signing certificate (DigiCert). Verify before running:

```powershell
Get-AuthenticodeSignature .\Get-BCWUScanDiagnostics.ps1 | Select-Object Status, SignerCertificate
```

Expect `Valid`, signed by `CN="BriComp Computers, LLC"`. `-ExecutionPolicy Bypass` applies only to that one PowerShell process and does not work where execution policy is enforced by Group Policy; see the [Repair-BCDesktopConnectorSyncRoot README](../../utils/Repair-BCDesktopConnectorSyncRoot/README.md#signature-and-execution-policy) for the full explanation of publisher trust prompts and Group Policy environments.

---

## License

MIT License — see [LICENSE](LICENSE) for details.
