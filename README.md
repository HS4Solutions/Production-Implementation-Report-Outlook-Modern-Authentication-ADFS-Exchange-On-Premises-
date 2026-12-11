# Outlook Modern Authentication via AD FS for Exchange On-Premises

Change implementation runbook. This README summarizes the full report
(*Production Implementation Report: Outlook Modern Authentication (ADFS + Exchange On-Premises)*).
Use the PDF for the complete commands and sign-off.

| | |
|---|---|
| **Environment** | AD FS (`sts.tawuntest.local`), Exchange On-Premises, Outlook clients (Windows, iOS, macOS) |
| **Status** | Ready for review / change approval |
| **Goal** | Enable OAuth 2.0 Modern Authentication for Outlook against Exchange On-Premises, with AD FS as the identity provider. Replaces legacy Basic/NTLM-style sign-in with token-based sign-in that supports MFA and conditional access rules. |

---

## 1. Scope

The change has three parts, executed in this order:

| Part | Scope | Where it runs |
|------|-------|---------------|
| 1 | AD FS application group, scopes, native clients, Web API relying parties, permission grants | AD FS server (primary node) |
| 2 | Registry settings that trust AD FS and enable Modern Auth in Outlook | Windows client machines |
| 3 | Exchange authentication policies, virtual directories, AD FS Auth Server, user enablement | Exchange Management Shell |

In the implementation plan below, Exchange (Phase 2) is configured **before** the client settings (Phase 3), so the server side is ready first.

## 2. Prerequisites

- AD FS 2019 or later (Windows Server 2019+), healthy farm, valid certificate on the STS.
- Exchange Server 2019 CU13 or later, all Mailbox servers on the same CU.
- Outlook for Windows (Microsoft 365 Apps, current 16.0 build), Outlook for iOS/Android, iOS/macOS native mail.
- DNS and certificates for `autodiscover.<domain>` and `mail.<domain>` valid and trusted by clients.
- Rights: AD FS admin, Organization Management in Exchange, local admin or GPO/Intune rights for client settings.
- An approved pilot group and maintenance window.

**Placeholders to replace:** `<ADFS-FQDN>` (= `sts.tawuntest.local`), `<MAIL-FQDN>`, `<AUTODISCOVER-FQDN>`.

## 3. Corrections made to the original commands

The report fixes these errors from the source commands:

1. Exchange FQDN array contained stray `%22` URL-encoded quotes. It must be a clean two-element array.
2. Registry path `HKCU:\HKEY_CURRENT_USER\Software\...` is wrong. Use `HKCU:\Software\Microsoft\Office\16.0\Outlook\Security`.
3. `ForceAutoLogonLevel` is not part of the standard Modern Auth setup. Treat it as optional, test it in the pilot, and omit it if not required.
4. The `Identity` registry key may not exist. Create it before setting the value.
5. `New-AuthServer` merged two URLs into one command. Use a single `-AuthMetadataUrl`.
6. For the Block Modern Auth policy, verify parameter names on your build with `Get-Command New-AuthenticationPolicy -Syntax` in a lab first.

## 4. Implementation plan

### Phase 0: Backup and baseline
- **AD FS server:** export `Get-AdfsProperties`, `Get-AdfsApplicationGroup` and `Get-AdfsScopeDescription` to `C:\Backup`.
- **Exchange Management Shell:** export `Get-OrganizationConfig` (Auth/OAuth2 settings), `Get-AuthenticationPolicy`, `Get-AuthServer`, and the `Mapi`, `WebServices`, `Oab`, `Autodiscover`, `ActiveSync` virtual directories.
- Take a snapshot or system state backup of the AD FS server and an IIS configuration backup on each Exchange server.

### Phase 1: AD FS configuration (primary node, elevated PowerShell)
1. Create the application group `Outlook` (`New-AdfsApplicationGroup`).
2. Add scope descriptions: `EAS.AccessAsUser.All`, `EWS.AccessAsUser.All`, `offline_access`.
3. Register two native client applications:
   - **Outlook - Native application** (ID `d3590ed6-52b3-4102-aeff-aad2292ab01c`)
   - **iOS and macOS - Native mail application** (ID `f8d98a96-0999-43f5-8af3-69971c7bb423`)
4. Register the Exchange Web API relying parties for the autodiscover and mail FQDNs, with issuance transform rules (SID, UPN, `appidacr`, and `scp` claims for `user_impersonation`, EAS, EWS and `offline_access`). Access control policy: `Permit Everyone`.
5. Grant both clients permission to the Web APIs (`Grant-AdfsApplicationPermission`) with the listed scopes.
6. **Validate:** `Get-AdfsApplicationGroup`, `Get-AdfsNativeClientApplication`, `Get-AdfsApplicationPermission`. Confirm on a secondary node.

> **Security note:** `Permit Everyone` is acceptable for a pilot. For production, use an access control policy that requires MFA or restricts by group.

### Phase 2: Exchange configuration (Exchange Management Shell)
1. **Check virtual directories.** OAuth must appear in the authentication methods on **every server and all five** virtual directories (MAPI, EWS, OAB, Autodiscover, ActiveSync). If missing, add it with the matching `Set-*VirtualDirectory` cmdlet and **keep existing methods**.
2. **Create the AD FS Auth Server:**
   ```powershell
   New-AuthServer -Type ADFS -Name MyADFSServer -AuthMetadataUrl https://sts.tawuntest.local/federationmetadata/2007-06/federationmetadata.xml
   Set-AuthServer -Identity MyADFSServer -IsDefaultAuthorizationEndpoint $true
   Set-OrganizationConfig -OAuth2ClientProfileEnabled $true
   ```
   The metadata URL must be reachable and trusted from every Exchange server.
3. **Create authentication policies:** `New-AuthenticationPolicy "Allow Modern Auth"`.
   Optional hardening: a `Block Modern Auth` policy, set as the organization default **only after** pilot users are on the Allow policy.
4. **Restart services:** recycle the relevant application pools (or `iisreset` in the window) on each Exchange server.

### Phase 3: Client configuration (GPO, Intune or login script)
1. **HKLM (admin):** trust the AD FS URL under `HKLM:\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains`. Add `https://sts.tawuntest.local/` and `https://sts.tawuntest.local`.
2. **HKCU (per user):** `HKCU:\SOFTWARE\Microsoft\Office\16.0\Common\Identity`, `EnableExchangeOnPremModernAuth = 1` (DWord).
3. **Optional:** `ForceAutoLogonLevel = 2` under `HKCU:\SOFTWARE\Microsoft\Office\16.0\Outlook\Security`. Validate in the pilot, omit if not needed.

Restart Outlook after applying. A profile restart or recreation may be needed for machines previously signed in with legacy auth.

### Phase 4: Enable users
```powershell
Set-User -Identity <user@domain> -AuthenticationPolicy "Allow Modern Auth"
```
Start with a pilot group (for example the `Modern-Auth-Pilot` distribution group), then widen. Allow about 30 to 60 minutes for policy propagation, or recycle the application pools to speed it up.

## 5. Validation and acceptance tests

| # | Test | Expected result |
|---|------|-----------------|
| 1 | Pilot user launches Outlook for Windows | Redirected to the AD FS sign-in page, then lands in the mailbox without a legacy credential prompt |
| 2 | Outlook iOS/Android and iOS/macOS native mail | AD FS sign-in appears, account connects, sync works |
| 3 | Free/busy, OAB download, shared mailbox access | All functional |
| 4 | Offline and cached-mode reconnect after token expiry | Silent refresh via `offline_access` |
| 5 | `Test-OAuthConnectivity -Service EWS -TargetUri https://<MAIL-FQDN>/ews/exchange.asmx -Mailbox <pilot user> -Verbose` | Success |
| 6 | AD FS Admin event log and Exchange HttpProxy logs | No repeated OAuth errors or 401 loops |
| 7 | Non-pilot user | Behaviour unchanged |

Tip: the Outlook Connection Status dialog (Ctrl + right-click the tray icon) should show Modern Auth as the authentication type.

## 6. Risks and mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Block Modern Auth set as org default before users are assigned the Allow policy | Users or services lose access | Assign Allow to pilot, then everyone, and only then set the org default. Keep service accounts and non-Modern-Auth apps on an explicit policy |
| OAuth missing on one Exchange server or virtual directory | Intermittent failures depending on which server answers | Complete Step 2.1 on every server and re-verify |
| AD FS metadata URL unreachable or certificate not trusted by Exchange | Auth Server cannot validate tokens | Test the URL from each Exchange server before `New-AuthServer` |
| Identifier mismatch (trailing slash, wrong FQDN) | Token requests fail with invalid resource | Match Web API identifiers to the exact URLs clients use |
| Over-broad `Permit Everyone` policy | Weaker access control | Move to an MFA or group-scoped policy after the pilot |
| Registry changes pushed to unsupported Office builds | Outlook ignores or misbehaves | Verify Office version compliance before rollout |

## 7. Rollback plan

Staged from the user outward so mail flow is restored quickly:

1. **Users:** `Set-User -Identity <user> -AuthenticationPolicy $null`.
2. **Org default:** `Set-OrganizationConfig -DefaultAuthenticationPolicy $null`.
3. **Exchange:** `Set-OrganizationConfig -OAuth2ClientProfileEnabled $false`, then `Remove-AuthServer -Identity MyADFSServer` and `Remove-AuthenticationPolicy` for the two new policies, then recycle the application pools.
4. **Clients:** set `EnableExchangeOnPremModernAuth` to 0 (or delete it), delete `ForceAutoLogonLevel` if set, and remove the `AuthTrustedDomains` keys if no longer needed.
5. **AD FS:** `Remove-AdfsApplicationGroup -TargetApplicationGroupIdentifier "Outlook"` (removes the child applications), then remove the three custom scope descriptions with `Remove-AdfsScopeDescription`.

Use the Phase 0 baseline files to confirm the environment matches its prior state.

## 8. Suggested change schedule

| Stage | Activity | Owner |
|-------|----------|-------|
| T-7 days | Lab test, review corrections, approve change | Messaging and Identity teams |
| T-1 day | Backups and baselines (Phase 0), communication to pilot users | Messaging team |
| Window, part A | Phase 1 (AD FS), then Phase 2 (Exchange) | Identity, then Messaging |
| Window, part B | Phase 3 (client deployment) and Phase 4 (pilot users) | Endpoint and Messaging |
| T+1 to T+7 days | Monitor, validate, widen rollout, decide on org-level blocking | Messaging team |

## 9. Sign-off

The report includes a sign-off table for: Change Owner, Identity (AD FS) Lead, Messaging (Exchange) Lead, Security, and Change Advisory Board (name, date, approval).

---

## Quick checklist

- [ ] Phase 0 backups and baselines taken
- [ ] AD FS application group, clients, Web APIs and permissions created and validated
- [ ] OAuth present on all five virtual directories on every Exchange server
- [ ] AD FS Auth Server created, metadata URL reachable from every Exchange server
- [ ] `Allow Modern Auth` policy created; **no** Block policy set as org default yet
- [ ] Client registry settings deployed to pilot machines
- [ ] Pilot users assigned the Allow policy and tested (tests 1-7)
- [ ] Rollback steps reviewed and approved
