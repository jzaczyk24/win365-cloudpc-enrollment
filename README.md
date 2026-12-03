# Windows 365 Cloud PC enrollment

Enroll eligible users into one of two preconfigured Windows 365 Enterprise provisioning groups using PowerShell and Microsoft Graph. The script checks account and license eligibility, catches conflicting pool assignments, and previews membership changes before asking for confirmation.

## Setup

1. Install PowerShell 7.2 or later and the Microsoft Graph authentication module.

   ```powershell
   Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
   ```

2. In a test tenant, prepare two cloud-managed Entra security groups with assigned membership. Assign a Windows 365 Enterprise license and the intended Intune provisioning policy to each. Configure the desired network through its provisioning policy. Make sure the groups have available licenses before enrolling a batch.
3. Copy `cloudpc.config.example.json` to `cloudpc.config.json` and fill in the tenant ID, the two group object IDs, approved base license SKU IDs, and every Cloud PC SKU ID used in your tenant. The SKU list is used to detect existing Cloud PC license assignments. Keep the local configuration private.
4. Use a delegated work account with consent for `User.Read.All` and `Group.Read.All`. Writes also require `GroupMember.ReadWrite.All` and authority to change the target group's membership, such as group ownership where your tenant allows it.

## Run

```powershell
# Preview with read scopes
./Grant-CloudPc.ps1 -Upn 'alex@example.com' -Pool Standard -CheckOnly

# Prompt for the pool and UPNs, then confirm eligible membership changes
./Grant-CloudPc.ps1

# Check and preview a batch through PowerShell's WhatIf support
./Grant-CloudPc.ps1 -Upn 'alex@example.com', 'sam@example.com' -Pool StaticIP -WhatIf
```

Each result includes a status and detail. `Added` means Graph accepted the membership change. Follow license application and Cloud PC provisioning in Intune. Group names are represented by the pool labels in the script, and the network settings come from the assigned provisioning policy. Use one operator or job per user at a time, since preflight and the membership write are separate Graph requests.

## Microsoft documentation

- [Provisioning in Windows 365](https://learn.microsoft.com/en-us/windows-365/enterprise/provisioning)
- [Assign Windows 365 licenses](https://learn.microsoft.com/en-us/windows-365/enterprise/assign-licenses)
- [Add group members through Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/group-post-members?view=graph-rest-1.0)
