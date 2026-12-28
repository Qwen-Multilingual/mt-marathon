# Roles and permissions

Every user has one role. An Owner assigns roles on the **Users and roles** page.

## Roles

- Owner: everything.
- Backup Admin: runs, restores, deletes and undeletes backups, and manages policies.
- Operator: runs backups, restores them and undeletes them.
- Compliance Admin: places and releases legal holds and turns on retention lock. Can't restore or delete.
- Security Admin: manages users and roles. Can't see backup contents.
- Auditor: sees everything, changes nothing, and exports the audit log.

## What each role can do

| Action | Owner | Backup Admin | Operator | Compliance Admin | Security Admin | Auditor |
|---|---|---|---|---|---|---|
| Run a backup | Yes | Yes | Yes | No | No | No |
| Restore to another location | Yes | Yes | Yes | No | No | No |
| Restore to the original location | Yes | Yes | Yes | No | No | No |
| Delete a backup | Yes | Yes | No | No | No | No |
| Undelete a backup | Yes | Yes | Yes | No | No | No |
| Place a legal hold | Yes | No | No | Yes | No | No |
| Release a legal hold | Yes | No | No | Yes | No | No |
| Turn on retention lock | Yes | No | No | Yes | No | No |
| Manage users and roles | Yes | No | No | No | Yes | No |
| Reset a user's MFA | Yes | No | No | No | No | No |
| Export the audit log | Yes | No | No | Yes | Yes | Yes |

## Rules that apply to every role

- No one can delete a backup on legal hold, whatever their role.
- When a user leaves, an Owner or Security Admin must remove them on the day they leave.
- The last Owner can't be removed. Make another user an Owner first.
- Ostlake Support can't see your backups' contents and can't change roles. They act only on a support case that you open, and only with an Owner's approval.

## Signing in

Users sign in through the identity provider that your organisation connects to Ostlake Vault. An Owner connects the identity provider on the **Settings** page.

Every user must set up MFA at their first sign-in. If a user loses their device, an Owner resets their MFA, and the user sets it up again at their next sign-in. We never reset MFA on a customer's behalf.

A session ends after 12 hours, or after 30 minutes without activity.
