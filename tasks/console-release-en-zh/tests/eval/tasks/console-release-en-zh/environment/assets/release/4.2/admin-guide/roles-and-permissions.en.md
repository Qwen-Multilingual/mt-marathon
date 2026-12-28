# Roles and permissions

Every user has one role. An Owner or Security Admin assigns roles on the **Users and roles** page.

## Roles

- Owner: everything except releasing legal holds and approving purges.
- Backup Admin: runs, restores, deletes and recovers backups, manages policies and requests purges.
- Operator: runs backups and restores them to another location.
- Compliance Admin: places and releases legal holds, turns on retention lock and approves purges. Can't restore or delete.
- Security Admin: manages users, roles and MFA. Can't see backup contents.
- Auditor: sees everything, changes nothing, and exports the audit log.

## What each role can do

| Action | Owner | Backup Admin | Operator | Compliance Admin | Security Admin | Auditor |
|---|---|---|---|---|---|---|
| Run a backup | Yes | Yes | Yes | No | No | No |
| Restore to another location | Yes | Yes | Yes | No | No | No |
| Restore to the original location | Yes | Yes | No | No | No | No |
| Delete a backup | Yes | Yes | No | No | No | No |
| Recover a deleted backup | Yes | Yes | No | No | No | No |
| Request a purge | Yes | Yes | No | No | No | No |
| Approve a purge | No | No | No | Yes | No | No |
| Place a legal hold | Yes | No | No | Yes | No | No |
| Release a legal hold | No | No | No | Yes | No | No |
| Turn on retention lock | Yes | No | No | Yes | No | No |
| Manage users and roles | Yes | No | No | No | Yes | No |
| Reset a user's MFA | Yes | No | No | No | Yes | No |
| Export the audit log | Yes | No | No | Yes | Yes | Yes |

## Rules that apply to every role

- No one can approve their own purge request.
- No one can delete or purge a backup on legal hold, whatever their role.
- When a user leaves, an Owner or Security Admin must remove them on the day they leave.
- The last Owner can't be removed. Make another user an Owner first.
- Ostlake Support can't see your backups' contents and can't change roles. They act only on a support case that you open, and only with an Owner's approval.

## Signing in

Users sign in through the identity provider that your organisation connects to Ostlake Vault. An Owner or Security Admin connects the identity provider on the **Settings** page.

Every user must set up MFA at their first sign-in. If a user loses their device, an Owner or Security Admin resets their MFA, and the user must set it up again at their next sign-in. We never reset MFA on a customer's behalf.

A session ends after 12 hours, or after 30 minutes without activity.

## Reviewing access

Review who holds each role at least once a quarter. Pay most attention to the roles that can remove data: Owners and Backup Admins can delete backups and request purges, and Compliance Admins approve purges and release legal holds. Keep at least two Compliance Admins, so that one can approve a purge or release a hold when the other is away; a request that no Compliance Admin approves within 72 hours expires.

## Custom roles

Custom roles combine permissions from the table above. A custom role can't combine requesting a purge with approving one, or releasing a legal hold with deleting backups.
