# Ostlake Vault 4.2 release notes

Release date for the mainland China region: 3 November 2026.

## Before you upgrade

Check who holds the Compliance Admin role. From 4.2, Owners can no longer release legal holds; only Compliance Admins can. If no one in your organisation is a Compliance Admin, an Owner or Security Admin should assign the role before you next need to release a hold.

Update every Ostlake agent to version 7.4 or later before 3 November; backups from older agents fail after the upgrade. Tell your Operators that they can no longer restore to the original location: an Owner or Backup Admin must do it for them.

The upgrade runs between 01:00 and 05:00 (UTC+8) on 3 November. Backups scheduled in that window start when the upgrade finishes, and restores that are already running finish first. The console is read-only for about 20 minutes during the window.

## New

### Purge

Purge permanently erases a backup and every copy of it. It is for data that must not stay in Ostlake Vault, for example data you were never allowed to back up, or a person's data after their erasure request has been approved. On SSD-backed vault storage, Purge meets the purge method of NIST SP 800-88, *Guidelines for Media Sanitization*.

Every purge follows the two-person rule: an Owner or Backup Admin requests it, and a Compliance Admin other than the requester approves it within 72 hours. We purge the backup within 24 hours of approval, and you can download a certificate of sanitization for 30 days afterwards. Requests are on the new **Purge requests** page.

A purged backup doesn't go to **Recently deleted**. No one can recover it, including Ostlake Support.

### Recover replaces Undelete

The **Undelete** action is now **Recover**. An Owner or Backup Admin can bring a deleted backup back from **Recently deleted** within 14 days. Operators can no longer do this.

### Legal holds on cloud volumes

Legal holds now cover cloud volumes. A hold on a cloud volume also covers the snapshots we took of it, but not snapshots you took yourself.

### Remove files that aren't in the backup

When you restore to the original location, you can now select **Also remove files that aren't in the backup**. Files removed this way skip **Recently deleted** and can't be recovered.

## Changed

- Retention lock can no longer be turned off once it is on, even within the first 7 days. No one can delete a locked backup before it expires, including Ostlake Support.
- Only a Compliance Admin can release a legal hold. Owners can no longer do this.
- Operators can restore to another location only. To restore to the original location, they must ask an Owner or Backup Admin.
- Security Admins can now reset a user's MFA. Before 4.2, only Owners could.
- An expired backup now goes to **Recently deleted** first, like a deleted one, instead of being deleted at once.
- Releasing a hold on a backup that is past its expiry date now moves the backup to **Recently deleted** instead of deleting it at once.
- **Reset to defaults** now applies to future backups only, and you can't use it while retention lock is on.

## API

- New `purge-requests` endpoints let an Owner or Backup Admin request a purge, and a Compliance Admin approve or reject one, through the API. The two-person rule applies as in the console: a token can't approve a request made with the same user's credentials.
- The `legal-holds` endpoints now accept cloud volumes as well as file servers.
- `GET /backups` now returns `recently_deleted_until` for a backup in **Recently deleted**: the time after which we delete it permanently.
- API tokens created before 4.2 keep working. Tokens still expire after 90 days.

## Agents

- The Ostlake agent must be at version 7.4 or later to back up to a 4.2 vault. Older agents keep their schedules but their backups fail until you update them; the console shows **Agent offline** for them only if they stop reporting.
- Agent 7.4 restores file permissions on Windows file servers more reliably when the destination is on the same server.

## Fixed

- Restores to another location no longer fail when the folder path contains spaces.
- The audit log export now includes the matter name for legal hold events.
- Toasts no longer show times in UTC when your time zone is set to Asia/Shanghai.
- The **Legal holds** page no longer lists a released hold as open until you refresh the page.
- Deleting a source no longer leaves its schedule running for up to an hour.
- The weekly summary email now counts failed retries once, not twice.

## Known issues

- On the **Restore jobs** page, a restore that is waiting for an agent shows the status **Backing up…**. Only the status is wrong; the restore runs normally.
- When a purge is requested through the API, the confirmation email doesn't show the requester's name. The audit log shows it.

## Deprecated

- The `undelete` API endpoint is deprecated and will be removed in 4.4. Use `recover` instead.

## Documentation

The admin guide has a new chapter, *Deletion and sanitisation*, and updated chapters on retention and legal hold, on restore and recovery, on roles and permissions, and on vaults and encryption.
