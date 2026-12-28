# Deletion and sanitisation

A backup leaves Ostlake Vault in one of three ways: it expires, someone deletes it, or someone purges it. A whole vault can also be deleted. This chapter explains what each of these does to the data, who can do it, and how it compares with the methods in NIST Special Publication 800-88, *Guidelines for Media Sanitization* (Revision 2, September 2025), which many customers' records policies cite.

## Expiry and deletion

When a backup expires, or when an Owner or Backup Admin deletes it, it moves to **Recently deleted**. It stays there for 14 days. During that time an Owner or Backup Admin can select **Recover** to bring it back, with its original expiry date and any legal hold it had.

To delete a backup, open it and select **Delete backup**. You can't delete a backup that is on legal hold or under retention lock. Operators, Compliance Admins, Security Admins and Auditors can't delete backups at all.

After 14 days in **Recently deleted**, we delete the backup permanently. We remove its index entries and release its blocks for reuse in the vault, so the data can no longer be reached through Ostlake Vault or its API. We don't overwrite the blocks when we delete a backup this way.

## Purge

Purge is for data that must not stay in Ostlake Vault any longer than it takes to remove it: for example, data that your organisation was never allowed to back up, or a person's data after their erasure request has been approved. A purged backup doesn't go to **Recently deleted**, and no one can recover it, including Ostlake Support.

### The two-person rule

Every purge needs two people:

1. An Owner or Backup Admin selects **Request purge** and enters the reason.
2. A Compliance Admin who is not the requester reviews the request and selects **Approve purge** within 72 hours. If no one approves it in that time, the request expires and nothing is purged.
3. Once the request is approved, we purge the backup within 24 hours. An approved purge can't be cancelled, by you or by us.

Until the request is approved, the requester can cancel it on the **Purge requests** page. Backups on legal hold or under retention lock can't be purged: the hold must be released, or the backup must expire, first.

### How Purge works

When a purge runs, the service writes zeros over every block that the backup occupies in the vault, using the vault volume's standard write interface. It then deletes the backup's index entries and its copy in the secondary region, and records the purge in the audit log. Vault storage is SSD-based in every region.

Purge doesn't touch snapshots on your own storage. If your policies require it, you must delete those snapshots yourself, in your storage system.

When the purge is complete, the requester and the approver receive an email, and the **Purge requests** page offers a certificate of sanitization for download for 30 days. The certificate records the backup, the requester, the approver, the time of the purge and the technique used. After 30 days we don't keep a copy, so download it if your records policy requires it.

### Certificates of sanitization

A certificate is a PDF signed with Ostlake's signing key. It names the vault, the backup and the source it came from, the requester and the approver with the times of the request and the approval, the time the purge finished, and the technique: zeros written over every block, index entries removed, secondary copy removed. It doesn't name a sanitization method; your records officer decides whether the technique meets the method that your policy requires.

You can check a certificate's signature at any time with the public key on the **Purge requests** page, even after we have stopped offering the certificate for download.

## Deleting a vault

Each vault is encrypted with its own key. When an Owner deletes a vault, we destroy the vault's key in our key management service. Every backup in the vault becomes unreadable at once, whatever its retention, and no one can restore or recover it. You can't delete a vault that holds a backup on legal hold or under retention lock.

## Erasure requests

When a person asks your organisation to erase their personal data, Ostlake Vault can erase only whole backups. It can't remove one person's files from a backup and keep the rest. Restore the files that you must keep to another location first, then request a purge of the backup.

If the backup is on legal hold, your legal team decides whether the hold or the request comes first. Until a Compliance Admin releases the hold, the backup can't be purged. If the backup is under retention lock, it can't be purged before it expires, whatever the request says. Record the request and the backup's expiry date, and tell the person when their data will be deleted: 14 days after the expiry date, when we delete the backup permanently from **Recently deleted**.

## The audit trail

Every expiry, deletion, recovery, purge request, approval, rejection and purge is recorded in the audit log, with the user, the time and the backup. Audit events are kept for 400 days, so that you can show what happened to a backup after it is gone. Owners, Compliance Admins, Security Admins and Auditors can export the log.

## The SP 800-88 methods

SP 800-88 defines three sanitization methods: clear, purge and destroy. Its glossary (Appendix A) defines them, and the cryptographic erase technique, as follows:

- Clear: "A method of sanitization that applies logical techniques to sanitize data in all user-addressable storage locations for protection against simple, non-invasive data recovery techniques using the same interface that is available to the user."
- Purge: "A method of sanitization that applies physical or logical techniques to render target data recovery infeasible using state-of-the-art laboratory techniques."
- Destroy: "A method of sanitization that renders target data recovery infeasible using state-of-the-art laboratory techniques and results in the subsequent inability to use the media to store data."
- Cryptographic erase: "A purge sanitization technique in which key sanitization is applied to one or more keys providing confidentiality protections for the encrypted target data, making recovery of the decrypted target data infeasible."

SP 800-88 also advises that "When possible, the purge sanitization method should be used instead of the clear sanitization method" (Sec. 3.1.2). Which method your data needs is your organisation's decision: once the information has been categorized and the risk to confidentiality assessed, "The organization can then choose the appropriate method of sanitization" (Sec. 3).

## Summary

| Action | What happens to the data | Who does it | Can it be undone? |
|---|---|---|---|
| Expiry or deletion | Moves to **Recently deleted**; after 14 days, its index entries are removed and its blocks released for reuse | We do, after 14 days | Yes, by recovering it within 14 days |
| Purge | Its blocks are overwritten with zeros; its index entries and its secondary copy are removed | We do, within 24 hours of approval | No |
| Deleting a vault | The vault's key is destroyed; every backup in the vault becomes unreadable | We do, when an Owner deletes the vault | No |

## What you must do yourself

- Delete the snapshots on your own storage that you no longer need. Purge and vault deletion don't touch them.
- Sanitize any copies of the data that you exported or restored outside Ostlake Vault.
- Download and keep the certificates of sanitization that your records policy requires.
