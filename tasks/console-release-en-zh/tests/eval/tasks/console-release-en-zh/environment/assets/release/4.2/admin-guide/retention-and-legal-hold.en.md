# Retention and legal hold

Ostlake Vault keeps each backup for the retention period that its policy sets. Two controls can keep a backup longer than that, or stop anyone from removing it early: retention lock and legal hold. This chapter explains how they differ and who can use them.

## Retention policies

A retention policy sets how long Ostlake Vault keeps the backups of the sources it covers. Each source belongs to one policy. When a backup reaches the end of its retention period, it expires and moves to **Recently deleted**, like a backup that someone deletes.

To create a policy, go to **Retention policies** and select **Create policy**. Set the retention period in days. The period applies to backups taken after you save the policy; backups already taken keep the expiry date they had.

### Choosing a retention period

Set each policy's retention period from your records schedule, not from the storage you have. A period that is too short loses backups you may need; one that is too long keeps personal data for longer than your own policies allow.

Most customers use three policies:

- daily backups for operations, kept for 30 days;
- monthly backups, kept for 13 months for year-end checks;
- records that a regulation names, kept for the period that the regulation sets.

A source can belong to only one policy. To keep some of its backups for longer, place a legal hold on them or move the source to a policy with a longer period. Moving a source to another policy changes the expiry dates of its future backups only.

**Reset to defaults** returns a policy's settings to the defaults: a retention period of 30 days and retention lock off. You can't reset a policy while retention lock is on. A reset applies to future backups only; backups already taken keep their expiry dates.

## Retention lock

Retention lock stops anyone from shortening a policy's retention or deleting its backups before they expire.

When retention lock is on:

- retention can be extended, but not shortened;
- no one can delete a backup before it expires, including Owners and Ostlake Support;
- the lock can't be turned off.

Only an Owner or a Compliance Admin can turn on retention lock. Use it where a regulation requires records to be kept unaltered for a fixed period.

## Legal hold

A legal hold keeps specific backups for a legal matter, such as litigation or an investigation, whatever their retention policy says. A backup on hold doesn't expire, and no one can delete or purge it, until the hold is released.

A hold covers the backups you select when you place it. It doesn't cover backups taken later, unless you select **Include future backups**.

In 4.2, holds can also cover cloud volumes. A hold on a cloud volume covers the volume's backups and the snapshots we took of it. It doesn't cover snapshots you took yourself; those stay under your control.

### Placing a hold

To place a hold, go to **Legal holds**, select **Place hold**, choose the backups or sources and enter the matter name. Owners and Compliance Admins can place holds.

### What a hold records

Each hold records its matter name, who placed it and when, and every backup it covers. If you select **Include future backups**, each new backup of the covered sources is added to the hold when it completes, and each addition is recorded in the audit log.

### Releasing a hold

Only a Compliance Admin can release a legal hold. No other role can, including Owner and Security Admin. To release one, open it on the **Legal holds** page and select **Release hold**.

When you release a hold, each backup it covered follows its retention policy again. A backup that is already past its expiry date moves to **Recently deleted** at once. An Owner or Backup Admin can recover it there for 14 days; after that, we delete it permanently.

### Holds and restores

A hold doesn't stop anyone restoring from the backups it covers. Restores from held backups are recorded in the audit log with the matter name.

### Holds and Recently deleted

A backup that is already in **Recently deleted** can't be placed on hold. An Owner or Backup Admin must recover it first, within its 14 days there; then a hold can be placed on it.

### Reviewing holds

Review open holds at least once a quarter with your legal team. The **Legal holds** page lists each hold's matter, who placed it and when, and the backups it covers. Auditors can see the page but can't change anything on it.

## Legal hold or retention lock?

| | Legal hold | Retention lock |
|---|---|---|
| What it keeps | The backups you select | Every backup in a policy |
| How long | Until a Compliance Admin releases it | Until each backup expires |
| Who turns it on | An Owner or a Compliance Admin | An Owner or a Compliance Admin |
| Can it end early? | Yes: a Compliance Admin releases it | No |
| Blocks deletion and purge | Yes | Yes, until each backup expires |
