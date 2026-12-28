# Vaults and encryption

A vault is where Ostlake Vault stores backups. Each vault lives in one region, keeps a second copy of every backup in a secondary region, and is encrypted with its own key. This chapter explains how to create and manage vaults and what we do with their keys.

## Creating a vault

To create a vault, go to **Vaults** and select **Create vault**. Choose a name, the region and the retention policies that will store backups in it. The region can't be changed later.

In the mainland China region, every vault and its secondary copy stay in mainland data centres. We don't copy backups out of the region, and Ostlake staff outside the region can't read them.

## Storage and copies

Vault storage is SSD-based. Every backup is written to the vault's primary region first; we then copy it to the secondary region within 15 minutes. If the primary region is unavailable, restores run from the secondary copy automatically.

The **Vaults** page shows the storage that each vault uses. Backups in **Recently deleted** still count toward a vault's storage until we delete them permanently, 14 days after they were deleted or expired.

A vault's status is **Healthy** when both copies are current, and **Degraded** when the secondary copy is more than an hour behind. A degraded vault still accepts backups and restores; we bring the secondary copy up to date without any action from you.

### Vault limits

Each account can have up to 20 vaults. A vault can hold any number of backups; the only limit is the storage that your contract includes. When a vault reaches 90% of its storage, we email the Owners; at 100%, new backups to it fail until storage is freed or added.

## Encryption keys

Each vault is encrypted with its own data key, which our key management service wraps with a key-encryption key held in a hardware security module in the same region. Data keys never leave the region, and no Ostlake or Yanting employee can export them.

We rotate each vault's key-encryption key every 12 months. Rotation doesn't re-encrypt backups and doesn't interrupt backups or restores.

### Customer-managed keys

If your organisation must hold its own keys, an Owner can connect a customer-managed key from your own key management service, on the vault's **Settings** tab.

With a customer-managed key, you control the key-encryption key. If you disable it, every backup in the vault is unreadable until you enable it again; if you delete it, they are unreadable for good. We can't recover a vault whose customer-managed key you have deleted.

## Deleting a vault

Only an Owner can delete a vault, and only while it holds no backup on legal hold or under retention lock. When a vault is deleted, we destroy its data key, which makes every backup in it unreadable at once; the chapter on deletion and sanitisation explains what that means.

Deleting a vault can't be undone. Before you delete one, check on the **Backups** page that no source still writes to it.

## Moving backups between vaults

You can't move a backup from one vault to another. To change the vault that a source uses, edit the source's policy: new backups go to the new vault, and existing backups stay in the old one until they expire.
