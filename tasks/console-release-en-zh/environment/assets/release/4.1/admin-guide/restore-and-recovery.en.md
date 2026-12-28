# Restore and recovery

Three actions in Ostlake Vault sound alike but do different things:

- **Restore** copies data out of a backup, to its original location or to another location.
- **Undelete** brings back a backup that was deleted, from **Recently deleted**.
- **Reset to defaults** returns a retention policy's settings to the defaults. It doesn't touch any backup.

## Restoring data

To restore, open a backup, select **Restore**, choose files or folders, and then choose where to restore them: **Original location** or **Another location**. Select **Start restore**. We email you when the restore is complete.

You can restore from any backup that hasn't expired, including backups on legal hold or under retention lock. A hold or a lock stops deletion, not restores.

### Restoring to the original location

Restoring to the original location replaces files that have the same name as files in the backup. Files that are at the destination but not in the backup stay as they are.

Owners, Backup Admins and Operators can restore to the original location.

### Restoring to another location

Enter a folder path on a protected source or on any server where the Ostlake agent runs. If the destination is on a different file server, restored files may not keep their original permissions; check them before you share the folder.

### Restoring a cloud volume

To restore a whole cloud volume, select **Restore** on a backup of the volume and choose **Another location**. We create a new volume in your cloud account from the backup; we never overwrite the volume that the backup came from. Attach the new volume to your server when the restore is complete.

## Restore jobs

Each restore runs as a job. The **Restore jobs** page lists every job, who started it, its destination and its status. You can retry a failed job from the same page; a retry restores only the files that the first attempt didn't.

You can cancel a restore job while it runs. Files that are already restored stay at the destination.

Every restore job is recorded in the audit log, with the backup, the destination and the user who started it.

## Versions

Ostlake Vault keeps the versions of each file that its backups hold. You can restore any version from the last 30 days, and older versions for as long as the backups that hold them haven't expired.

## Deleting and undeleting backups

To delete a backup, select **Delete backup**. Owners and Backup Admins can delete backups. You can't delete a backup on legal hold or under retention lock.

A deleted backup stays in **Recently deleted** for 14 days. To bring it back, open **Recently deleted**, select the backup and select **Undelete**. Owners, Backup Admins and Operators can undelete backups.

After 14 days, we delete the backup permanently.

## Snapshots are not backups

Before each backup of a cloud volume, we take a snapshot of the volume on your storage. We keep each snapshot we take for 14 days and then delete it from your storage. Snapshots you take yourself are never deleted by us.

A snapshot lives on the same storage as the volume. If that storage fails or is deleted, its snapshots go with it. Restore from a backup, not a snapshot, when the volume itself is lost.
