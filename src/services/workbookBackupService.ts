import { copyFile, mkdir, readdir, rm } from 'node:fs/promises';
import { basename, dirname, extname, join } from 'node:path';

const MAX_BACKUPS_PER_WORKBOOK = 5;

function timestampToken(): string {
  const now = new Date();
  const pad = (value: number): string => value.toString().padStart(2, '0');
  const year = now.getFullYear();
  const month = pad(now.getMonth() + 1);
  const day = pad(now.getDate());
  const hours = pad(now.getHours());
  const minutes = pad(now.getMinutes());
  const seconds = pad(now.getSeconds());
  return `${year}${month}${day}-${hours}${minutes}${seconds}`;
}

export class WorkbookBackupService {
  public async createBackup(workbookPath: string): Promise<string> {
    const workbookDir = dirname(workbookPath);
    const backupDir = join(workbookDir, 'backups');
    const originalFile = basename(workbookPath);
    const extension = extname(originalFile);
    const baseName = originalFile.slice(0, originalFile.length - extension.length);
    const backupFileName = `${baseName}.${timestampToken()}${extension}.bak`;
    const backupPath = join(backupDir, backupFileName);

    await mkdir(backupDir, { recursive: true });
    await copyFile(workbookPath, backupPath);
    await this.pruneOldBackups(backupDir, baseName, extension);

    return backupPath;
  }

  private async pruneOldBackups(backupDir: string, baseName: string, extension: string): Promise<void> {
    const entries = await readdir(backupDir, { withFileTypes: true });
    const matching = entries
      .filter((entry) => entry.isFile())
      .map((entry) => entry.name)
      .filter((name) => name.startsWith(`${baseName}.`) && name.endsWith(`${extension}.bak`))
      .sort((left, right) => right.localeCompare(left));

    const filesToDelete = matching.slice(MAX_BACKUPS_PER_WORKBOOK);

    for (const fileName of filesToDelete) {
      await rm(join(backupDir, fileName), { force: true });
    }
  }
}
