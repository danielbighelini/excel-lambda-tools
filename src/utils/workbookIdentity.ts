import { basename } from 'node:path';
import { sanitizeLambdaFileName } from './fileName';

interface WorkbookNameParts {
  readonly fileName: string;
  readonly baseName: string;
  readonly extensionWithoutDot: string;
}

function splitWorkbookName(workbookPath: string): WorkbookNameParts {
  const fileName = basename(workbookPath);
  const lastDot = fileName.lastIndexOf('.');

  if (lastDot <= 0 || lastDot === fileName.length - 1) {
    return {
      fileName,
      baseName: fileName,
      extensionWithoutDot: 'workbook'
    };
  }

  return {
    fileName,
    baseName: fileName.slice(0, lastDot),
    extensionWithoutDot: fileName.slice(lastDot + 1).toLowerCase()
  };
}

export function getWorkbookIdentityFolderName(workbookPath: string): string {
  const parts = splitWorkbookName(workbookPath);
  const safeBaseName = sanitizeLambdaFileName(parts.baseName);
  return `${safeBaseName}__${parts.extensionWithoutDot}`;
}

export function isWorkbookIdentityFolder(folderName: string, workbookPath: string): boolean {
  return folderName === getWorkbookIdentityFolderName(workbookPath);
}
