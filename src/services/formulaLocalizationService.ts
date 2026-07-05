import { access, readFile } from 'node:fs/promises';
import { isAbsolute, join } from 'node:path';
import type { FormulaLocalizationMap } from '../utils/formulaLocalization';
import {
  EMPTY_LOCALIZATION_MAP,
  localizeFormulaPreview,
  mergeLocalizationMaps
} from '../utils/formulaLocalization';

interface LocalizationFilePayload {
  readonly functions?: Readonly<Record<string, string>>;
  readonly booleans?: Readonly<Record<string, string>>;
}

export interface FormulaLocalizationSettings {
  readonly locale: string;
  readonly customMapFilePath?: string;
  readonly workspacePath?: string;
}

export class FormulaLocalizationService {
  constructor(
    private readonly extensionPath: string,
    private readonly logger: { appendLine(message: string): void }
  ) {}

  public async createLocalizer(
    settings: FormulaLocalizationSettings
  ): Promise<(canonicalFormula: string) => string> {
    const defaultMap = await this.loadDefaultLocaleMap(settings.locale);
    const customMap = await this.tryLoadCustomMap(settings.customMapFilePath, settings.workspacePath);
    const merged = mergeLocalizationMaps(defaultMap, customMap ?? undefined);

    return (canonicalFormula: string): string => localizeFormulaPreview(canonicalFormula, merged);
  }

  private async loadDefaultLocaleMap(locale: string): Promise<FormulaLocalizationMap> {
    const normalizedLocale = locale.trim();
    const localeCandidates = [normalizedLocale, normalizedLocale.toLowerCase(), 'en-US'];

    for (const candidate of localeCandidates) {
      const mapPath = join(this.extensionPath, 'media', 'localization', `${candidate}.json`);

      try {
        await access(mapPath);
        const map = await this.readMapFile(mapPath);
        this.logger.appendLine(`Localization map loaded: ${candidate}`);
        return map;
      } catch {
        // Try next candidate.
      }
    }

    this.logger.appendLine('Localization map fallback: empty map.');
    return EMPTY_LOCALIZATION_MAP;
  }

  private async tryLoadCustomMap(
    customMapFilePath?: string,
    workspacePath?: string
  ): Promise<FormulaLocalizationMap | null> {
    if (!customMapFilePath || customMapFilePath.trim().length === 0) {
      return null;
    }

    const filePath = isAbsolute(customMapFilePath)
      ? customMapFilePath
      : workspacePath
        ? join(workspacePath, customMapFilePath)
        : customMapFilePath;

    try {
      await access(filePath);
      const map = await this.readMapFile(filePath);
      this.logger.appendLine(`Custom localization map loaded: ${filePath}`);
      return map;
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unknown custom map load error.';
      this.logger.appendLine(`Custom localization map ignored: ${message}`);
      return null;
    }
  }

  private async readMapFile(filePath: string): Promise<FormulaLocalizationMap> {
    const text = await readFile(filePath, { encoding: 'utf8' });
    const parsed = JSON.parse(text) as LocalizationFilePayload;

    return {
      functions: parsed.functions ?? {},
      booleans: parsed.booleans ?? {}
    };
  }
}
