import fs from 'node:fs';
import path from 'node:path';
import { app } from 'electron';
import { AppSettings } from '../shared/types';

function getSafeDefaultOutputDir(): string {
  try {
    return path.join(app.getPath('documents'), 'PDF转Word输出');
  } catch {
    try {
      return path.join(app.getPath('home'), 'PDF转Word输出');
    } catch {
      return '';
    }
  }
}

function buildDefaultSettings(): AppSettings {
  return {
    outputDir: getSafeDefaultOutputDir(),
    options: {
      mode: 'auto',
      ocrDpi: 300,
      overwriteExisting: false,
      preserveImages: true,
      cleanCjkSpacing: true,
      mergeBrokenParagraphs: true,
    },
  };
}

export class SettingsStore {
  private readonly filePath: string;
  private cache: AppSettings;

  constructor() {
    this.filePath = path.join(app.getPath('userData'), 'settings.json');
    this.cache = this.load();
  }

  private load(): AppSettings {
    const defaults = buildDefaultSettings();
    try {
      if (fs.existsSync(this.filePath)) {
        const raw = fs.readFileSync(this.filePath, 'utf-8');
        const parsed = JSON.parse(raw) as Partial<AppSettings>;
        const outputDir =
          typeof parsed.outputDir === 'string' && parsed.outputDir.trim()
            ? parsed.outputDir
            : defaults.outputDir;
        const opts = parsed.options ?? ({} as Partial<AppSettings['options']>);
        const mode = opts.mode === 'text' || opts.mode === 'ocr' || opts.mode === 'auto' ? opts.mode : 'auto';
        const ocrDpi =
          typeof opts.ocrDpi === 'number' && opts.ocrDpi >= 150 && opts.ocrDpi <= 400
            ? Math.round(opts.ocrDpi)
            : 300;
        return {
          outputDir,
          options: {
            mode,
            ocrDpi,
            overwriteExisting:
              typeof opts.overwriteExisting === 'boolean' ? opts.overwriteExisting : false,
            preserveImages: typeof opts.preserveImages === 'boolean' ? opts.preserveImages : true,
            cleanCjkSpacing:
              typeof opts.cleanCjkSpacing === 'boolean' ? opts.cleanCjkSpacing : true,
            mergeBrokenParagraphs:
              typeof opts.mergeBrokenParagraphs === 'boolean' ? opts.mergeBrokenParagraphs : true,
          },
        };
      }
    } catch {
      // Fallback to safe defaults if corrupted
    }
    return defaults;
  }

  get(): AppSettings {
    return structuredClone(this.cache);
  }

  update(patch: Partial<AppSettings>): AppSettings {
    const pOpts = patch.options ?? ({} as Partial<AppSettings['options']>);
    const next: AppSettings = {
      outputDir: typeof patch.outputDir === 'string' ? patch.outputDir : this.cache.outputDir,
      options: {
        mode:
          pOpts.mode === 'text' || pOpts.mode === 'ocr' || pOpts.mode === 'auto'
            ? pOpts.mode
            : this.cache.options.mode,
        ocrDpi:
          typeof pOpts.ocrDpi === 'number' &&
          Number.isFinite(pOpts.ocrDpi) &&
          pOpts.ocrDpi >= 150 &&
          pOpts.ocrDpi <= 400
            ? Math.round(pOpts.ocrDpi)
            : this.cache.options.ocrDpi,
        overwriteExisting:
          typeof pOpts.overwriteExisting === 'boolean'
            ? pOpts.overwriteExisting
            : this.cache.options.overwriteExisting,
        preserveImages:
          typeof pOpts.preserveImages === 'boolean'
            ? pOpts.preserveImages
            : this.cache.options.preserveImages,
        cleanCjkSpacing:
          typeof pOpts.cleanCjkSpacing === 'boolean'
            ? pOpts.cleanCjkSpacing
            : this.cache.options.cleanCjkSpacing,
        mergeBrokenParagraphs:
          typeof pOpts.mergeBrokenParagraphs === 'boolean'
            ? pOpts.mergeBrokenParagraphs
            : this.cache.options.mergeBrokenParagraphs,
      },
    };

    this.cache = next;
    try {
      fs.mkdirSync(path.dirname(this.filePath), { recursive: true });
      fs.writeFileSync(this.filePath, JSON.stringify(this.cache, null, 2), 'utf-8');
    } catch {
      // Ignore non-fatal persistence errors
    }
    return this.get();
  }
}
