import { lstat, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { requiredPortableSiteFiles } from '../portable/site-policy.mjs';

const publicFiles = Object.freeze(
  [
    ...new Set([
      ...requiredPortableSiteFiles.filter((path) => path !== 'index.html'),
      'assets/icon-80.png',
    ]),
  ].sort(),
);

export function productionPublicAssetsPlugin() {
  let publicDir;

  return {
    name: 'production-public-assets',
    apply: 'build',
    configResolved(config) {
      publicDir = config.publicDir;
    },
    async buildStart() {
      if (typeof publicDir !== 'string' || !publicDir)
        this.error('Vite did not resolve its public directory.');

      for (const fileName of publicFiles) {
        let sourcePath = publicDir;
        try {
          const rootInfo = await lstat(sourcePath);
          if (!rootInfo.isDirectory() || rootInfo.isSymbolicLink())
            throw new Error('Public directory must not be a link.');
          const segments = fileName.split('/');
          for (const [index, segment] of segments.entries()) {
            sourcePath = join(sourcePath, segment);
            const info = await lstat(sourcePath);
            const isFile = index === segments.length - 1;
            if (info.isSymbolicLink() || (isFile ? !info.isFile() : !info.isDirectory()))
              throw new Error('Unexpected public asset type.');
          }
        } catch {
          this.error(`Missing or unsafe production public asset: ${fileName}`);
          return;
        }
        this.emitFile({
          type: 'asset',
          fileName,
          source: await readFile(sourcePath),
        });
      }
    },
  };
}

export const productionPublicAssetPaths = publicFiles;
