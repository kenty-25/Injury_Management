import { build } from 'esbuild';

await build({
  entryPoints: ['PasswordKdfEntry.js'],
  outfile: 'PasswordKdf.gs',
  bundle: true,
  format: 'iife',
  globalName: 'PasswordKdf',
  platform: 'browser',
  target: 'es2019',
  legalComments: 'none'
});
