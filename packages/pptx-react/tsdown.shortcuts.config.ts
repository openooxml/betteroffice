import { defineConfig } from 'tsdown';
import { library } from './tsdown.config.ts';

/**
 * The `./shortcuts` subpath, built after the library so each entry declares stand alone and
 * the library clean step cannot remove them.
 */
export default defineConfig({ ...library, entry: { shortcuts: 'src/shortcuts.ts' }, clean: false });
