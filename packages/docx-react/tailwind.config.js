const path = require('path');

/**
 * Shared color/theme palette lives in the core preset (single source of truth);
 * this config only adds the React-specific content glob + .oox-root scoping.
 * CommonJS because this package has no "type": "module"; loaded by Tailwind v4
 * through the @config directive in src/styles/editor.css.
 * @type {import('tailwindcss').Config}
 */
module.exports = {
  presets: [require('../docx/tailwind-preset.cjs')],
  // Scope all utilities under .oox-root to avoid clashing with host app CSS
  important: '.oox-root',
  // Only scan library source files, not demo. Absolute path so this works no
  // matter where `tailwindcss -c` is invoked from (see issue #340).
  content: [path.join(__dirname, 'src/**/*.{ts,tsx}')],
};
