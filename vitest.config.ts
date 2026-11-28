import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // Node environment by default; DOM tests opt in with `// @vitest-environment jsdom`.
    include: ['packages/*/src/**/*.test.{ts,tsx}', 'apps/*/src/**/*.test.{ts,tsx}'],
  },
});
