import { defineConfig } from 'vitest/config';

// The fidelity corpus run (npm run corpus): slow, needs the downloaded files, so kept out of
// the normal test run.
export default defineConfig({
  test: {
    include: ['packages/fidelity/src/**/*.corpus.ts'],
  },
});
