import { defineConfig } from 'vitest/config';

// End-to-end tests: load the built extension into Chrome for Testing (npm run build first).
export default defineConfig({
  test: {
    include: ['packages/*/e2e/**/*.test.ts'],
    testTimeout: 60_000,
    hookTimeout: 60_000,
    fileParallelism: false,
  },
});
