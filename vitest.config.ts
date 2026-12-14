import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    conditions: ['@re-ppt-master/source'],
  },
  test: {
    include: [
      'packages/*/test/**/*.test.ts',
      'tests/**/*.test.ts',
      'benchmarks/**/*.test.ts',
    ],
    environment: 'node',
  },
});
