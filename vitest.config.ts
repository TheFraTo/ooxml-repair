import { defineConfig } from 'vitest/config';

// The Open XML SDK takes a second or two to start, and many tests start it.
export default defineConfig({ test: { include: ['test/**/*.test.ts'], testTimeout: 60_000 } });
