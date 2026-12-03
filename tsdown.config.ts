import { defineConfig } from 'tsdown'

export default defineConfig({
  entry: 'src/index.ts',
  format: ['esm', 'cjs'],
  platform: 'neutral',
  target: 'node20',
  // Type declarations come from TypeScript 7's native compiler; tests are left out.
  tsconfig: 'tsconfig.build.json',
  dts: true,
  sourcemap: true
})
