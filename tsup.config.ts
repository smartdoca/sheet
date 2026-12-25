import { defineConfig } from 'tsup'

export default defineConfig({
  entry: {
    index: 'src/index.ts',
    interactions: 'src/interactions.ts',
    yjs: 'src/yjs.ts',
    model: 'src/model.ts',
    xlsx: 'src/xlsx.ts',
    preferences: 'src/preferences.ts',
  },
  format: ['esm', 'cjs'],
  dts: true,
  sourcemap: true,
  clean: true,
  splitting: false,
  external: ['react', 'react-dom', 'yjs'],
  loader: { '.css': 'css' },
})
