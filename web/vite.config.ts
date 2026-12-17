import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { resolve } from 'node:path'
import { cpSync, existsSync, mkdirSync } from 'node:fs'

// 将 monorepo 根 seeds/*.json 拷贝到 web/public/seeds/（每次 dev/build 都做）
const seedsPlugin = () => ({
  name: 'copy-seeds',
  configResolved() {
    const src = resolve(__dirname, '..', 'seeds')
    const dst = resolve(__dirname, 'public', 'seeds')
    if (existsSync(src)) {
      mkdirSync(dst, { recursive: true })
      // *.user.json 是本地私有文件：存在时随本地 dev/build 一起加载，但不会被提交或上传
      for (const f of [
        'keywords.json', 'keywords.user.json',
        'channels.json', 'family_accounts.json', 'family_accounts.user.json',
        'settlements.json', 'settlements.user.json',
      ]) {
        const from = resolve(src, f)
        if (existsSync(from)) cpSync(from, resolve(dst, f))
      }
      console.log(`  ✓ seeds copied → ${dst}`)
    } else {
      console.warn(`  ⚠ seeds source not found at ${src}`)
    }
  },
})

export default defineConfig({
  plugins: [react(), seedsPlugin()],
  resolve: {
    alias: { '@': resolve(__dirname, 'src') },
  },
  server: {
    port: 5234,
    strictPort: true, // 端口被占用时报错而不是自动换
    host: true,
  },
  optimizeDeps: {
    esbuildOptions: { target: 'es2022' },
  },
  build: {
    target: 'es2022',
    assetsInlineLimit: 4096,
  },
})
