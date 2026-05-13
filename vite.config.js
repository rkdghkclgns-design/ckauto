import { defineConfig } from 'vite';

export default defineConfig({
  // GitHub Pages 배포 시 /<repo>/ 경로 사용
  // 환경변수 BASE_URL로 오버라이드 가능 (사용자 정의 도메인용)
  base: process.env.BASE_URL || '/ckauto/',
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    rollupOptions: {
      output: {
        manualChunks: {
          exceljs: ['exceljs'],
        },
      },
    },
  },
  server: {
    port: 5173,
    open: false,
  },
});
