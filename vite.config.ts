import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import path from 'path';
// 1. Thêm loadEnv vào đây
import { defineConfig, loadEnv } from 'vite'; 

// 2. Thêm { mode } vào tham số của hàm
export default defineConfig(({ mode }) => {
  // 3. Khai báo và nạp các biến môi trường vào biến 'env'
  const env = loadEnv(mode, process.cwd(), '');

  return {
    base: '/test7991/',
    plugins: [react(), tailwindcss()],
    define: {
      'process.env.API_KEY': JSON.stringify(env.GEMINI_API_KEY),
      'process.env.GEMINI_API_KEY': JSON.stringify(env.GEMINI_API_KEY)
    },
    resolve: {
      alias: {
        '@': path.resolve(__dirname, '.'),
      },
    },
    server: {
      // HMR is disabled in AI Studio via DISABLE_HMR env var.
      // Do not modify—file watching is disabled to prevent flickering during agent edits.
      hmr: process.env.DISABLE_HMR !== 'true',
    },
  };
});
