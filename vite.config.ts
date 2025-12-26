import { defineConfig } from 'vite';
import { resolve } from 'path';
import * as fs from 'fs';
import * as path from 'path';
import * as os from 'os';

// Helper to get Office Add-in certificate paths
function getCertificatePaths() {
  const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
  const certPath = path.join(certDir, 'localhost.crt');
  const keyPath = path.join(certDir, 'localhost.key');

  // Check if certificates exist, otherwise Vite will generate its own
  if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
    return {
      cert: certPath,
      key: keyPath,
    };
  }
  return true; // Let Vite generate self-signed cert
}

export default defineConfig({
  root: '.',
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    rollupOptions: {
      input: {
        main: resolve(__dirname, 'index.html'),
      },
    },
    target: 'es2020',
    sourcemap: true,
  },
  server: {
    port: 3000,
    https: getCertificatePaths(),
    cors: true,
    strictPort: true,
  },
});

