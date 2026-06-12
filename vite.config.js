import { defineConfig } from 'vite'

export default defineConfig({
  server: {
    port: 3004,
    host: '0.0.0.0',
    cors: true,
    headers: {
      'Access-Control-Allow-Origin': '*'
    }
  }
})
