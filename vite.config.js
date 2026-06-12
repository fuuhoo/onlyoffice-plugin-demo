/** @type {import('vite').UserConfig} */
export default {
  server: {
    port: 3004,
    host: '0.0.0.0',
    cors: true,
    headers: {
      'Access-Control-Allow-Origin': '*'
    }
  }
}
