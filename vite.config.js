import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  base: '/glowing-octo-pancake/',
  plugins: [react()],
})
