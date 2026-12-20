import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// 화면은 Vite(3000), 파이썬 API는 FastAPI(8000) — /api 요청을 파이썬 서버로 넘김
// 3000이 다른 프로그램에 쓰이고 있으면 Vite가 다음 빈 포트(3001…)로 열고, 브라우저도 그 주소로 엽니다
export default defineConfig({
  plugins: [react()],
  server: {
    port: 3000,
    open: true,
    proxy: { '/api': 'http://127.0.0.1:8000' },
  },
})
