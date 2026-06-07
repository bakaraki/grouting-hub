export default {
  content: [
    "./index.html",
    "./src/**/*.{js,ts,jsx,tsx}",
  ],
  theme: {
    extend: {
      colors: {
        brand: {
          darkest: '#090d16',
          dark: '#0f172a',
          navy: '#1e293b',
          teal: '#0d9488',
          tealLight: '#14b8a6',
          tealDark: '#0f766e',
          accent: '#3b82f6',
          grayLight: '#94a3b8'
        }
      },
      fontFamily: {
        sans: ['Inter', 'Noto Sans KR', 'sans-serif'],
      }
    },
  },
  plugins: [],
}
