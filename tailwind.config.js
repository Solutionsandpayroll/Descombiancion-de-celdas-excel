/** @type {import('tailwindcss').Config} */
export default {
  content: [
    "./index.html",
    "./src/**/*.{js,ts,jsx,tsx}",
  ],
  theme: {
    extend: {
      colors: {
        darkBg: '#070514',
        cardBg: '#100e24',
        cardBorder: '#2a2256',
        neonPurple: '#9333ea',
        neonTeal: '#14b8a6',
      },
    },
  },
  plugins: [],
}