/** @type {import('tailwindcss').Config} */
export default {
  content: ['./index.html', './src/renderer/**/*.{ts,tsx}'],
  theme: {
    extend: {
      fontFamily: {
        sans: [
          '"Microsoft YaHei UI"',
          '"Microsoft YaHei"',
          '"PingFang SC"',
          '"Noto Sans CJK SC"',
          'system-ui',
          'sans-serif',
        ],
        mono: ['"Cascadia Mono"', '"Consolas"', '"Noto Sans Mono CJK SC"', 'monospace'],
      },
      colors: {
        paper: {
          50: '#FAF9F6',
          100: '#F3F1EC',
          200: '#E6E2D8',
          300: '#D4CEC0',
        },
        ink: {
          900: '#161B26',
          800: '#242B3A',
          700: '#3B4457',
          500: '#647087',
          400: '#8D98AD',
        },
        brand: {
          50: '#EEF5FF',
          100: '#DBEAFE',
          500: '#2563EB',
          600: '#1D4ED8',
          700: '#1E40AF',
        },
      },
      boxShadow: {
        card: '0 1px 3px rgba(22, 27, 38, 0.05), 0 8px 24px rgba(22, 27, 38, 0.04)',
        soft: '0 2px 12px rgba(22, 27, 38, 0.06)',
      },
    },
  },
  plugins: [],
};
