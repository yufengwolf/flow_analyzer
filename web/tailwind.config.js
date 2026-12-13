export default {
  content: ['./index.html', './src/**/*.{ts,tsx}'],
  theme: {
    extend: {
      colors: {
        bg: 'rgb(var(--tw-bg) / <alpha-value>)',
        bg2: 'rgb(var(--tw-bg2) / <alpha-value>)',
        bg3: 'rgb(var(--tw-bg3) / <alpha-value>)',
        ink: 'rgb(var(--tw-ink) / <alpha-value>)',
        muted: 'rgb(var(--tw-muted) / <alpha-value>)',
        rule: 'rgb(var(--tw-rule) / <alpha-value>)',
        accent: 'rgb(var(--tw-accent) / <alpha-value>)',
        accent2: 'rgb(var(--tw-accent2) / <alpha-value>)',
        blue: 'rgb(var(--tw-blue) / <alpha-value>)',
        amber: 'rgb(var(--tw-amber) / <alpha-value>)',
        purple: 'rgb(var(--tw-purple) / <alpha-value>)',
      },
    },
  },
  plugins: [],
}
