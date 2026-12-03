// Webpack builds use the PostCSS plugin for Tailwind CSS v4 (never @tailwindcss/turbopack).
const config = {
  plugins: {
    "@tailwindcss/postcss": {},
  },
};

export default config;
