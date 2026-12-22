/** @type {import('tailwindcss').Config} */
export default {
  darkMode: "class",
  content: ["./index.html", "./src/**/*.{ts,tsx}"],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Be Vietnam Pro"', "system-ui", "-apple-system", "sans-serif"],
      },
      colors: {
        workspace: {
          bg: "var(--bg-workspace)",
          surface: "var(--bg-surface)",
          primary: "var(--color-primary)",
          "primary-hover": "var(--color-primary-hover)",
          ink: "var(--color-ink)",
          muted: "var(--color-muted)",
          border: "var(--color-border)",
        },
        status: {
          success: "var(--color-success)",
          warning: "var(--color-warning)",
          danger: "var(--color-danger)",
        },
      },
      boxShadow: {
        sheet: "0 1px 3px rgba(15, 23, 42, 0.08), 0 8px 24px rgba(15, 23, 42, 0.06)",
        card: "0 1px 2px rgba(15, 23, 42, 0.05)",
      },
    },
  },
  plugins: [],
};
