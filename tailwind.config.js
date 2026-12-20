/** @type {import('tailwindcss').Config} */
export default {
  content: ["./index.html", "./src/**/*.{ts,tsx}"],
  theme: {
    extend: {
      fontFamily: {
        sans: ['"Be Vietnam Pro"', "system-ui", "-apple-system", "sans-serif"],
      },
      colors: {
        workspace: {
          bg: "#F8FAFC",
          surface: "#FFFFFF",
          primary: "#2563EB",
          "primary-hover": "#1D4ED8",
          ink: "#0F172A",
          muted: "#475569",
          border: "#E2E8F0",
        },
        status: {
          success: "#16A34A",
          warning: "#D97706",
          danger: "#DC2626",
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
