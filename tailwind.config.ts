import type { Config } from "tailwindcss";

export default {
  content: [
    "./src/pages/**/*.{js,ts,jsx,tsx,mdx}",
    "./src/components/**/*.{js,ts,jsx,tsx,mdx}",
    "./src/app/**/*.{js,ts,jsx,tsx,mdx}",
  ],
  theme: {
    extend: {
      
      colors: {
        background: "var(--background)",
        foreground: "var(--foreground)",
        // Outlook Sync screens (src/app/outlook) — used as bg-ol-primary, text-ol-navy, ...
        ol: {
          primary: "#2563EB",
          "primary-hover": "#1D4ED8",
          header: "#F0F5FE",
          page: "#F5F8FD",
          line: "#DCE5F5",
          navy: "#1E3A8A",
          ink: "#14203D",
          muted: "#5B6A8C",
          tint: "#E8EFFD",
          success: "#14804A",
          danger: "#D13B4E",
          "danger-soft": "#FDECEF",
          warn: "#B45309",
          "warn-soft": "#FDF0DC",
        },
      },
      fontFamily: {
        "ol-sans": ["var(--font-ol-dm-sans)", "ui-sans-serif", "system-ui", "Segoe UI", "Roboto", "sans-serif"],
        "ol-display": ["var(--font-ol-bricolage)", "var(--font-ol-dm-sans)", "ui-sans-serif", "system-ui", "sans-serif"],
      },
      keyframes: {
        "ol-toast-in": {
          from: { opacity: "0", transform: "translateY(-8px) scale(0.98)" },
          to: { opacity: "1", transform: "none" },
        },
      },
      animation: {
        "ol-toast-in": "ol-toast-in 0.25s ease-out",
      },
    },
  },
  plugins: [
    require('tailwind-scrollbar-hide')
  ],
} satisfies Config;
