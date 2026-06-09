# excelryt.com — online excel formulas

A Vercel-inspired, high-performance, interactive Excel formula search engine and reference platform designed for engineers, data analysts, and learners to master Excel functions.

## 🚀 Features

- **Intelligent Search Engine**: Instantly search formulas by task (e.g. "join text", "find value", "convert case") or formula name (e.g., "XLOOKUP").
- **Live Sandbox Playground**: A built-in, fully interactive spreadsheet cell calculator to write and evaluate actual Excel formulas (supporting `SUM`, `AVERAGE`, `COUNTIF`, `TEXTJOIN`, `XLOOKUP`, `IF`, `CONCAT`, etc.) on live tabular data in the browser.
- **Dynamic Category Filters**: Clean category filters (Lookup & Reference, Logical, Text, Math & Trig, Statistical, etc.) with real-time formula counters.
- **Collapsible Guides & Step-by-Step Examples**: Comprehensive explainers, copyable syntax, and practical examples for every Excel formula.
- **Stark Vercel Design Language**: Stark black-and-ink duet theme, Geist-inspired typography (via Inter & JetBrains Mono), crisp borders, tabular numerals, stacked elevations, and atmospheric mesh gradients.
- **Dark & Light Mode Support**: Instant toggle following system settings or manual preference with zero page flicker.
- **Accessible & Optimized**: Compliant with accessibility standards (ARIA attributes, keyboard-navigable controls) and optimized for performance using explicit CSS transitions.

## 🛠️ Technology Stack

- **Framework**: [Astro v6](https://astro.build/) (Static Site Generation)
- **Styling**: [Tailwind CSS v4](https://tailwindcss.com/) with CSS-first configuration and `@tailwindcss/vite`
- **Typography**: Google Fonts (Inter & JetBrains Mono)
- **Host / Build**: Vite-based compile with static asset optimization

## 📂 Project Structure

```text
/
├── src/
│   ├── data/
│   │   └── formulas.ts        # Comprehensive Excel formulas database
│   ├── layouts/
│   │   └── Layout.astro       # Shared document wrapper with Vercel shell
│   ├── pages/
│   │   └── index.astro        # Search, catalog filtering, and sandbox playground
│   └── styles/
│   │   └── global.css         # Tailwind v4 import and custom theme variables
├── astro.config.mjs           # Astro configuration with @tailwindcss/vite plugin
├── package.json
└── tsconfig.json
```

## 🧞 Commands

All commands are run from the root of the project:

| Command | Action |
| :--- | :--- |
| `npm install` | Installs dependencies |
| `npm run dev` | Starts local development server at `localhost:4321` |
| `npm run build` | Builds the production site to `./dist/` |
| `npm run preview` | Previews the production build locally |

## 🔗 Development Standards

This project follows the **Vercel Design System Guidelines** and **Web Interface Guidelines**:
- Uses `@theme` variables for unified dark/light support.
- Fully supports keyboard shortcuts, visible focus rings, and proper ARIA labels.
- Tabular numerals used on numeric columns to keep tabular layouts perfectly aligned.
- Avoids `transition-all` to ensure high animation frames and compositor-friendliness.
