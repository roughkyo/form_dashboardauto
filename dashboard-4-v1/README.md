# Commerce dashboard

A Next.js app with a commerce overview: KPI stats, revenue trends, refund rate, a category ranking chart, and quick actions. The interface uses React, Tailwind CSS, and shadcn/ui on Radix. The dashboard block is Efferd `dashboard-4`, inside Efferd `app-shell-4`.

Charts and lists ship with sample data inside the component files. Controls update their own selection. They do not load data from an API.

## Requirements

- Bun
- Node.js 20 or newer

## 1. Install dependencies

From the project root:

```bash
bun install
```

## 2. Add the home page

`app/layout.tsx` wraps every route. `app/page.tsx` renders the dashboard at `/`.

`app/layout.tsx`:

```tsx
import { Geist, Geist_Mono } from "next/font/google"

import "./globals.css"
import { ThemeProvider } from "@/components/theme-provider"
import { TooltipProvider } from "@/components/ui/tooltip"
import { cn } from "@/lib/utils"

const geist = Geist({ subsets: ["latin"], variable: "--font-sans" })

export const metadata = {
  title: "Commerce dashboard",
}

const fontMono = Geist_Mono({
  subsets: ["latin"],
  variable: "--font-mono",
})

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode
}>) {
  return (
    <html
      lang="en"
      suppressHydrationWarning
      className={cn("antialiased", fontMono.variable, "font-sans", geist.variable)}
    >
      <body>
        <ThemeProvider>
          <TooltipProvider>{children}</TooltipProvider>
        </ThemeProvider>
      </body>
    </html>
  )
}
```

`app/page.tsx`:

```tsx
import { AppShell } from "@/components/app-shell"
import { Dashboard } from "@/components/dashboard"

export default function Page() {
  return (
    <AppShell>
      <Dashboard />
    </AppShell>
  )
}
```

`AppShell` is the sidebar layout. `Dashboard` is the overview in `components/dashboard.tsx`.

## 3. Start the dev server

```bash
bun run dev
```

Open [http://localhost:3000](http://localhost:3000).

## 4. Use the screen

- The sidebar lists Dashboard, Sales, an Orders group (All orders, Unfulfilled, Returns), a Products group (Catalog, Inventory, Collections), Customers, Marketing, and a Settings group (Billing, Plan, Invoices, Payment methods), plus Seller help and Platform status. Those links are placeholders in `components/app-shared.tsx`.
- Collapse the sidebar with its trigger. On a small screen, the same navigation opens from the header.
- Charts keep the sample series.
- Press `d` to switch between light and dark. The shortcut is ignored while you are typing in a field. The default theme follows the operating system.

## 5. Change the sample content

| What you want to change | Where |
| --- | --- |
| Which sections appear, and in what order | `components/dashboard.tsx` |
| Sidebar labels and links | `components/app-shared.tsx` |
| KPI numbers | `components/stats.tsx` |
| Revenue series | `components/revenue-chart.tsx` and `components/revenue-chart-data.ts` |
| Refunds, category rank, and quick actions | `components/refund-return-rate-chart.tsx`, `components/category-rank-chart.tsx`, and `components/quick-actions.tsx` |
| Colors and radius | `app/globals.css` |

Each section component exports a piece of the page. Import a new one from `components/dashboard.tsx` to add it to the page.

## 6. Check and ship

```bash
bun run lint
bun run typecheck
bun run build
bun run start
```

`bun run start` serves the production build at [http://localhost:3000](http://localhost:3000). Run `bun run build` again after you change the code.

`bun run format` rewrites TypeScript files with Prettier.

## Scripts

| Command | What it does |
| --- | --- |
| `bun run dev` | Dev server with hot reload |
| `bun run build` | Production build |
| `bun run start` | Serve the production build |
| `bun run lint` | ESLint |
| `bun run typecheck` | TypeScript without emitting files |
| `bun run format` | Format `*.ts` and `*.tsx` |

## Project layout

```text
app/                  root layout, home page, and styles
components/           dashboard, shell, and section cards
components/ui/        shadcn/ui components
hooks/                shared hooks
lib/utils.ts          class name helper
```

Import project files with the `@/` alias. `@/components/dashboard` is `components/dashboard.tsx`.
