# DESIGN.md — 四平台广告自动申报工作台

## Visual Direction
- **Mode**: Operate (Restrained, Office Daylight Precision Workstation).
- **Structure**: Top-to-bottom three-band desktop workstation under a compact `48px` top command bar:
  1. **Configuration Board** — single `#FFFFFF` surface split by `1px` hairlines into a balanced `2×2` grid (`工作环境与 Chrome` | `申报表格` on row 1; `执行平台` 2×2 hairline matrix | `批量回填` on row 2), keeping all configuration and batch-fill fields visible at a glance with zero scrolling at default (`1020×680`) and wide (`1440×900`) viewports.
  2. **Execution & Result Strip** — full-width control bar anchoring the primary `开始申报 / 安全停止` CTA, live progress bar + tabular counters, and output shortcuts (`打开目录`, `打开结果表`).
  3. **Compact Bottom Diagnostics Dock** — full-width dark log drawer (`#0F172A`, ~28–33% height by default, expandable on demand) that splits side-by-side with the `失败项汇总` table on `>=1040px` viewports when failures occur.
- **Spacing Scale**: `4px` base (`4 / 8 / 12 / 16 / 20px`) with uniform `34px` control height (`32px` at `<=1040px`) across inputs, selects, and inline action buttons (`40px` / `36px` reserved for primary execution CTA).

## Color Tokens
- `--bg-app`: `#F4F6F9` (workspace backdrop)
- `--bg-surface`: `#FFFFFF` (header, rail, summary panels)
- `--bg-subtle`: `#F8FAFC` (segmented control track, table headers)
- `--border`: `#E2E8F0` / `--border-strong`: `#CBD5E1`
- `--text-primary`: `#0F172A`
- `--text-secondary`: `#475569`
- `--text-muted`: `#64748B`
- `--accent`: `#1E3A5F` (primary brand navy, aligned with template `#22354C`)
- `--accent-hover`: `#162C49`
- `--accent-interactive`: `#2563EB` (focus ring, active toggles)
- `--success`: `#059669` / `--success-bg`: `#ECFDF5`
- `--warning`: `#B45309` / `--warning-bg`: `#FFFBEB`
- `--danger`: `#DC2626` / `--danger-bg`: `#FEF2F2`
- `--console-bg`: `#0F172A` / `--console-text`: `#E2E8F0` / `--console-muted`: `#94A3B8`

## Typography
- **UI Sans**: `"Microsoft YaHei UI", "Segoe UI", system-ui, -apple-system, sans-serif`
- **Data / Log Mono**: `"Cascadia Mono", "Consolas", monospace` (strictly for paths, package IDs, and log lines)
- **Fixed Scale**: `17px` app title, `13px` section headings (`600`), `13px` controls/body, `12px` metadata/log lines with `font-variant-numeric: tabular-nums`.

## Interaction & Motion
- Transitions: `150ms cubic-bezier(0.16, 1, 0.3, 1)` for state feedback only; zero decorative entrance animations.
- Full states on every interactive element: default, hover, `:focus-visible`, active, disabled, loading, error.
- Monochrome inline SVG icons (`16x16`, `stroke-width: 1.75`); zero emoji glyphs.
