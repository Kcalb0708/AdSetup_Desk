# DESIGN.md — 四平台广告自动申报工作台

## Visual Direction
- **Mode**: Operate (Restrained, Office Daylight Precision Workstation).
- **Structure**: Full-height two-column desktop split (`400px` configuration rail + flexible execution/diagnostics canvas) under a compact `52px` top command bar. Structural `1px` hairlines divide configuration sections without nested cards.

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
- **Fixed Scale**: `16px` app title, `13px` section headings (`600`), `13px` controls/body, `12px` metadata/log lines with `font-variant-numeric: tabular-nums`.

## Interaction & Motion
- Transitions: `150ms cubic-bezier(0.16, 1, 0.3, 1)` for state feedback only; zero decorative entrance animations.
- Full states on every interactive element: default, hover, `:focus-visible`, active, disabled, loading, error.
- Monochrome inline SVG icons (`16x16`, `stroke-width: 1.75`); zero emoji glyphs.
