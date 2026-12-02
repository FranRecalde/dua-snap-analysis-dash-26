---
name: British Academy Modern
colors:
  surface: '#f8f9fb'
  surface-dim: '#d9dadc'
  surface-bright: '#f8f9fb'
  surface-container-lowest: '#ffffff'
  surface-container-low: '#f3f4f6'
  surface-container: '#edeef0'
  surface-container-high: '#e7e8ea'
  surface-container-highest: '#e1e2e4'
  on-surface: '#191c1e'
  on-surface-variant: '#43483f'
  inverse-surface: '#2e3132'
  inverse-on-surface: '#f0f1f3'
  outline: '#73796e'
  outline-variant: '#c3c8bc'
  surface-tint: '#44673c'
  primary: '#23451e'
  on-primary: '#ffffff'
  primary-container: '#3a5d33'
  on-primary-container: '#acd4a0'
  inverse-primary: '#a9d19d'
  secondary: '#58605c'
  on-secondary: '#ffffff'
  secondary-container: '#dce5df'
  on-secondary-container: '#5e6662'
  tertiary: '#613100'
  on-tertiary: '#ffffff'
  tertiary-container: '#824500'
  on-tertiary-container: '#ffbc86'
  error: '#ba1a1a'
  on-error: '#ffffff'
  error-container: '#ffdad6'
  on-error-container: '#93000a'
  primary-fixed: '#c5eeb7'
  primary-fixed-dim: '#a9d19d'
  on-primary-fixed: '#012201'
  on-primary-fixed-variant: '#2c4f26'
  secondary-fixed: '#dce5df'
  secondary-fixed-dim: '#c0c8c4'
  on-secondary-fixed: '#151d1a'
  on-secondary-fixed-variant: '#404945'
  tertiary-fixed: '#ffdcc3'
  tertiary-fixed-dim: '#ffb77d'
  on-tertiary-fixed: '#2f1500'
  on-tertiary-fixed-variant: '#6e3900'
  background: '#f8f9fb'
  on-background: '#191c1e'
  surface-variant: '#e1e2e4'
  brand-forest-mid: '#4C7943'
  surface-crisp-white: '#FFFFFF'
  surface-stone: '#F8F9FA'
  border-neutral: '#B8BABB'
  alert-amber: '#F59E0B'
  text-primary: '#222222'
typography:
  display-hero:
    fontFamily: Montserrat
    fontSize: 48px
    fontWeight: '700'
    lineHeight: 56px
  display-hero-mobile:
    fontFamily: Montserrat
    fontSize: 32px
    fontWeight: '700'
    lineHeight: 40px
  headline-lg:
    fontFamily: Montserrat
    fontSize: 32px
    fontWeight: '600'
    lineHeight: 40px
  headline-lg-mobile:
    fontFamily: Montserrat
    fontSize: 26px
    fontWeight: '600'
    lineHeight: 34px
  headline-md:
    fontFamily: Montserrat
    fontSize: 24px
    fontWeight: '600'
    lineHeight: 32px
  headline-sm:
    fontFamily: Montserrat
    fontSize: 20px
    fontWeight: '600'
    lineHeight: 28px
  title-md:
    fontFamily: Montserrat
    fontSize: 16px
    fontWeight: '600'
    lineHeight: 24px
  body-lg:
    fontFamily: Inter
    fontSize: 18px
    fontWeight: '400'
    lineHeight: 28px
  body-md:
    fontFamily: Inter
    fontSize: 16px
    fontWeight: '400'
    lineHeight: 24px
  body-sm:
    fontFamily: Inter
    fontSize: 14px
    fontWeight: '400'
    lineHeight: 20px
  label-md:
    fontFamily: Montserrat
    fontSize: 14px
    fontWeight: '600'
    lineHeight: 18px
  label-sm:
    fontFamily: Montserrat
    fontSize: 12px
    fontWeight: '600'
    lineHeight: 16px
  badge-caps:
    fontFamily: Montserrat
    fontSize: 11px
    fontWeight: '700'
    lineHeight: 14px
rounded:
  sm: 0.125rem
  DEFAULT: 0.25rem
  md: 0.375rem
  lg: 0.5rem
  xl: 0.75rem
  full: 9999px
spacing:
  gutter: 1.5rem
  gutter-mobile: 1rem
  margin: 3rem
  margin-mobile: 1rem
  margin-tablet: 2rem
  space-xs: 0.25rem
  space-sm: 0.5rem
  space-md: 1rem
  space-lg: 1.5rem
  space-xl: 2.5rem
---

## Brand & Style

The design system projects scholarly rigor, institutional trust, and community warmth suited for a forward-thinking secondary academy. The visual tone balances British educational tradition with contemporary civic accessibility. It communicates stability, high aspiration, and disciplined focus for students, prospective parents, educators, and external inspectors.

The aesthetic leans toward **Corporate / Modern** infused with **Architectural Minimalism**: structured layouts, disciplined spacing grids, authoritative typographic hierarchy, and purposeful chromatic accents. Surfaces are crisp and orderly, avoiding frivolous skeuomorphism or distracting gamification. High visual contrast ensures compliance with institutional accessibility standards while delivering dignified, magazine-quality editorial presentations for academy news, curricula, and statutory disclosures.

## Colors

The core palette draws directly from the academy’s heritage forest green and formal academic slate.

- **Primary (`#3A5D33`):** Academic Forest Green serves as the key anchor for brand banners, main action points, active states, and navigation headers. A brighter variant, `brand-forest-mid` (`#4C7943`), is reserved for hover interactions and secondary hero accents.
- **Secondary (`#1C2421`):** Deep Slate Charcoal anchors structural footers, high-authority cards, and typography, replacing stark black with an organic, grounded tone.
- **Tertiary (`#D97706`):** Academy Amber provides immediate focal power for critical notices, deadline tags, award recognitions, and statutory alerts.
- **Neutral (`#F3F4F6`):** Soft Stone Grey serves as the page canvas, reducing eye fatigue from pure white and allowing white card containers (`#FFFFFF`) to layer with natural, low-contrast separation.
- **Borders & Dividers (`#B8BABB`):** Calibrated stone grey delivers crisp structure without creating jarring visual fences.

## Typography

Typography pairs the structural, geometric presence of **Montserrat** for display headers and navigational elements with the functional, highly legible **Inter** for sustained body reading.

Montserrat provides institutional confidence and clear visual hierarchy in uppercase badges and section headers. Inter guarantees exceptional legibility across dense parent newsletters, curriculum descriptions, examination timetables, and mobile portals. Letter tracking on `badge-caps` and `label-sm` must carry a subtle positive tracking (+0.04em) to preserve crisp legibility on compact badges.

## Layout & Spacing

The layout model uses a disciplined 12-column grid on desktop screens (max-width `1280px`), transitioning to an 8-column layout on tablets and a 4-column layout on mobile devices.

- **Desktop (1024px+):** Outer canvas margins sit at `3rem` (`48px`) with `1.5rem` (`24px`) gutters. Academy cards, curriculum pathways, and news panels fit into 3- or 4-column groupings.
- **Tablet (768px - 1023px):** Margins contract to `2rem` (`32px`) with `1.25rem` gutters. Cards shift to 2-column configurations.
- **Mobile (< 768px):** Outer margins contract to `1rem` (`16px`) with `1rem` gutters. Content cascades linearly to guarantee readability without horizontal compression.

Component padding follows a strict 8pt modular rhythm: compact components (badges, chips) utilize `space-xs` and `space-sm`, while content cards and hero containers strictly consume `space-md` through `space-xl`.

## Elevation & Depth

Visual hierarchy is maintained primarily through **tonal surface layering** and **low-contrast architectural outlines**, deliberately minimizing heavy blur shadows to sustain an academic, editorial aesthetic.

- **Level 0 (Canvas):** The base canvas uses `surface-stone` (`#F8F9FA` or `#F3F4F6`), establishing a soft, neutral ground.
- **Level 1 (Cards & Modules):** Pure white containers (`#FFFFFF`) layered on the stone canvas, defined by a 1px solid stroke in `border-neutral` (`#B8BABB` at 60% opacity) and an ambient, hairline shadow (`0 1px 3px rgba(28, 36, 33, 0.05)`).
- **Level 2 (Interactive Floating Elements):** Dropdown navigation menus, date pickers, and active hover cards elevate using an ambient, slate-tinted shadow: `0 8px 24px -4px rgba(28, 36, 33, 0.08), 0 2px 6px -1px rgba(28, 36, 33, 0.04)`.
- **Level 3 (Modal Overlays & Urgent Alerts):** Alert banners and modal dialogs sit atop a 40% opacity slate charcoal scrim (`#1C2421`), using `0 16px 32px -8px rgba(28, 36, 33, 0.16)`.

## Shapes

The design system employs a restrained **Soft** shape language (`roundedness: 1`), keeping elements crisp and architectural. 

- Interactive controls such as buttons, form fields, and dropdowns use a consistent `0.25rem` (4px) to `0.375rem` (6px) corner radius.
- Cards, institutional callout boxes, and modal panels use `0.5rem` (8px).
- Badges and status pills utilize full semicircular pill geometry to cleanly differentiate metadata from interactive buttons and structural containers.
- Avatar frames and school house badges preserve circular or crisp shield profiles.

## Components

### Buttons
- **Primary:** Solid `#3A5D33` with white Montserrat text (`label-md`). Hover elevates slightly to `#4C7943`. Padding: `0.75rem 1.5rem`. Corner radius: `4px`.
- **Secondary:** Transparent fill with a 1.5px solid border in `#3A5D33`, text in `#3A5D33`. Hover transitions to a 10% tint of forest green.
- **Tertiary / Urgent Action:** Solid `#D97706` amber with white text for admissions deadlines, emergency school closures, or urgent portal alerts.
- **Subtle / Ghost:** Text-only in `#1C2421` with an underline transition on hover, used within table rows and policy indexes.

### Cards & Hero Banners
- **Academy Card:** `#FFFFFF` background, 1px border (`#B8BABB`), 4px-8px border radius, `1.5rem` internal padding. Features an optional 4px solid top highlight stripe in either forest green or slate charcoal to denote department categories.
- **Hero Banner:** Full-width deep forest green (`#3A5D33`) or slate charcoal (`#1C2421`) container with high-contrast white Montserrat headlines, subtle architectural grid watermark patterns, and golden amber badge accents.

### Form Inputs & Checkboxes
- **Text Inputs:** White background, 1px `#B8BABB` border, 4px border radius, `0.75rem 1rem` padding. On focus: 1.5px `#3A5D33` border with a 3px soft focus ring (`rgba(58, 93, 51, 0.15)`).
- **Checkboxes & Radios:** 18px square/circle with a 1.5px `#1C2421` border. When selected, filled with `#3A5D33` showing a crisp white checkmark or dot.

### Badges, Chips & Alerts
- **Metadata Badges:** Uppercase Montserrat (`badge-caps`), padding `0.25rem 0.625rem`, pill-shaped.
  - *Academic / Trust:* `#E9EFE9` background with `#3A5D33` text.
  - *Alert / Term Date:* `#FEF3C7` background with `#D97706` text.
  - *Neutral:* `#F3F4F6` background with `#1C2421` text.
- **Statutory Notice Banners:** Full-width strip on `#1C2421` with an Amber accent line, white body copy, and a direct high-contrast secondary action button.

### Lists & Tables
- **Curriculum & Policy Lists:** Alternating subtle zebra striping (`#FFFFFF` and `#F8F9FA`), separated by 1px `#F3F4F6` dividers. Hover states tint to `#E9EFE9` with an arrow cue on the trailing edge.