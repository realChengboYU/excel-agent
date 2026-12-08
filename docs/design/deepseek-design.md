---
version: alpha
name: "DeepSeek"
website: "https://www.deepseek.com"
description: >-
  A Chinese open-weight AI research lab whose landing page operates at radical minimum — a white-to-light-blue gradient canvas carrying only the wordmark at display scale (30px weight 700), a bilingual tagline in Chinese, and two frosted-glass-style entry cards ("Start Chat" and "API Platform") in Inter at 15px, with all structural borders in light gray (#e5e7eb), text in a slate palette running from near-black (#000000) through mid-slate (#475569) to muted-slate (#94a3b8), and no primary CTA fill color of any kind — the antithesis of conversion-optimized startup design.

seo:
  title: "DeepSeek Design System — Misty Gradient and Slate Inter"
  metaDescription: "DeepSeek's minimal landing as a DESIGN.md: a white-to-blue gradient canvas, frosted entry cards and Inter on a slate scale, with no primary CTA color."
  highlights:
    - "No primary CTA fill — the two entry cards use frosted-glass backgrounds on a gradient canvas; no button uses a brand-color fill anywhere on the page"
    - "Gradient canvas — a white-to-light-blue atmospheric background runs the full-height landing, sourced from --ds-background-start-rgb (214,219,220) and end (255,255,255)"
    - "Five-step slate text palette — pure black (#000000) through mid-slate (#475569), cool-slate (#64748b), muted-slate (#94a3b8), and near-white (#ffffff), all Tailwind Slate tokens"
    - "Inter across all tiers — the single typeface with a 15px body and 30px bold display, no separate display family or mono accent"
    - "Bilingual Chinese/English layout — Chinese wordmark and Chinese tagline as the hero content, with an English language toggle in the top-right navigation"
  tags:
    - "AI & LLM Platforms"
  lastUpdated: "2026-05-18"
  author:
    name: "Dov Azencot"
    url: "https://x.com/dovazencot"
  opening: |
    DeepSeek's landing page is the quietest entry point of any major AI lab in 2026. The full-page canvas is a gradient — white at the bottom, a cool misty blue-gray at the top — and against it sits only the wordmark at display scale, a Chinese tagline ("探索未至之境" — "Explore the uncharted territories"), and two entry cards with rounded corners and no background fill. There is no hero section. There is no sub-headline pitch. There is no CTA button in any brand color. Where OpenAI uses a near-black canvas with white display type, Anthropic uses warm cream with editorial serif display, and Google Gemini uses full-spectrum brand colors for each model tier, DeepSeek uses nothing but a gradient and two cards — a restraint so extreme it reads less as minimalism than as institutional confidence. The page assumes you already know why you're here.

    The DESIGN.md file captures what little the page exposes: 10 color tokens covering the five-step slate text palette and the light structural grays; 5 typography tokens all running Inter at weights 400 and 700 across a narrow 14-30px range; 3 border-radius values (6px dominant, 16px and 18px for cards); 8 spacing values; and 12 component definitions covering the gradient hero, the entry cards, the wordmark display, the footer link columns, and the navigation. The extraction captured no primary button component — the page has none. This is the only AI lab landing in the design directory with zero interactive fill components.

    Feed this file to an AI coding tool and it reproduces DeepSeek's specific moves: atmospheric gradient canvas instead of a flat background fill, pure slate-scale text without a brand accent, Inter at the same sizes across every tier, and the two-card entry pattern with frosted-glass treatment. The system rewards study if you're building a portal or gateway product that needs to project authority through restraint rather than through conversion optimization. The lesson is negative space as positioning — a page with nothing to prove because the product's reputation precedes it.

  related:
    - href: "/design"
      title: "Browse all design systems"
      description: "The full directory of DESIGN.md files on shadcn.io, with live mockups for each."
    - href: "https://www.deepseek.com"
      title: "DeepSeek — official site"
      description: "DeepSeek's public marketing site — the source of truth for the live tokens captured in this file."
    - href: "https://github.com/google-labs-code/design.md"
      title: "The DESIGN.md specification"
      description: "Google Labs' open spec for machine-readable design system files — the format this page is built on."
  questions:
    - id: "primary-color"
      title: "What is DeepSeek's primary brand color?"
      answer: "DeepSeek does not expose a primary brand fill color on its landing page. The logo uses a blue tone (approximately #4d6bfe, which appears 4 times in the extraction) but this blue never appears as a button fill, card background, or CTA highlight anywhere on the page. The structural borders are all in light gray (#e5e7eb). Text runs a five-step slate palette from pure black (#000000) to muted slate (#94a3b8). If you must identify a brand color for implementation, the wordmark blue (#4d6bfe) is the closest candidate — but it appears only in the SVG logo mark itself, not in any interactive component."
    - id: "typography"
      title: "What typeface does DeepSeek use?"
      answer: "DeepSeek's CSS declares Inter as the primary typeface through the --dsw-font-family variable, which resolves the full system stack: 'quote-cjk-patch', Inter, system-ui, -apple-system, 'Segoe UI', Roboto, and further fallbacks. The 'quote-cjk-patch' prefix is a CJK-specific font patch that handles Chinese character rendering for the bilingual content. In practice on an English-only build, Inter is the effective typeface. Body text runs at 15px weight 400; the single display moment (the Chinese wordmark heading) runs at 30px weight 700. There is no separate display family, no serif tier, and no monospace accent."
    - id: "canvas-color"
      title: "What is DeepSeek's background — is it a gradient or a flat color?"
      answer: "The background is a CSS gradient interpolating between two values declared in the CSS variables: --ds-background-start-rgb is '214,219,220' (a cool blue-gray) and --ds-background-end-rgb is '255,255,255' (white). The gradient runs vertically, with the misty blue-gray at the top of the viewport fading to white at the bottom. This creates an atmospheric effect that reads as sky-above-cloud — the wordmark appears to float in a cool haze. The gradient values are not exposed as hex tokens in the extraction's color cluster (they appear only in the CSS variables object), but they are the defining visual characteristic of the page."
    - id: "entry-card-design"
      title: "How are the two entry cards designed, and what fills them?"
      answer: "The two entry cards ('Start Chat' / 开始对话 and 'API Platform' / API开放平台) are the only interactive surfaces on the landing page. They use a frosted-glass treatment — a white fill at low opacity against the gradient canvas, with a 1px light gray border (#e5e7eb) and 18px or 16px border radius. The card headlines run at 20px weight 700 in slate-near-black (#000000), with sub-text at 15px weight 400 in mid-slate (#475569). There is no hover fill color captured. The cards have no CTA button inside them — clicking the entire card surface navigates to the destination. This is a purely structural interaction pattern with no conventional interactive affordances."
    - id: "use-in-project"
      title: "Can I use this DESIGN.md to build a portal or gateway product?"
      answer: "Yes — the file captures DeepSeek's specific restraint in token form: atmospheric gradient canvas, five-step slate text palette, Inter across all sizes, frosted-glass entry cards, and zero-fill button pattern. Feed it to Claude or Cursor and the tool can reproduce the gradient-to-white canvas, the two-card entry layout with 16-18px rounding, and the slate text scale. One caveat: this system works precisely because DeepSeek's models are globally recognized. The 'authority through restraint' pattern requires a pre-existing brand reputation to land correctly — if your product is not already known, the same design reads as an empty placeholder rather than as confidence. For a less established product, add a single accent CTA fill using the wordmark blue (#4d6bfe) as the brand voltage."

mockups:
  - "marketing-hero"
  - "dashboard-card-grid"

colors:
  hairline: "#e5e7eb"
  ink: "#000000"
  ink-mid: "#475569"
  ink-secondary: "#334155"
  ink-muted: "#94a3b8"
  ink-subtle: "#64748b"
  canvas: "#ffffff"
  surface-cool: "#f1f5f9"
  logo-blue: "#4d6bfe"
  canvas-start: "#d6dbdc"

typography:
  display-md:
    fontFamily: "quote-cjk-patch, Inter, system-ui, sans-serif"
    fontSize: 30px
    fontWeight: 700
    lineHeight: 36px
    letterSpacing: 0
  body-lg:
    fontFamily: "quote-cjk-patch, Inter, system-ui, sans-serif"
    fontSize: 20px
    fontWeight: 700
    lineHeight: 28px
    letterSpacing: 0
  body-md:
    fontFamily: "quote-cjk-patch, Inter, system-ui, sans-serif"
    fontSize: 15px
    fontWeight: 400
    lineHeight: 22.5px
    letterSpacing: 0
  body-sm:
    fontFamily: "quote-cjk-patch, Inter, system-ui, sans-serif"
    fontSize: 14px
    fontWeight: 400
    lineHeight: 20px
    letterSpacing: 0
  body-sm-bold:
    fontFamily: "quote-cjk-patch, Inter, system-ui, sans-serif"
    fontSize: 15px
    fontWeight: 700
    lineHeight: 22.5px
    letterSpacing: 0

rounded:
  none: "0px"
  sm: "6px"
  lg: "16px"
  xl: "18px"

spacing:
  xs: "4px"
  sm: "8px"
  md: "12px"
  base: "24px"
  lg: "32px"
  xl: "40px"
  2xl: "64px"
  3xl: "128px"

components:
  top-nav:
    backgroundColor: "transparent"
    textColor: "{colors.ink-mid}"
    typography: "{typography.body-md}"
    padding: "0px 32px"
    height: "56px"
  nav-link:
    backgroundColor: "transparent"
    textColor: "{colors.ink-mid}"
    typography: "{typography.body-md}"
    padding: "4px 8px"
  hero-wordmark:
    backgroundColor: "transparent"
    textColor: "{colors.logo-blue}"
    typography: "{typography.display-md}"
    padding: "0"
  hero-tagline:
    backgroundColor: "transparent"
    textColor: "{colors.ink}"
    typography: "{typography.display-md}"
    padding: "0"
  hero-canvas:
    backgroundColor: "{colors.canvas-start}"
    textColor: "{colors.ink}"
    typography: "{typography.body-md}"
    padding: "128px 0px 160px"
  entry-card:
    backgroundColor: "{colors.canvas}"
    textColor: "{colors.ink}"
    typography: "{typography.body-md}"
    rounded: "{rounded.xl}"
    padding: "24px 32px 28px"
    borderColor: "{colors.hairline}"
  entry-card-heading:
    backgroundColor: "transparent"
    textColor: "{colors.logo-blue}"
    typography: "{typography.body-lg}"
    padding: "0"
  entry-card-body:
    backgroundColor: "transparent"
    textColor: "{colors.ink-mid}"
    typography: "{typography.body-md}"
    padding: "0"
  footer:
    backgroundColor: "{colors.canvas}"
    textColor: "{colors.ink-secondary}"
    typography: "{typography.body-sm}"
    padding: "64px 32px 0px"
  footer-link:
    backgroundColor: "transparent"
    textColor: "{colors.ink-mid}"
    typography: "{typography.body-sm}"
    padding: "4px 0px"
  footer-heading:
    backgroundColor: "transparent"
    textColor: "{colors.ink-secondary}"
    typography: "{typography.body-sm-bold}"
    padding: "0px 0px 12px"
  legal-text:
    backgroundColor: "transparent"
    textColor: "{colors.ink-muted}"
    typography: "{typography.body-sm}"
    padding: "0"
