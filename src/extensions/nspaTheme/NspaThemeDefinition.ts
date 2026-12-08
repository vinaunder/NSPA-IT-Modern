/**
 * NSPA composed look for SharePoint Server 2019 / SE: colour palette (.spcolor) and font scheme (.spfont),
 * the theming the platform supports (custom modern themes are SharePoint Online only).
 * Colours mirror src/styles/_tokens.module.scss (Figma variables nspa/*): keep both in step.
 */

/** Figma variables nspa/color/* (RRGGBB). */
export const NSPA_COLORS: { [token: string]: string } = {
  primary: '004990',
  hover: '003B73',
  secondary: '102B49',
  accent: '118ACB',
  midnight: '081B31',
  ink: '132A43',
  soft: 'BBD3EB',
  bluewash: 'E7F2FC',
  surface: 'FFFFFF',
  subtle: 'F1F5FA',
  muted: '52667B',
  border: 'D6E2EE',
  success: '176348',
  pending: '7D4500',
  danger: '9C2738',
  // Not a Figma variable: disabled text/lines (muted at ~60% on white), needed by the palette slots
  disabled: '97A4B1',
  // Not a Figma variable: chart gridline colour used by the ChartControl specimens
  gridline: 'E3EDF5'
};

const C: { [token: string]: string } = NSPA_COLORS;

/** AARRGGBB with the given opacity (0–1). */
function alpha(hex: string, opacity: number): string {
  const a: string = `0${Math.round(opacity * 255).toString(16)}`.slice(-2).toUpperCase();
  return `${a}${hex}`;
}

/**
 * Palette slot → colour. Slot names are the ones of SharePoint's own .spcolor files
 * (15\TEMPLATE\LAYOUTS\…\palette001.spcolor); slots not listed keep SharePoint's defaults.
 */
export const NSPA_PALETTE: { [slot: string]: string } = {
  // Text
  BodyText: C.ink,
  SubtleBodyText: C.muted,
  StrongBodyText: C.midnight,
  DisabledText: C.disabled,
  SiteTitle: C.primary,
  WebPartHeading: C.ink,
  ErrorText: C.danger,
  AccentText: C.primary,
  SearchURL: C.success,
  Hyperlink: C.primary,
  Hyperlinkfollowed: C.secondary,
  HyperlinkActive: C.hover,
  CommandLinks: C.ink,
  CommandLinksSecondary: C.muted,
  CommandLinksHover: C.primary,
  CommandLinksPressed: C.hover,
  CommandLinksDisabled: C.disabled,
  // Backgrounds
  BackgroundOverlay: alpha(C.surface, 0.85),
  DisabledBackground: C.subtle,
  PageBackground: C.surface,
  HeaderBackground: alpha(C.surface, 0.85),
  FooterBackground: alpha(C.surface, 0.85),
  SelectionBackground: alpha(C.soft, 0.5),
  HoverBackground: alpha(C.bluewash, 0.8),
  RowAccent: C.primary,
  // Lines
  StrongLines: C.muted,
  Lines: C.border,
  SubtleLines: C.gridline,
  DisabledLines: C.gridline,
  AccentLines: C.accent,
  DialogBorder: C.border,
  // Navigation
  Navigation: C.ink,
  NavigationAccent: C.primary,
  NavigationHover: C.primary,
  NavigationPressed: C.hover,
  NavigationHoverBackground: alpha(C.bluewash, 0.8),
  NavigationSelectedBackground: C.bluewash,
  // Emphasis (primary buttons, selected tiles)
  EmphasisText: C.surface,
  EmphasisBackground: C.primary,
  EmphasisHoverBackground: C.hover,
  EmphasisBorder: C.primary,
  EmphasisHoverBorder: C.hover,
  SubtleEmphasisText: C.muted,
  SubtleEmphasisCommandLinks: C.ink,
  SubtleEmphasisBackground: C.subtle,
  // Top bar (classic) and header
  TopBarText: C.muted,
  TopBarBackground: C.subtle,
  TopBarHoverText: C.ink,
  TopBarPressedText: C.primary,
  HeaderText: C.ink,
  HeaderSubtleText: C.muted,
  HeaderDisableText: C.disabled,
  HeaderNavigationText: C.ink,
  HeaderNavigationHoverText: C.primary,
  HeaderNavigationPressedText: C.hover,
  HeaderNavigationSelectedText: C.primary,
  HeaderLines: C.border,
  HeaderAccentLines: C.primary,
  HeaderDisabledBackground: C.subtle,
  // Buttons
  ButtonText: C.ink,
  ButtonDisabledText: C.disabled,
  ButtonBackground: C.surface,
  ButtonHoverBackground: C.bluewash,
  ButtonPressedBackground: C.soft,
  ButtonDisabledBackground: C.subtle,
  ButtonBorder: C.border,
  ButtonHoverBorder: C.accent,
  ButtonPressedBorder: C.primary,
  ButtonDisabledBorder: C.gridline,
  ButtonGlyph: C.muted,
  ButtonHoverText: C.ink,
  ButtonPressedText: C.midnight,
  ButtonGlyphActive: C.primary,
  ButtonGlyphDisabled: C.disabled,
  // Tiles
  TileText: C.surface,
  TileBackgroundOverlay: alpha(C.midnight, 0.5),
  // Content accents (charts, tables, theme colours in the editor)
  ContentAccent1: C.primary,
  ContentAccent2: C.accent,
  ContentAccent3: C.success,
  ContentAccent4: C.pending,
  ContentAccent5: C.secondary,
  ContentAccent6: C.danger,
  // Suite bar (Figma Suite Bar 9:198, midnight band)
  SuiteBarBackground: C.midnight,
  SuiteBarHoverBackground: C.secondary,
  SuiteBarText: C.surface,
  SuiteBarDisabledText: C.soft,
  SuiteBarHoverText: C.surface
};

function escapeXml(value: string): string {
  return (value || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** The .spcolor file. */
export function buildColorPalette(): string {
  const colors: string = Object.keys(NSPA_PALETTE)
    .map((slot: string) => `  <s:color name="${slot}" value="${NSPA_PALETTE[slot]}" />`)
    .join('\r\n');
  return '<?xml version="1.0" encoding="utf-8"?>\r\n'
    + '<s:colorPalette isInverted="false" previewSlot1="BackgroundOverlay" previewSlot2="BodyText" previewSlot3="AccentText" '
    + 'xmlns:s="http://schemas.microsoft.com/sharepoint/">\r\n'
    + `${colors}\r\n</s:colorPalette>\r\n`;
}

export interface IFontOptions {
  /** Body text, e.g. "Segoe UI" or "Inter". */
  bodyFont: string;
  /** Titles and headings, e.g. "Segoe UI Semibold" or "Inter". */
  headingFont: string;
  /** Optional WOFF served by the farm (e.g. Inter) so clients without the font installed can use it. */
  woffUrl?: string;
}

/**
 * The .spfont file. Inter is the design font; on-premises clients usually don't have it, so the
 * default is the Segoe UI family SharePoint already uses (same fallback as $nspa-font-family).
 */
export function buildFontScheme(o: IFontOptions): string {
  const latin: (typeface: string) => string = (typeface: string) =>
    `<s:latin typeface="${escapeXml(typeface)}"${o.woffUrl ? ` woffsrc="${escapeXml(o.woffUrl)}"` : ''} />`;
  const slot: (name: string, typeface: string) => string = (name: string, typeface: string) =>
    `    <s:fontSlot name="${name}">\r\n      ${latin(typeface)}\r\n      <s:ea typeface="" />\r\n      <s:cs typeface="" />\r\n    </s:fontSlot>`;
  const slots: string = [
    slot('title', o.headingFont),
    slot('navigation', o.bodyFont),
    slot('small-heading', o.headingFont),
    slot('heading', o.headingFont),
    slot('large-heading', o.headingFont),
    slot('body', o.bodyFont),
    slot('large-body', o.bodyFont)
  ].join('\r\n');
  return '<?xml version="1.0" encoding="utf-8"?>\r\n'
    + '<s:fontScheme name="NSPA" previewSlot1="title" previewSlot2="body" xmlns:s="http://schemas.microsoft.com/sharepoint/">\r\n'
    + `  <s:fontSlots>\r\n${slots}\r\n  </s:fontSlots>\r\n</s:fontScheme>\r\n`;
}
