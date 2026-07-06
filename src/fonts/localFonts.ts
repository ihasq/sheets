import type { FontData } from "../types/browser";

export type LocalFontMetadata = {
  family: string;
  fullName: string;
  postscriptName: string;
  style: string;
  available: boolean;
};

export type LocalFontState =
  | { status: "unsupported"; fonts: LocalFontMetadata[]; message: string }
  | { status: "prompt"; fonts: LocalFontMetadata[]; message: string }
  | { status: "granted"; fonts: LocalFontMetadata[]; message: string }
  | { status: "denied"; fonts: LocalFontMetadata[]; message: string };

export async function queryLocalFontMetadata(): Promise<LocalFontState> {
  if (!window.queryLocalFonts) {
    return {
      status: "unsupported",
      fonts: fallbackFonts(),
      message: "Local Font Access API is unavailable; using compatible fallback fonts.",
    };
  }
  try {
    const fonts = await window.queryLocalFonts();
    return {
      status: "granted",
      fonts: fonts.map(toMetadata),
      message: `Loaded ${fonts.length} local fonts for metrics-aware rendering.`,
    };
  } catch (error) {
    const reason = error instanceof Error && error.message ? error.message : "Local font permission was denied.";
    return {
      status: "denied",
      fonts: fallbackFonts(),
      message: `${reason} Using compatible fallback fonts.`,
    };
  }
}

export async function getFontBlob(font: FontData, purpose: "embed" | "compatibility-check" | "print-preview"): Promise<Blob> {
  if (!["embed", "compatibility-check", "print-preview"].includes(purpose)) {
    throw new Error("Font raw bytes require an explicit compatibility purpose.");
  }
  return font.blob();
}

function toMetadata(font: FontData): LocalFontMetadata {
  return {
    family: font.family,
    fullName: font.fullName,
    postscriptName: font.postscriptName,
    style: font.style,
    available: true,
  };
}

function fallbackFonts(): LocalFontMetadata[] {
  return ["Aptos", "Calibri", "Arial", "system-ui"].map((family) => ({
    family,
    fullName: family,
    postscriptName: family,
    style: "Regular",
    available: false,
  }));
}
