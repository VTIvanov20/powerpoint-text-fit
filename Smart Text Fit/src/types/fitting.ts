export type FitMode = "width" | "height" | "both";

export type HorizontalAnchor =
  | "left"
  | "center"
  | "right";

export type VerticalAnchor =
  | "top"
  | "middle"
  | "bottom";

export interface ShapeBounds {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface FitOptions {
  // When fitting width or both dimensions, ignore automatic word wrapping and size around explicit line breaks
  compactWidth: boolean;

  // Horizontal fallback when a text range contains mixed paragraph alignments or justified/distributed text
  mixedHorizontalAnchor: HorizontalAnchor;

  skipEmptyText: boolean;
}

export interface FitResult {
  selected: number;
  fitted: number;
  skipped: number;
  errors: string[];
}

export const DEFAULT_FIT_OPTIONS: FitOptions = {
  compactWidth: true,
  mixedHorizontalAnchor: "left",
  skipEmptyText: true,
};