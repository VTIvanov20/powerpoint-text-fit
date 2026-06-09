import { HorizontalAnchor, ShapeBounds, VerticalAnchor } from "../types/fitting"

export function anchorHorizontal(
    original: ShapeBounds,
    newWidth: number,
    anchor: HorizontalAnchor
): number {
    switch (anchor) {
        case "center":
        return original.left + (original.width - newWidth) / 2;

        case "right":
        return original.left + original.width - newWidth;

        case "left":
        default:
        return original.left;
    }
}

export function anchorVertical(
    original: ShapeBounds,
    newHeight: number,
    anchor: VerticalAnchor
): number {
    switch (anchor) {
    case "middle":
        return original.top + (original.height - newHeight) / 2;

    case "bottom":
        return original.top + original.height - newHeight;

    case "top":
    default:
        return original.top;
    }
}