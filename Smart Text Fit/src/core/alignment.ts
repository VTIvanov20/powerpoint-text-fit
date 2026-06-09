import { FitOptions, HorizontalAnchor, VerticalAnchor } from "../types/fitting"

export function getHorizontalAnchor(
    alignment:
        | PowerPoint.ParagraphHorizontalAlignment
        | string
        | null,
    options: FitOptions
): HorizontalAnchor {
    if (!alignment) {
        return options.mixedHorizontalAnchor
    }

    // amazing types microsoft, thank you
    switch (String(alignment).toLowerCase()) {
        case "center":
            return "center"

        case "right":
            return "right"

        case "left":
            return "left"

        case "justify":
        case "justifylow":
        case "distributed":
        case "thaidistributed":
        default:
            return options.mixedHorizontalAnchor
    }
}

export function getVerticalAnchor(
    alignment: PowerPoint.TextVerticalAlignment | string
): VerticalAnchor {
    const value = String(alignment).toLowerCase();

    if (value.startsWith("middle")) {
        return "middle"
    }

    if (value.startsWith("bottom")) {
        return "bottom"
    }

    return "top"
}