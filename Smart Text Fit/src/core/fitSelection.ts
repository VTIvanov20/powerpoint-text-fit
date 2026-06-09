import {
  DEFAULT_FIT_OPTIONS,
  FitMode,
  FitOptions,
  FitResult,
  ShapeBounds,
} from "../types/fitting";

import { anchorHorizontal, anchorVertical } from "./anchors";
import { getHorizontalAnchor, getVerticalAnchor } from "./alignment";
import { isSupportedTextShape } from "./shapeSupport";
import { checkPowerPointSupport } from "./officeSupport";

interface ShapeWorkItem {
  shape: PowerPoint.Shape;
  frame: PowerPoint.TextFrame;
  original: ShapeBounds;
  originalWordWrap: boolean;
  horizontalAnchor: ReturnType<typeof getHorizontalAnchor>;
  verticalAnchor: ReturnType<typeof getVerticalAnchor>;
}

export async function fitSelectedShapes(
    mode: FitMode,
    partialOptions: Partial<FitOptions> = {}
): Promise<FitResult> {
    const support = checkPowerPointSupport()

    if (!support.supported) {
        throw new Error(support.reason)
    }

    const options: FitOptions = {
        ...DEFAULT_FIT_OPTIONS,
        ...partialOptions,
    }

    return PowerPoint.run(async (context) => {
        const selectedShapes = context.presentation.getSelectedShapes()

        selectedShapes.load(
            "items/id,items/name,items/type," + "items/left,items/top,items/width,items/height"
        );

        await context.sync()

        const result: FitResult = {
            selected: selectedShapes.items.length,
            fitted: 0,
            skipped: 0,
            errors: [],
        }

        if (selectedShapes.items.length === 0) {
            return result;
        }

        const candidates = selectedShapes.items.filter((shape) => {
            const supported = isSupportedTextShape(shape.type)

            if (!supported) {
                result.skipped += 1
            }

            return supported;
        })

        /*
        * Loading text-frame properties is kept separate from shape loading.
        * This prevents unsupported shape types from causing the whole request batch to fail.
        */
        candidates.forEach((shape) => {
            shape.textFrame.load(
            "hasText,wordWrap,autoSizeSetting,verticalAlignment"
            );

            shape.textFrame.textRange.load(
            "text,paragraphFormat/horizontalAlignment"
            );
        });

        await context.sync()

        const workItems: ShapeWorkItem[] = []

        for (const shape of candidates) {
            const frame = shape.textFrame
            const text = frame.textRange.text ?? ""

            if (!frame.hasText || (options.skipEmptyText && text.length === 0)) {
                result.skipped += 1
                continue
            }

            workItems.push({
                shape,
                frame,
                original: {
                    left: shape.left,
                    top: shape.top,
                    width: shape.width,
                    height: shape.height,
                },
                originalWordWrap: frame.wordWrap,
                horizontalAnchor: getHorizontalAnchor(
                    frame.textRange.paragraphFormat.horizontalAlignment,
                    options
                ),
                verticalAnchor: getVerticalAnchor(frame.verticalAlignment),
            });
        }

        if (workItems.length === 0) {
            return result;
        }

        /*
        * Measurement phase.
        *
        * Width/both:
        *   Disable wrapping so PowerPoint measures explicit text lines.
        *
        * Height:
        *   Enable wrapping and retain the current shape width so height is
        *   measured for the existing line wrapping.
        */
        for (const item of workItems) {
            if (mode === "width" || mode === "both") {
                item.frame.wordWrap = !options.compactWidth
            } else {
                item.frame.wordWrap = true;
                item.shape.width = item.original.width
            }

            item.frame.autoSizeSetting = PowerPoint.ShapeAutoSize.autoSizeShapeToFitText
        }

        await context.sync();

        /*
        * PowerPoint has now changed the shape dimensions. Load those
        * dimensions as the measured content bounds.
        */
        workItems.forEach(({ shape }) => {
            shape.load("left,top,width,height")
        })

        await context.sync();

        for (const item of workItems) {
            const measuredWidth = item.shape.width
            const measuredHeight = item.shape.height

            const finalWidth = mode === "height" ? item.original.width : measuredWidth

            const finalHeight = mode === "width" ? item.original.height : measuredHeight

            // Turn off persistent PowerPoint autosizing. This makes the operation a one-time fit rather than a permanent auto-resize behaviour.
            item.frame.autoSizeSetting = PowerPoint.ShapeAutoSize.autoSizeNone
            item.frame.wordWrap = item.originalWordWrap
            item.shape.width = finalWidth;
            item.shape.height = finalHeight;

            item.shape.left = anchorHorizontal(
                item.original,
                finalWidth,
                item.horizontalAnchor
            );

            item.shape.top = anchorVertical(
                item.original,
                finalHeight,
                item.verticalAnchor
            );

            result.fitted += 1
        }

        await context.sync()
        return result
    });
}