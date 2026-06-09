const SUPPORTED_TYPES = new Set<string>([
  PowerPoint.ShapeType.textBox,
  PowerPoint.ShapeType.geometricShape,
  PowerPoint.ShapeType.callout,
  PowerPoint.ShapeType.placeholder,
]);

export function isSupportedTextShape(
  shapeType: PowerPoint.ShapeType | string
): boolean {
  return SUPPORTED_TYPES.has(String(shapeType));
}