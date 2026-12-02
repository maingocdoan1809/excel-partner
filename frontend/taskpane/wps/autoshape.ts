/**
 * VBA's `MsoAutoShapeType` by the names the tools use (Office's `GeometricShapeType` names), shared by the three WPS applications. WPS does
 * not export the constants to the page, so the numbers are here. A name this table lacks is reported with examples, never guessed.
 */
export const AUTO_SHAPE: Readonly<Record<string, number>> = {
  Rectangle: 1, Parallelogram: 2, Trapezoid: 3, Diamond: 4, RoundRectangle: 5, Octagon: 6, Triangle: 7, RightTriangle: 8, Ellipse: 9, Hexagon: 10,
  Plus: 11, Pentagon: 12, Can: 13, Cube: 14, Bevel: 15, FoldedCorner: 16, SmileyFace: 17, Donut: 18, NoSmoking: 19, BlockArc: 20, Heart: 21,
  LightningBolt: 22, Sun: 23, Moon: 24, Arc: 25, RightArrow: 33, LeftArrow: 34, UpArrow: 35, DownArrow: 36, LeftRightArrow: 37, UpDownArrow: 38,
  QuadArrow: 39, BentArrow: 41, UTurnArrow: 42, HomePlate: 51, Chevron: 52,
  Star4: 91, Star5: 92, Star8: 93, Star16: 94, Star24: 95, Star32: 96, Star6: 147, Star7: 148, Star10: 149, Star12: 150,
  Wave: 103, DoubleWave: 104, WedgeRectCallout: 105, WedgeRRectCallout: 106, WedgeEllipseCallout: 107, CloudCallout: 108,
  Frame: 158, HalfFrame: 159, Teardrop: 160, Chord: 161, Corner: 162, Cloud: 179,
  FlowChartProcess: 61, FlowChartAlternateProcess: 62, FlowChartDecision: 63, FlowChartInputOutput: 64, FlowChartPredefinedProcess: 65,
  FlowChartDocument: 67, FlowChartTerminator: 69, FlowChartPreparation: 70, FlowChartManualInput: 71, FlowChartManualOperation: 72,
  FlowChartConnector: 73, FlowChartSummingJunction: 77, FlowChartOr: 78, FlowChartDelay: 84, FlowChartMagneticDisk: 86, FlowChartDisplay: 88,
};

const NAME_OF = new Map<number, string>(Object.entries(AUTO_SHAPE).map(([name, code]) => [code, name]));

/** The name the tools use for a number WPS reports, or undefined for a shape this table does not know. */
export const autoShapeName = (code: number): string | undefined => NAME_OF.get(code);

/** The number for a name, case-insensitively; undefined when the table does not have it. */
export function autoShapeCode(name: string): number | undefined {
  const exact = AUTO_SHAPE[name];
  if (exact !== undefined) return exact;
  const key = Object.keys(AUTO_SHAPE).find((candidate) => candidate.toLowerCase() === name.toLowerCase());
  return key === undefined ? undefined : AUTO_SHAPE[key];
}

export const AUTO_SHAPE_EXAMPLES = "Rectangle, RoundRectangle, Ellipse, Triangle, Diamond, RightArrow, Chevron, Star5, Hexagon, Cloud";
