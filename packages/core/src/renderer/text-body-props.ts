import type { TextBody } from "../model/nodes/shape";
import { SafeXmlNode } from "../ooxml/xml";

const AUTOFIT_NAMES = ["noAutofit", "normAutofit", "spAutoFit"];

// Layout/master bodyPr applies only when the slide shape omits the child entirely.
export function getEffectiveBodyPrChild(
  textBody: TextBody | undefined,
  childName: string,
): SafeXmlNode | undefined {
  const own = textBody?.bodyProperties?.child(childName);
  if (own?.exists()) return own;
  // The autofit modes are one choice, so any of them replaces an inherited one.
  if (
    AUTOFIT_NAMES.includes(childName) &&
    AUTOFIT_NAMES.some((name) => textBody?.bodyProperties?.child(name).exists())
  )
    return undefined;

  const inherited = textBody?.layoutBodyProperties?.child(childName);
  if (inherited?.exists()) return inherited;

  return undefined;
}
