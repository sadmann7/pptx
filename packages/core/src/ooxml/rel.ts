import { parseXml } from "./xml";

export interface RelEntry {
  type: string;
  target: string;
  targetMode?: string;
}

export function isExternalTargetMode(targetMode: string | undefined): boolean {
  return targetMode?.trim().toLowerCase() === "external";
}

export function stripUriSuffix(target: string): string {
  const suffixIndex = target.search(/[?#]/);
  return suffixIndex >= 0 ? target.slice(0, suffixIndex) : target;
}

function decodeUriPathSegment(segment: string): string {
  try {
    return decodeURIComponent(segment);
  } catch {
    return segment;
  }
}

// Model paths like slide ids and rel targets may be percent-decoded while zip
// entry paths keep the original encoding.
export function decodeZipPath(path: string): string {
  return path.split("/").map(decodeUriPathSegment).join("/");
}

export function containingDir(partPath: string): string {
  return partPath.slice(0, Math.max(0, partPath.lastIndexOf("/")));
}

export function relsPathFor(partPath: string): string {
  const fileName = partPath.slice(partPath.lastIndexOf("/") + 1);
  return `${containingDir(partPath)}/_rels/${fileName}.rels`;
}

export function parseRels(xmlString: string): Map<string, RelEntry> {
  const result = new Map<string, RelEntry>();

  if (!xmlString) return result;

  const root = parseXml(xmlString);
  if (!root.exists()) return result;

  const relationships = root.children("Relationship");
  for (const rel of relationships) {
    const id = rel.attr("Id");
    const type = rel.attr("Type");
    const target = rel.attr("Target");
    const targetMode = rel.attr("TargetMode");

    if (id && type !== undefined && target !== undefined) {
      result.set(id, { type, target, targetMode });
    }
  }

  return result;
}

export function resolveRelTarget(basePath: string, target: string): string {
  const targetPath = stripUriSuffix(target);

  // Absolute targets are package-root relative.
  if (targetPath.startsWith("/")) {
    return decodeZipPath(targetPath.slice(1).replace(/\\/g, "/"));
  }

  const baseParts = basePath.replace(/\\/g, "/").split("/").filter(Boolean);
  const targetParts = targetPath
    .replace(/\\/g, "/")
    .split("/")
    .filter(Boolean)
    .map(decodeUriPathSegment);

  const resolved = [...baseParts];
  for (const part of targetParts) {
    if (part === "..") {
      resolved.pop();
    } else if (part !== ".") {
      resolved.push(part);
    }
  }

  return resolved.join("/");
}
