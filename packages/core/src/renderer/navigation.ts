import {
  isExternalTargetMode,
  type RelEntry,
  resolveRelTarget,
} from "../ooxml/rel";
import type { RenderContext } from "./context";

function dirname(path: string): string {
  const normalized = path.replace(/\\/g, "/");
  const slashIndex = normalized.lastIndexOf("/");
  return slashIndex >= 0 ? normalized.slice(0, slashIndex) : "";
}

function stripUriSuffix(path: string): string {
  const suffixIndex = path.search(/[?#]/);
  return suffixIndex >= 0 ? path.slice(0, suffixIndex) : path;
}

function normalizePackagePath(path: string): string {
  return stripUriSuffix(path).replace(/\\/g, "/").replace(/^\/+/, "");
}

// Display order comes from presentation.xml and can differ from slideN.xml numbering.
export function resolveSlideJumpIndex(
  ctx: RenderContext,
  rel: RelEntry,
): number | undefined {
  if (isExternalTargetMode(rel.targetMode)) return undefined;

  const basePath = dirname(ctx.slide.id || "ppt/slides/slide1.xml");
  const targetPath = normalizePackagePath(
    resolveRelTarget(basePath, rel.target),
  );

  const slideIndex = ctx.presentation.slides.findIndex(
    (slide) => normalizePackagePath(slide.id || "") === targetPath,
  );
  return slideIndex >= 0 ? slideIndex : undefined;
}

function currentSlideIndex(ctx: RenderContext): number {
  // Layout and master shapes render with a copy of the slide, whose index can be stale.
  const currentPath = normalizePackagePath(ctx.slide.id || "");
  const byPath = ctx.presentation.slides.findIndex(
    (slide) => normalizePackagePath(slide.id || "") === currentPath,
  );
  if (byPath >= 0) return byPath;

  const byIndex = ctx.slide.index;
  return byIndex >= 0 && byIndex < ctx.presentation.slides.length ? byIndex : 0;
}

function decodeQueryComponent(value: string): string {
  try {
    return decodeURIComponent(value.replace(/\+/g, " "));
  } catch {
    return value;
  }
}

function queryParamCaseInsensitive(
  query: string,
  name: string,
): string | undefined {
  const expectedName = name.toLowerCase();
  for (const part of query.split("&")) {
    const [rawKey, ...rawValue] = part.split("=");
    if (decodeQueryComponent(rawKey).toLowerCase() !== expectedName) continue;
    return decodeQueryComponent(rawValue.join("="));
  }
  return undefined;
}

function resolveShowJumpIndex(
  ctx: RenderContext,
  action: string,
): number | undefined {
  const match = action.match(/^ppaction:\/\/hlinkshowjump\?(.+)$/i);
  if (!match) return undefined;

  const jump = queryParamCaseInsensitive(match[1], "jump")?.toLowerCase();
  const slideCount = ctx.presentation.slides.length;
  if (slideCount === 0) return undefined;

  switch (jump) {
    case "firstslide":
      return 0;
    case "lastslide":
      return slideCount - 1;
    case "nextslide": {
      const nextIndex = currentSlideIndex(ctx) + 1;
      return nextIndex < slideCount ? nextIndex : undefined;
    }
    case "previousslide": {
      const previousIndex = currentSlideIndex(ctx) - 1;
      return previousIndex >= 0 ? previousIndex : undefined;
    }
    default:
      return undefined;
  }
}

export function resolveSlideNavigationIndex(
  ctx: RenderContext,
  action: string | undefined,
  rel?: RelEntry,
): number | undefined {
  const normalizedAction = action?.toLowerCase();
  if (normalizedAction === "ppaction://hlinksldjump" && rel) {
    return resolveSlideJumpIndex(ctx, rel);
  }
  if (action) {
    return resolveShowJumpIndex(ctx, action);
  }
  return undefined;
}

// Resolved on use, since moving or deleting a slide doesn't redraw the links to it.
export function followSlideLink(
  ctx: RenderContext,
  action: string | undefined,
  rel?: RelEntry,
): void {
  const slideIndex = resolveSlideNavigationIndex(ctx, action, rel);
  if (slideIndex !== undefined) ctx.onNavigate?.({ slideIndex });
}

export function slideJumpTitle(slideIndex: number): string {
  return `Go to slide ${slideIndex + 1}`;
}
