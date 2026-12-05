import { isMarkdownPreferred, rewritePath } from "fumadocs-core/negotiation";
import { type NextRequest, NextResponse } from "next/server";

import { DOCS_CONTENT_ROUTE, DOCS_ROUTE } from "@/lib/constants";

const docsPathRewriter = rewritePath(
  `${DOCS_ROUTE}{/*path}`,
  `${DOCS_CONTENT_ROUTE}{/*path}/content.md`,
);
const suffixPathRewriter = rewritePath(
  `${DOCS_ROUTE}{/*path}.md`,
  `${DOCS_CONTENT_ROUTE}{/*path}/content.md`,
);

function withVary(response: NextResponse) {
  response.headers.append("Vary", "Accept");
  return response;
}

function rewrite(request: NextRequest, pathname: string) {
  return withVary(NextResponse.rewrite(new URL(pathname, request.nextUrl)));
}

export default function proxy(request: NextRequest) {
  const { pathname } = request.nextUrl;

  const suffixPath = suffixPathRewriter.rewrite(pathname);
  if (suffixPath) return rewrite(request, suffixPath);

  if (isMarkdownPreferred(request)) {
    const docsPath = docsPathRewriter.rewrite(pathname);
    if (docsPath) return rewrite(request, docsPath);
  }

  return withVary(NextResponse.next());
}

export const config = {
  matcher: ["/docs.md", "/docs/:path*"],
};
