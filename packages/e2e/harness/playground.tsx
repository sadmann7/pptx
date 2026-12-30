/**
 * The docs playground with its `?data=` switcher, and the docs pages' Copy Page
 * button. Specs decide what each request returns.
 */
import * as React from "react";

import { createRoot } from "react-dom/client";

import { DocActions } from "../../../apps/docs/src/components/doc-actions";
import { PresentationPlayground } from "../../../apps/docs/src/components/presentation-playground";
import { Toaster } from "../../ui/src/components/sonner";

const searchParams = Promise.resolve(
  Object.fromEntries(new URLSearchParams(location.search)),
);

createRoot(document.getElementById("playground-root")!).render(
  <React.Suspense>
    <DocActions markdownUrl="/page.md" />
    <PresentationPlayground searchParams={searchParams} />
    <Toaster />
  </React.Suspense>,
);
