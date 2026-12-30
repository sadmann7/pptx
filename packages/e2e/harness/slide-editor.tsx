/**
 * The docs playground's `PresentationEditor` on a real deck, for the slide
 * actions it adds on top of the primitives. The spec reads the model through
 * `__editStore` and waits on `__editsSettled`.
 *
 * Query params:
 *   file    deck to load, served from fixtures/ (default basic.pptx)
 *   styled  load the docs' Tailwind styles
 */
import * as React from "react";

import type { PresentationStore } from "@diceui/pptx";
import { useCreatePresentationStore } from "@diceui/pptx";
import { createRoot } from "react-dom/client";

import { PresentationEditor } from "../../../apps/docs/src/components/presentation-editor";
import { Toaster } from "../../ui/src/components/sonner";

const params = new URLSearchParams(location.search);
const file = params.get("file") ?? "basic.pptx";
if (params.has("styled")) await import("../../ui/src/styles/globals.css");

function trackEdits(store: PresentationStore): void {
  const pending = new Set<Promise<unknown>>();
  const edit = store.edit;
  store.edit = (op) => {
    const run = edit(op);
    const settled: Promise<boolean> = run.then(
      () => pending.delete(settled),
      () => pending.delete(settled),
    );
    pending.add(settled);
    return run;
  };
  window.__editsSettled = async () => {
    while (pending.size > 0) await Promise.all(pending);
  };
}

function App() {
  const store = useCreatePresentationStore();

  React.useEffect(() => {
    trackEdits(store);
    window.__editStore = store;
    fetch(`/${file}`)
      .then((response) => response.arrayBuffer())
      .then((buffer) =>
        store.load(buffer, { readOnly: false, embedFonts: false }),
      )
      .then(() => {
        window.__editingReady = true;
      })
      .catch((error: unknown) => {
        window.__renderError = String(error);
      });
  }, [store]);

  return (
    <>
      <PresentationEditor store={store} className="h-screen" />
      <Toaster />
    </>
  );
}

createRoot(document.getElementById("slide-editor-root")!).render(<App />);
