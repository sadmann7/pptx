/**
 * A read-only viewer that fills the window, with wheel navigation and wheel
 * zoom on and no `Selection` over the slide. The spec reads the store through
 * `__viewerStore`.
 *
 * Query params:
 *   file  deck to load, served from fixtures/ (default basic.pptx)
 */
import * as React from "react";

import { Presentation, useCreatePresentationStore } from "@diceui/pptx";
import { createRoot } from "react-dom/client";

const file = new URLSearchParams(location.search).get("file") ?? "basic.pptx";

function App() {
  const store = useCreatePresentationStore();

  React.useEffect(() => {
    window.__viewerStore = store;
    fetch(`/${file}`)
      .then((response) => response.arrayBuffer())
      .then((buffer) => store.load(buffer, { embedFonts: false }))
      .then(() => {
        window.__viewerLoaded = true;
      })
      .catch((error: unknown) => {
        window.__renderError = String(error);
      });
  }, [store]);

  return (
    <Presentation.Provider store={store}>
      <Presentation.Viewport
        scrollNavigation
        scrollZoom
        style={{ display: "flex", height: "100vh" }}
      >
        <Presentation.Slide />
      </Presentation.Viewport>
    </Presentation.Provider>
  );
}

createRoot(document.getElementById("viewer-root")!).render(<App />);
