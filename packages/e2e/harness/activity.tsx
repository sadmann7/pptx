/**
 * Editable decks inside `<Activity>`, hidden, shown, given another file and
 * unmounted through `__activity`.
 *
 * Query params:
 *   store    "root" (default), "hook-file" or "hook", which loads from outside React
 *   editors  how many to mount (default 1)
 *   strict   wrap them in `StrictMode`
 */
import * as React from "react";
import { flushSync } from "react-dom";

import {
  Presentation,
  useCreatePresentationStore,
  usePresentationStore,
} from "@diceui/pptx";
import { createRoot } from "react-dom/client";

interface EditorProps {
  index: number;
  file: Blob | undefined;
}

const params = new URLSearchParams(location.search);
const store = params.get("store") ?? "root";
const Wrapper = params.has("strict") ? React.StrictMode : React.Fragment;

const root = createRoot(document.getElementById("activity-root")!);
const editors: ActivityEditor[] = Array.from(
  { length: Number(params.get("editors") ?? 1) },
  () => ({ hidden: false, loads: 0, events: [] }),
);

function Deck({ index }: { index: number }) {
  const deckStore = usePresentationStore();
  React.useEffect(() => {
    editors[index].store = deckStore;
  }, [deckStore, index]);

  return (
    <div style={{ display: "flex", height: 400 }}>
      <Presentation.ThumbnailList style={{ width: 120, overflow: "auto" }} />
      <Presentation.Viewport autoFit style={{ flex: 1, minWidth: 0 }}>
        <Presentation.Slide>
          <Presentation.Selection undoRedoShortcuts />
        </Presentation.Slide>
      </Presentation.Viewport>
    </div>
  );
}

function RootEditor({ index, file }: EditorProps) {
  return (
    <Presentation.Root
      file={file}
      readOnly={false}
      data-testid={`editor-${index}`}
      onLoad={() => {
        editors[index].loads += 1;
      }}
      onStatusChange={({ status }) => editors[index].events.push(status)}
      onEdit={({ operation }) => editors[index].events.push(operation.type)}
      onHistoryChange={({ isDirty }) =>
        editors[index].events.push(isDirty ? "dirty" : "clean")
      }
      onError={(error) => {
        window.__renderError = String(error);
      }}
    >
      <Deck index={index} />
    </Presentation.Root>
  );
}

function HookEditor({ index, file }: EditorProps) {
  const deckStore = useCreatePresentationStore();
  return (
    <Presentation.Provider store={deckStore}>
      <RootEditor index={index} file={store === "hook" ? undefined : file} />
    </Presentation.Provider>
  );
}

function render() {
  const Editor = store === "root" ? RootEditor : HookEditor;
  flushSync(() =>
    root.render(
      <Wrapper>
        {editors.map(({ hidden, file, unmounted }, index) =>
          unmounted ? null : (
            <React.Activity key={index} mode={hidden ? "hidden" : "visible"}>
              <Editor index={index} file={file} />
            </React.Activity>
          ),
        )}
      </Wrapper>,
    ),
  );
}

window.__activity = {
  editors,
  update(index, patch) {
    Object.assign(editors[index], patch);
    render();
  },
};
render();
