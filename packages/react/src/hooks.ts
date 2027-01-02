import * as React from "react";

function useLazyRef<T>(fn: () => T): React.RefObject<T> {
  const [ref] = React.useState(() => ({ current: fn() }));
  return ref;
}

function useLatestRef<T>(value: T): React.RefObject<T> {
  const ref = React.useRef<T>(value);
  // Layout effects don't run for updates to a tree `<Activity>` hides.
  React.useInsertionEffect(() => {
    ref.current = value;
  });
  return ref as React.RefObject<T>;
}

// Without `<Activity>`, every effect cleanup outside Strict Mode is an unmount.
const hasActivity = "Activity" in React;

// `<Activity>` runs passive cleanups when it hides a tree, but insertion ones only when the
// tree unmounts, even while hidden.
function useTeardown(onUnmount?: () => void, onHide?: () => void): void {
  const onUnmountRef = useLatestRef(onUnmount);
  const onHideRef = useLatestRef(onHide);
  const isVisibleRef = React.useRef(false);
  const isUnmountedRef = React.useRef(false);

  React.useInsertionEffect(() => {
    isUnmountedRef.current = false;
    return () => {
      isUnmountedRef.current = true;
      if (isVisibleRef.current) return;
      // React forbids updates during insertion effects.
      queueMicrotask(() => {
        if (isUnmountedRef.current) onUnmountRef.current?.();
      });
    };
  }, [onUnmountRef]);

  React.useEffect(() => {
    isVisibleRef.current = true;
    return () => {
      isVisibleRef.current = false;
      const isUnmount = isUnmountedRef.current || !hasActivity;
      const callbackRef = isUnmount ? onUnmountRef : onHideRef;
      callbackRef.current?.();
    };
  }, [onUnmountRef, onHideRef]);
}

export { hasActivity, useLatestRef, useLazyRef, useTeardown };
