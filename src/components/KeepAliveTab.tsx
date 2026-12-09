import React, { useRef } from "react";

interface KeepAliveTabProps {
  active: boolean;
  enabled?: boolean;
  children: React.ReactNode;
}

const FrozenPane = React.memo(
  ({ children }: { active: boolean; children: React.ReactNode }) => <>{children}</>,
  (_prev, next) => !next.active
);

/**
 * Lazily mounts children on first visit, keeps DOM & local state alive when
 * hidden (making repeat tab switches instant), and skips re-rendering while
 * hidden so DATA tab edits/filter changes do not lag background tabs.
 * When re-activated, latest props flow through automatically so any DATA
 * changes immediately recalculate and redraw the active tab.
 */
export default function KeepAliveTab({
  active,
  enabled = true,
  children,
}: KeepAliveTabProps) {
  const hasMountedRef = useRef(false);

  if (!enabled) {
    hasMountedRef.current = false;
    return null;
  }

  if (active) {
    hasMountedRef.current = true;
  }

  if (!hasMountedRef.current) {
    return null;
  }

  return (
    <div
      className={active ? "flex-1 flex flex-col min-h-0 h-full" : "hidden"}
      aria-hidden={!active}
    >
      <FrozenPane active={active}>{children}</FrozenPane>
    </div>
  );
}
