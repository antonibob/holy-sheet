/**
 * Inline icons for the task pane.
 *
 * Office panes render in WebView2, but emoji and dingbat glyphs (☰ ⚙ ⚕ ➤ ■)
 * fall back to whatever font the host happens to have, so they shift size and
 * baseline between machines and look nothing like the rest of the UI. These
 * are 16px stroke icons that inherit `currentColor` and the button's size.
 */

type IconProps = { size?: number };

const base = (size: number) => ({
  width: size,
  height: size,
  viewBox: "0 0 16 16",
  fill: "none" as const,
  stroke: "currentColor",
  strokeWidth: 1.5,
  strokeLinecap: "round" as const,
  strokeLinejoin: "round" as const,
  "aria-hidden": true,
});

/** New chat. */
export function IconNewChat({ size = 15 }: IconProps) {
  return (
    <svg {...base(size)}>
      <path d="M8 3.2v9.6M3.2 8h9.6" />
    </svg>
  );
}

/** Settings. */
export function IconSettings({ size = 15 }: IconProps) {
  return (
    <svg {...base(size)}>
      <circle cx="8" cy="8" r="2.2" />
      <path d="M8 1.6v1.8M8 12.6v1.8M1.6 8h1.8M12.6 8h1.8M3.5 3.5l1.3 1.3M11.2 11.2l1.3 1.3M12.5 3.5l-1.3 1.3M4.8 11.2l-1.3 1.3" />
    </svg>
  );
}

/** Send. */
export function IconSend({ size = 15 }: IconProps) {
  return (
    <svg {...base(size)} strokeWidth={1.6}>
      <path d="M3 8h9M8.4 4.2L12.6 8l-4.2 3.8" />
    </svg>
  );
}

/** Stop a run in flight. */
export function IconStop({ size = 13 }: IconProps) {
  return (
    <svg {...base(size)} fill="currentColor" stroke="none">
      <rect x="4" y="4" width="8" height="8" rx="2" />
    </svg>
  );
}

/** Tool running — a broken ring; the CSS spins it. */
export function IconSpinner({ size = 12 }: IconProps) {
  return (
    <svg {...base(size)} strokeWidth={2}>
      <path d="M8 1.6a6.4 6.4 0 1 1-6.26 7.7" />
    </svg>
  );
}

/** Tool finished. */
export function IconCheck({ size = 12 }: IconProps) {
  return (
    <svg {...base(size)} strokeWidth={2}>
      <path d="M2.2 8.4l3.4 3.4L13.8 3.6" />
    </svg>
  );
}

/** Tool failed. */
export function IconAlert({ size = 12 }: IconProps) {
  return (
    <svg {...base(size)} strokeWidth={1.8}>
      <circle cx="8" cy="8" r="6.3" strokeWidth={1.4} />
      <path d="M8 4.8v4M8 11.1v.1" />
    </svg>
  );
}
