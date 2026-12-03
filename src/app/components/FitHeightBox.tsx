"use client";

import React, { useCallback, useEffect, useRef, useState } from "react";

// A scroll box whose height always ends `bottomGap` px above the bottom of the
// window, measured from where the box actually starts on screen. Use it for
// wide/long tables: the box stays fully visible, so its own vertical AND
// horizontal scrollbars are always on screen — no need to scroll the page
// down to reach the horizontal scrollbar.
export default function FitHeightBox({
  children,
  className = "",
  style,
  bottomGap = 16,
  minHeight = 240,
}: {
  children: React.ReactNode;
  className?: string;
  style?: React.CSSProperties;
  bottomGap?: number;
  minHeight?: number;
}) {
  const ref = useRef<HTMLDivElement | null>(null);
  const [maxHeight, setMaxHeight] = useState<number | undefined>(undefined);

  const measure = useCallback(() => {
    const el = ref.current;
    if (!el) return;
    const top = el.getBoundingClientRect().top;
    setMaxHeight(Math.max(minHeight, Math.floor(window.innerHeight - top - bottomGap)));
  }, [bottomGap, minHeight]);

  useEffect(() => {
    measure();
    let frame = 0;
    const onChange = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(measure);
    };
    window.addEventListener("resize", onChange);
    // capture: also catches scrolling of any parent scroll container
    window.addEventListener("scroll", onChange, true);
    return () => {
      cancelAnimationFrame(frame);
      window.removeEventListener("resize", onChange);
      window.removeEventListener("scroll", onChange, true);
    };
  }, [measure]);

  return (
    <div ref={ref} className={`overflow-auto ${className}`} style={{ ...style, maxHeight }}>
      {children}
    </div>
  );
}
