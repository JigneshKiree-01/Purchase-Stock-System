/**
 * Crafton Purchase System — Backup Chat Reminder Widget
 * Pops up on every app load and repeats automatically every 30 minutes.
 */
import * as Store from "./store.mjs";

const { useState, useEffect } = React;
const h = React.createElement;

const REMINDER_INTERVAL_MS = 30 * 60 * 1000; // 30 minutes
const REMINDER_MESSAGE =
  "Just a reminder to take the backup of the data when you can - Jignesh Kiree";

export function BackupReminderWidget() {
  // Visible immediately when the user loads the app
  const [visible, setVisible] = useState(true);

  useEffect(() => {
    const timer = setInterval(() => {
      setVisible(true);
    }, REMINDER_INTERVAL_MS);
    return () => clearInterval(timer);
  }, []);

  if (!visible) return null;

  const handleBackupNow = () => {
    const blob = new Blob([Store.exportFullBackupJson()], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Crafton_Backup_" + new Date().toISOString().slice(0, 10) + ".json";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    setVisible(false);
  };

  return h(
    "div",
    {
      role: "status",
      ariaLive: "polite",
      className:
        "no-print fixed bottom-5 right-5 z-50 w-80 max-w-[calc(100vw-2.5rem)] overflow-hidden rounded-2xl border-2 border-orange-600 bg-white shadow-2xl",
    },
    // Chat Header
    h(
      "div",
      { className: "flex items-center justify-between bg-black px-4 py-2.5 text-white" },
      h(
        "div",
        { className: "flex items-center gap-2" },
        h("span", { className: "h-2.5 w-2.5 rounded-full bg-orange-500 animate-pulse" }),
        h("span", { className: "text-xs font-bold tracking-wide" }, "Crafton Assistant")
      ),
      h(
        "button",
        {
          onClick: () => setVisible(false),
          title: "Dismiss",
          className: "rounded px-1.5 py-0.5 text-xs font-bold text-neutral-300 hover:bg-neutral-800 hover:text-white",
        },
        "✕"
      )
    ),
    // Chat Bubble Body
    h(
      "div",
      { className: "p-4" },
      h(
        "div",
        { className: "rounded-xl rounded-tl-none border border-orange-200 bg-orange-50 p-3 text-xs font-bold leading-relaxed text-black" },
        REMINDER_MESSAGE
      ),
      h(
        "div",
        { className: "mt-3 flex items-center justify-end gap-2" },
        h(
          "button",
          {
            onClick: () => setVisible(false),
            className: "rounded-lg border border-neutral-300 bg-white px-3 py-1.5 text-[11px] font-bold text-black hover:bg-neutral-100",
          },
          "Later"
        ),
        h(
          "button",
          {
            onClick: handleBackupNow,
            className: "rounded-lg bg-orange-600 px-3.5 py-1.5 text-[11px] font-bold text-white shadow-sm hover:bg-orange-500",
          },
          "Download Backup"
        )
      )
    )
  );
}
