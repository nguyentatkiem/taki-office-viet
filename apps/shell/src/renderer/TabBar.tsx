import { useRef } from "react";
import { t } from "@taki/i18n";
import { Icon } from "@taki/ui";
import type { DocFormat } from "@taki/core";
import { NewMenu } from "./CommandBar";
import { FormatTag } from "./FileBadge";
import { isDirty, type Tab } from "./state";

export function TabBar({ tabs, active, onActivate, onClose, onReorder, onNew, toolTabs, onCloseTool }: {
  toolTabs: { id: string; title: string; icon: string }[];
  onCloseTool: (id: string) => void;
  tabs: Tab[];
  active: string;
  onActivate: (id: string) => void;
  onClose: (id: string) => void;
  onReorder: (from: number, to: number) => void;
  onNew: (f: DocFormat) => void;
}) {
  const dragIdx = useRef<number | null>(null);
  return (
    <header className="sh-tabbar">
      <div className="sh-brand">
        <span className="sh-logo" aria-hidden="true">T</span>
        <span className="sh-brand-name">TAKI Office Việt</span>
      </div>
      <div className="sh-tabs" role="tablist" aria-label="Tài liệu đang mở">
        <button type="button" role="tab" aria-selected={active === "home"} className={`sh-tab sh-tab-home ${active === "home" ? "is-active" : ""}`} onClick={() => onActivate("home")}>
          <Icon name="home" size={16} />
          <span>{t("home.title")}</span>
        </button>
        {tabs.map((tab, i) => {
          const dirty = isDirty(tab);
          return (
            <div
              key={tab.id}
              role="tab"
              tabIndex={0}
              aria-selected={active === tab.id}
              className={`sh-tab sh-kind-${tab.editor} ${active === tab.id ? "is-active" : ""}`}
              title={tab.ref.path ?? tab.ref.displayName}
              draggable
              onDragStart={(e) => {
                dragIdx.current = i;
                e.dataTransfer.effectAllowed = "move";
                e.dataTransfer.setData("text/x-taki-tab", tab.id);
              }}
              onDragOver={(e) => {
                if (dragIdx.current !== null) e.preventDefault();
              }}
              onDrop={(e) => {
                if (dragIdx.current === null) return;
                e.preventDefault();
                e.stopPropagation();
                onReorder(dragIdx.current, i);
                dragIdx.current = null;
              }}
              onClick={() => onActivate(tab.id)}
              onAuxClick={(e) => e.button === 1 && onClose(tab.id)}
              onKeyDown={(e) => {
                if (e.key === "Enter" || e.key === " ") onActivate(tab.id);
                if (e.altKey && e.key === "ArrowLeft" && i > 0) onReorder(i, i - 1);
                if (e.altKey && e.key === "ArrowRight" && i < tabs.length - 1) onReorder(i, i + 1);
              }}
            >
              <FormatTag format={tab.ref.format} />
              <span className="sh-tab-name">
                {tab.ref.displayName}
                {dirty && (
                  <span className="sh-dirty" aria-label={t("status.dirty")} title={t("status.dirty")}>
                    {" "}*
                  </span>
                )}
              </span>
              <button
                type="button"
                className="sh-tab-close"
                aria-label={`${t("actions.close")} ${tab.ref.displayName}`}
                onClick={(e) => {
                  e.stopPropagation();
                  onClose(tab.id);
                }}
              >
                <Icon name="close" size={13} />
              </button>
            </div>
          );
        })}
        {toolTabs.map((tt) => (
          <div
            key={tt.id}
            role="tab"
            tabIndex={0}
            aria-selected={active === tt.id}
            className={`sh-tab sh-tab-tool ${active === tt.id ? "is-active" : ""}`}
            onClick={() => onActivate(tt.id)}
            onAuxClick={(e) => e.button === 1 && onCloseTool(tt.id)}
            onKeyDown={(e) => (e.key === "Enter" || e.key === " ") && onActivate(tt.id)}
          >
            <span className="sh-tab-icon">
              <Icon name={tt.icon} size={15} />
            </span>
            <span className="sh-tab-name">{tt.title}</span>
            <button
              type="button"
              className="sh-tab-close"
              aria-label={`${t("actions.close")} ${tt.title}`}
              onClick={(e) => {
                e.stopPropagation();
                onCloseTool(tt.id);
              }}
            >
              <Icon name="close" size={13} />
            </button>
          </div>
        ))}
      </div>
      <NewMenu onNew={onNew} compact />
    </header>
  );
}
