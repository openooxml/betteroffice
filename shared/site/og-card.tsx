import { logoUri } from "./og-logo";

export function ogCard(title: string, label: string, byline: string, picture?: string) {
  const size = title.length > 70 ? 56 : title.length > 40 || picture ? 68 : 80;
  return (
    <div
      style={{
        width: "100%",
        height: "100%",
        display: "flex",
        flexDirection: "column",
        justifyContent: "space-between",
        padding: "72px 96px",
        backgroundColor: "#ffffff",
        color: "#141414",
        fontFamily: "sans-serif",
        position: "relative",
        overflow: "hidden",
      }}
    >
      <img
        src={logoUri}
        width={567}
        height={567}
        style={{ position: "absolute", right: -170, top: -80, opacity: 0.045, transform: "rotate(-6deg)" }}
      />
      {picture && (
        <img
          src={picture}
          width={800}
          height={450}
          style={{ position: "absolute", left: 560, top: 300, border: "1px solid #d9d9d9" }}
        />
      )}
      <div style={{ display: "flex", alignItems: "center", gap: 20, fontSize: 28, color: "#5c5c5c" }}>
        <img src={logoUri} width={48} height={48} />
        {label}
      </div>
      <div style={{ display: "flex", fontSize: size, fontWeight: 700, letterSpacing: -2, lineHeight: 1.08, maxWidth: 980, ...(picture && { position: "absolute", left: 96, top: 142 }) }}>
        {title}
      </div>
      <div style={{ display: "flex", fontSize: 28, color: "#5c5c5c" }}>
        {byline}
      </div>
    </div>
  );
}
