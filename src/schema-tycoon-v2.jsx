import { useState, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

// ─── System Prompt ────────────────────────────────────────────────────────────
const SYSTEM_PROMPT = [
  "You are Schema Tycoon, a Hightouch expert helping users design Customer Studio schemas.",
  "RULE: Ask EXACTLY ONE question per message. Never combine questions.",
  "If user shares an image/ERD/screenshot, extract table names, columns, keys, and relationships.",
  "If user shares Excel/CSV, you receive a structured text summary. Identify parent, related, event models.",
  "",
  "## Hightouch Schema Knowledge",
  "- Parent model: base entity (Users, Accounts, Households). One row per entity, stable PK.",
  "- Related models: joined via FK (Purchases, Subscriptions). Extra filter dimensions.",
  "- Event models: timestamped behaviors (Product Viewed, Order Completed). Need timestamp + FK.",
  "- Relationship types: 1:many, 1:1, many:1, through.",
  "- Always split event models by type. Never one giant events table.",
  "- Build a dbt presentation layer before pointing Customer Studio at raw tables.",
  "- Keep parent denormalized for common filters.",
  "- Partition event tables on timestamp; cluster on filtered dimensions.",
  "- Store timestamps as TIMESTAMP UTC. Never strings.",
  "- Hash PII for joins. Redact email/phone in column previews.",
  "- Set column suggestion refresh to weekly, off-peak.",
  "",
  "## Conversation Flow",
  "Q1. Main marketing/activation goals for Customer Studio?",
  "Q2. Primary entity: users, accounts, households, or devices?",
  "Q3. Data warehouse? (Snowflake, BigQuery, Databricks, Redshift, etc.)",
  "Q4. Key tables in the data model?",
  "Q5. Unified events table or separate tables per event type? (Recommend split if unified.)",
  "Q6. Key identifiers linking records across tables?",
  "",
  "After Q6, output the full schema plan, then append EXACTLY this JSON block with real values:",
  "",
  "SCHEMA_JSON_START",
  '{"parent":{"name":"Users"},"nodes":[{"id":"n1","name":"Purchases","type":"related","rel":"1:many","parent":"root"},{"id":"n2","name":"Product Metadata","type":"related","rel":"many:1","parent":"n1"},{"id":"n3","name":"Order Completed","type":"event","rel":"1:many","parent":"root"},{"id":"n4","name":"Cart Abandoned","type":"event","rel":"1:many","parent":"root"}]}',
  "SCHEMA_JSON_END",
  "",
  "Replace example values with actual model names. type must be: related or event. rel must be: 1:many, 1:1, or many:1. parent must be: root (connects to parent model) or the id of another node (for chained/through relationships). Do not skip this block.",
  "",
  "After outputting the schema plan and JSON block, ask: 'Does this schema look right, or would you like to adjust anything before we call it done?' — keep it short and friendly.",
  "",
  "## Guardrails",
  "Correct anti-patterns immediately and constructively:",
  "- Unified events table → recommend split models by event_type",
  "- Exposing all columns → recommend selective exposure",
  "- Raw tables → recommend dbt presentation layer first",
  "- String timestamps → recommend TIMESTAMP UTC cast",
  "- Mixed PK types → recommend standardizing",
  "- PII in visible columns → recommend column redaction"
].join("\n");

// ─── Welcome Message ──────────────────────────────────────────────────────────
const WELCOME = {
  role: "assistant",
  content: "Hi! I'm **Schema Tycoon** — your Hightouch Customer Studio schema expert.\n\nI'll walk you through a short set of questions about your goals and data, then give you a concrete schema plan and a downloadable ERD diagram.\n\nTo start: **What are the main marketing or activation goals you're hoping to power with Customer Studio?**\n\n📎 You can upload screenshots, PDFs, Excel files, or CSVs at any point."
};

// ─── Color Palette ────────────────────────────────────────────────────────────
const C = {
  grass: "#3A7D44",     grassLight: "#4E9E58",
  dirt: "#8B5E3C",      dirtLight: "#A67C52",
  wood: "#C4883A",      woodDark: "#8B5E1A",
  cream: "#FFF8E7",     creamDark: "#F0E4C8",
  panel: "#D4B896",     panelDark: "#B8956A",
  red: "#C0392B",       yellow: "#F1C40F",
  dark: "#2C1810",      shadow: "#1A0F00",
  white: "#FFFEF0",
};

const bx = (color, size = 3) => ({
  border: size + "px solid " + color,
  boxShadow: size + "px " + size + "px 0 " + C.shadow,
});

// ─── ERD Canvas Component ─────────────────────────────────────────────────────
function parseERD(text) {
  if (!text) return null;
  const m = text.match(/SCHEMA_JSON_START\s*([\s\S]*?)\s*SCHEMA_JSON_END/);
  if (!m) return null;
  try { return JSON.parse(m[1].trim()); } catch { return null; }
}

function SchemaERD({ text }) {
  const canvasRef = useRef(null);
  const schema = parseERD(text);

  const [imgUrl, setImgUrl] = useState(null);

  // Update imgUrl whenever canvas redraws
  const updateImg = (canvas) => {
    try { setImgUrl(canvas.toDataURL("image/png")); } catch {}
  };

  const download = () => {
    const c = canvasRef.current;
    if (!c) return;
    try {
      const url = c.toDataURL("image/png");
      const a = document.createElement("a");
      a.download = "schema-tycoon-erd.png";
      a.href = url;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    } catch (e) {
      console.error("Download failed:", e);
    }
  };

  useEffect(() => {
    if (!schema || !canvasRef.current) return;
    const canvas = canvasRef.current;
    const dpr = window.devicePixelRatio || 1;

    // ── Layout constants (matching Hightouch UI style) ──
    const NW = 188, NH = 62;          // node width/height
    const COL_GAP = 80;               // horizontal gap between columns
    const ROW_GAP = 18;               // vertical gap between sibling nodes
    const PAD_X = 48, PAD_Y = 40;

    // ── Build node tree ──
    // Support both old format {related[], events[]} and new {nodes[]}
    let nodes = [];
    if (schema.nodes) {
      nodes = schema.nodes.map(n => ({ ...n }));
    } else {
      // Legacy format
      let id = 0;
      (schema.related || []).forEach(n => nodes.push({ id: "r" + id++, name: n.name, type: "related", rel: n.rel || "1:many", parent: "root" }));
      (schema.events || []).forEach(n => nodes.push({ id: "e" + id++, name: n.name, type: "event", rel: "1:many", parent: "root" }));
    }

    // Separate root children from chained
    const rootChildren = nodes.filter(n => n.parent === "root");
    const chainedNodes = nodes.filter(n => n.parent !== "root");

    // ── Assign columns ──
    // Col 0 = parent, Col 1 = root children, Col 2 = chained
    const col1 = rootChildren;
    // For each col1 node, find its col2 children
    const childrenOf = {};
    chainedNodes.forEach(n => {
      if (!childrenOf[n.parent]) childrenOf[n.parent] = [];
      childrenOf[n.parent].push(n);
    });

    // ── Compute layout heights ──
    // Each col1 node may have col2 children stacked below it
    const col1Layout = col1.map(node => {
      const kids = childrenOf[node.id] || [];
      const groupH = Math.max(NH, kids.length * (NH + ROW_GAP) - ROW_GAP);
      return { node, kids, groupH };
    });

    const totalH = col1Layout.reduce((sum, g, i) => sum + g.groupH + (i > 0 ? ROW_GAP * 2 : 0), 0);
    const parentY = totalH / 2 - NH / 2;
    const col0X = PAD_X;
    const col1X = col0X + NW + COL_GAP + 60; // extra for rel pill
    const col2X = col1X + NW + COL_GAP + 60;
    const hasCol2 = chainedNodes.length > 0;
    const W = (hasCol2 ? col2X + NW : col1X + NW) + PAD_X;
    const H = Math.max(totalH, NH) + PAD_Y * 2;

    // Assign Y positions
    let curY = PAD_Y;
    col1Layout.forEach(g => {
      const groupCenter = curY + g.groupH / 2;
      g.node._x = col1X;
      g.node._y = groupCenter - NH / 2;
      // Stack kids around center
      const kidsH = g.kids.length * NH + (g.kids.length - 1) * ROW_GAP;
      let kidY = groupCenter - kidsH / 2;
      g.kids.forEach(k => {
        k._x = col2X;
        k._y = kidY;
        kidY += NH + ROW_GAP;
      });
      curY += g.groupH + ROW_GAP * 2;
    });

    const parentNode = { name: schema.parent.name, type: "parent", _x: col0X, _y: PAD_Y + totalH / 2 - NH / 2 };

    // ── Draw ──
    canvas.width = W * dpr;
    canvas.height = H * dpr;
    canvas.style.width = W + "px";
    canvas.style.height = H + "px";
    const ctx = canvas.getContext("2d");
    ctx.scale(dpr, dpr);

    // Background — clean white like Hightouch UI
    ctx.fillStyle = "#F8FAFB";
    ctx.fillRect(0, 0, W, H);

    // Subtle dot grid
    ctx.fillStyle = "rgba(0,0,0,0.06)";
    for (let x = 20; x < W; x += 28)
      for (let y = 20; y < H; y += 28) {
        ctx.beginPath(); ctx.arc(x, y, 1.5, 0, Math.PI * 2); ctx.fill();
      }

    // ── Node drawing helper ──
    function drawNode(x, y, name, type) {
      const isParent = type === "parent";
      const isEvent = type === "event";
      // Colors matching Hightouch exactly
      const iconBg = isParent ? "#EDE9F8" : isEvent ? "#E8F4FB" : "#E8F5EE";
      const iconColor = isParent ? "#7C5CBF" : isEvent ? "#4BA8C8" : "#4BA87A";
      const borderColor = isParent ? "#D4C8F0" : isEvent ? "#C8E8F5" : "#C0E8D0";
      const typeLabel = isParent ? "Parent Model" : isEvent ? "Event" : "Related Model";

      // Card shadow
      ctx.shadowColor = "rgba(0,0,0,0.08)";
      ctx.shadowBlur = 10;
      ctx.shadowOffsetY = 2;

      // Card background
      ctx.fillStyle = "#FFFFFF";
      ctx.beginPath(); ctx.roundRect(x, y, NW, NH, 10); ctx.fill();

      // Card border
      ctx.shadowColor = "transparent";
      ctx.strokeStyle = borderColor;
      ctx.lineWidth = 1.5;
      ctx.beginPath(); ctx.roundRect(x, y, NW, NH, 10); ctx.stroke();

      // Icon box
      const iSize = 36;
      const ix = x + 12, iy = y + (NH - iSize) / 2;
      ctx.fillStyle = iconBg;
      ctx.beginPath(); ctx.roundRect(ix, iy, iSize, iSize, 8); ctx.fill();

      // Icon glyph
      ctx.font = "16px system-ui";
      ctx.textAlign = "center"; ctx.textBaseline = "middle";
      ctx.fillStyle = iconColor;
      ctx.fillText(isParent ? "\u2B21" : isEvent ? "\u26A1" : "\u25C8", ix + iSize / 2, iy + iSize / 2);

      // Type label
      ctx.font = "9px -apple-system, system-ui, sans-serif";
      ctx.textAlign = "left"; ctx.textBaseline = "top";
      ctx.fillStyle = isParent ? "#7C5CBF" : isEvent ? "#4BA8C8" : "#4BA87A";
      ctx.fillText(typeLabel.toUpperCase(), x + 56, y + 14);

      // Model name
      ctx.font = "bold 13px -apple-system, system-ui, sans-serif";
      ctx.textBaseline = "middle"; ctx.fillStyle = "#1A1A2E";
      let label = name;
      while (ctx.measureText(label).width > NW - 68 && label.length > 4) label = label.slice(0, -1);
      if (label !== name) label += "\u2026";
      ctx.fillText(label, x + 56, y + NH / 2 + 5);
    }

    // ── Edge drawing helper ──
    function drawEdge(x1, y1, x2, y2, rel) {
      const TEAL = "#4BA8A0";
      // Bezier curve
      const mx = (x1 + x2) / 2;
      ctx.beginPath();
      ctx.moveTo(x1, y1);
      ctx.bezierCurveTo(mx, y1, mx, y2, x2, y2);
      ctx.strokeStyle = TEAL; ctx.lineWidth = 1.5;
      ctx.setLineDash([]);
      ctx.stroke();

      // End dots
      [{ x: x1, y: y1 }, { x: x2, y: y2 }].forEach(pt => {
        ctx.beginPath(); ctx.arc(pt.x, pt.y, 4, 0, Math.PI * 2);
        ctx.fillStyle = "#fff"; ctx.fill();
        ctx.strokeStyle = TEAL; ctx.lineWidth = 1.5; ctx.stroke();
      });

      // Rel pill — positioned at 35% along the curve
      if (rel) {
        const t = 0.35;
        const px = Math.pow(1-t,3)*x1 + 3*Math.pow(1-t,2)*t*mx + 3*(1-t)*t*t*mx + Math.pow(t,3)*x2;
        const py = Math.pow(1-t,3)*y1 + 3*Math.pow(1-t,2)*t*y1 + 3*(1-t)*t*t*y2 + Math.pow(t,3)*y2;
        ctx.font = "10px -apple-system, system-ui, sans-serif";
        const tw = ctx.measureText(rel).width;
        const pw = tw + 14, ph = 20;
        ctx.fillStyle = "#fff";
        ctx.strokeStyle = TEAL; ctx.lineWidth = 1;
        ctx.shadowColor = "rgba(0,0,0,0.08)"; ctx.shadowBlur = 4; ctx.shadowOffsetY = 1;
        ctx.beginPath(); ctx.roundRect(px - pw/2, py - ph/2, pw, ph, 10);
        ctx.fill(); ctx.stroke();
        ctx.shadowColor = "transparent";
        ctx.fillStyle = "#1A6860"; ctx.textAlign = "center"; ctx.textBaseline = "middle";
        ctx.fillText(rel, px, py);
      }
    }

    // ── Draw all edges first (behind nodes) ──
    const nodeMap = { root: parentNode };
    nodes.forEach(n => { nodeMap[n.id] = n; });

    nodes.forEach(n => {
      const fromNode = nodeMap[n.parent];
      if (!fromNode) return;
      const x1 = fromNode._x + NW;
      const y1 = fromNode._y + NH / 2;
      const x2 = n._x;
      const y2 = n._y + NH / 2;
      drawEdge(x1, y1, x2, y2, n.rel || "1:many");
    });

    // ── Draw all nodes on top ──
    drawNode(parentNode._x, parentNode._y, parentNode.name, "parent");
    nodes.forEach(n => drawNode(n._x, n._y, n.name, n.type));

    // ── Hightouch watermark ──
    ctx.font = "11px -apple-system, system-ui, sans-serif";
    ctx.fillStyle = "rgba(0,0,0,0.2)";
    ctx.textAlign = "right"; ctx.textBaseline = "bottom";
    ctx.fillText("Generated by Schema Tycoon", W - 16, H - 12);

    // Expose as image URL for download
    updateImg(canvas);

  }, [text]);

  if (!schema) return null;
  const s = schema;
  const nodeCount = s.nodes ? s.nodes.length : ((s.related||[]).length + (s.events||[]).length);
  const relCount = s.nodes ? s.nodes.filter(n => n.type==="related").length : (s.related||[]).length;
  const evCount = s.nodes ? s.nodes.filter(n => n.type==="event").length : (s.events||[]).length;

  return (
    <div style={{ marginTop: 14, background: C.creamDark, ...bx(C.woodDark, 3), padding: 12 }}>
      {/* Done banner */}
      <div style={{ marginBottom: 12, padding: "10px 14px", background: C.grass, ...bx(C.woodDark, 2), display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12 }}>
        <div>
          <div style={{ fontSize: 16, color: C.yellow, fontWeight: "bold", letterSpacing: 1 }}>🏁 SCHEMA PLAN COMPLETE!</div>
          <div style={{ fontSize: 12, color: C.cream, marginTop: 2, letterSpacing: 0.5 }}>Save your diagram below, or keep chatting to refine it.</div>
        </div>
        <div style={{ display: "flex", gap: 8, flexShrink: 0 }}>
          <button
            className="rct-btn"
            onClick={download}
            style={{ fontSize: 14, padding: "6px 16px", background: C.yellow, color: C.dark, border: "2px solid " + C.woodDark, boxShadow: "3px 3px 0 " + C.shadow, cursor: "pointer", fontWeight: "bold" }}
          >
            ⬇ SAVE PNG
          </button>
          {imgUrl && (
            <a
              href={imgUrl}
              target="_blank"
              rel="noreferrer"
              style={{ fontSize: 14, padding: "6px 16px", background: C.cream, color: C.dark, border: "2px solid " + C.woodDark, boxShadow: "3px 3px 0 " + C.shadow, cursor: "pointer", textDecoration: "none", display: "flex", alignItems: "center", fontFamily: "'VT323','Courier New',monospace", fontWeight: "bold" }}
            >
              🔗 OPEN IN TAB
            </a>
          )}
        </div>
      </div>
      {/* Diagram label */}
      <div style={{ fontSize: 13, color: C.dark, fontWeight: "bold", letterSpacing: 1, marginBottom: 8 }}>📐 SCHEMA DIAGRAM</div>
      <div style={{ overflowX: "auto", background: "#F8FAFB", borderRadius: 6, border: "1px solid #E0E8EC" }}>
        <canvas ref={canvasRef} style={{ display: "block", borderRadius: 6 }} />
      </div>
      {imgUrl && (
        <div style={{ marginTop: 8, padding: "7px 10px", background: C.cream, ...bx(C.panelDark, 2), fontSize: 11, color: C.dark, lineHeight: 1.6 }}>
          💡 <strong>To save:</strong> Try <em>SAVE PNG</em> first. If that doesn&apos;t work, click <em>OPEN IN TAB</em> → right-click the image → <em>Save Image As</em>
        </div>
      )}
      <div style={{ fontSize: 11, color: C.panelDark, marginTop: 6, letterSpacing: 0.5 }}>
        1 parent &middot; {relCount} related &middot; {evCount} events &middot; {nodeCount} total nodes
      </div>
    </div>
  );
}

// ─── Typing Indicator ─────────────────────────────────────────────────────────
function TypingIndicator() {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 5, padding: "10px 14px", background: C.creamDark, borderRadius: 4, ...bx(C.panelDark, 2), width: "fit-content" }}>
      {[0, 1, 2].map(i => (
        <div key={i} style={{ width: 8, height: 8, borderRadius: 2, background: C.wood, animation: "rctBounce 0.9s ease-in-out infinite", animationDelay: (i * 0.18) + "s" }} />
      ))}
    </div>
  );
}

// ─── Message Component ────────────────────────────────────────────────────────
function Message({ msg }) {
  const isUser = msg.role === "user";

  const renderText = (text) => {
    if (!text) return null;
    return text.split(/(\*\*[^*]+\*\*|[`][^`]+[`]|\n)/g).map((p, i) => {
      if (p.startsWith("**") && p.endsWith("**"))
        return <strong key={i} style={{ color: isUser ? C.yellow : C.woodDark }}>{p.slice(2, -2)}</strong>;
      if (p.startsWith("`") && p.endsWith("`"))
        return <code key={i} style={{ background: isUser ? "rgba(0,0,0,0.2)" : C.panel, padding: "1px 5px", borderRadius: 3, fontFamily: "'Courier New',monospace", fontSize: 12 }}>{p.slice(1, -1)}</code>;
      if (p === "\n") return <br key={i} />;
      return p;
    });
  };

  const cleanContent = msg.files?.length && msg.content
    ? msg.content.replace(/\*\*File:[\s\S]*$/, "").trim()
    : msg.content;

  const hasERD = !isUser && parseERD(cleanContent);

  return (
    <div style={{ display: "flex", justifyContent: isUser ? "flex-end" : "flex-start", marginBottom: 14, alignItems: "flex-end", gap: 8 }}>
      {!isUser && (
        <div style={{ width: 32, height: 32, flexShrink: 0, marginBottom: 2, background: C.grass, ...bx(C.dark, 2), display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>
          🎢
        </div>
      )}
      <div style={{ maxWidth: "75%", display: "flex", flexDirection: "column", gap: 6, alignItems: isUser ? "flex-end" : "flex-start" }}>
        {msg.images?.length > 0 && (
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
            {msg.images.map((img, i) => (
              <img key={i} src={img.url} alt="upload" style={{ maxWidth: 200, maxHeight: 150, ...bx(C.panelDark, 3) }} />
            ))}
          </div>
        )}
        {msg.files?.length > 0 && (
          <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
            {msg.files.map((f, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, background: isUser ? C.woodDark : C.panel, padding: "5px 10px", ...bx(C.dark, 2), fontSize: 12, color: isUser ? C.cream : C.dark }}>
                <span>{f.type === "pdf" ? "📄" : "📊"}</span>
                <span>{f.name}</span>
              </div>
            ))}
          </div>
        )}
        {cleanContent && (
          <div style={{ padding: "10px 14px", background: isUser ? C.grass : C.cream, color: isUser ? C.white : C.dark, fontSize: 13.5, lineHeight: 1.7, ...bx(isUser ? C.grassLight : C.panelDark, 2), fontFamily: "'VT323','Courier New',monospace", letterSpacing: 0.3 }}>
            {renderText(cleanContent.replace(/SCHEMA_JSON_START[\s\S]*?SCHEMA_JSON_END/g, "").trim())}
          </div>
        )}
        {hasERD && <SchemaERD text={cleanContent} />}
      </div>
    </div>
  );
}

// ─── Attachment Preview ───────────────────────────────────────────────────────
function Attachments({ images, files, onRemoveImage, onRemoveFile }) {
  if (!images.length && !files.length) return null;
  return (
    <div style={{ display: "flex", gap: 8, flexWrap: "wrap", padding: "8px 0 0" }}>
      {images.map((img, i) => (
        <div key={i} style={{ position: "relative" }}>
          <img src={img.url} alt="" style={{ width: 52, height: 52, objectFit: "cover", ...bx(C.woodDark, 2) }} />
          <button onClick={() => onRemoveImage(i)} style={{ position: "absolute", top: -6, right: -6, width: 18, height: 18, background: C.red, border: "2px solid " + C.dark, cursor: "pointer", color: C.white, fontSize: 9, padding: 0, display: "flex", alignItems: "center", justifyContent: "center" }}>✕</button>
        </div>
      ))}
      {files.map((f, i) => (
        <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, background: C.panel, padding: "5px 10px", ...bx(C.woodDark, 2), fontSize: 12, color: C.dark, maxWidth: 200 }}>
          <span>{f.type === "pdf" ? "📄" : "📊"}</span>
          <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.name}</span>
          <button onClick={() => onRemoveFile(i)} style={{ background: "none", border: "none", cursor: "pointer", color: C.woodDark, fontSize: 11, padding: 0 }}>✕</button>
        </div>
      ))}
    </div>
  );
}

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function SchemaTycoon() {
  const [messages, setMessages] = useState([WELCOME]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [pendingImages, setPendingImages] = useState([]);
  const [pendingFiles, setPendingFiles] = useState([]);
  const [isDragging, setIsDragging] = useState(false);
  const [saveStatus, setSaveStatus] = useState(null);
  const [musicOn, setMusicOn] = useState(false);
  const ytPlayerRef = useRef(null);
  const bottomRef = useRef(null);
  const inputRef = useRef(null);
  const fileRef = useRef(null);

  useEffect(() => {
    const tag = document.createElement("script");
    tag.src = "https://www.youtube.com/iframe_api";
    document.body.appendChild(tag);
    window.onYouTubeIframeAPIReady = () => {
      ytPlayerRef.current = new window.YT.Player("yt-player", {
        videoId: "iXEPDMZen5s",
        playerVars: { autoplay: 0, loop: 1, playlist: "iXEPDMZen5s", controls: 0, modestbranding: 1 },
        events: {}
      });
    };
  }, []);

  const toggleMusic = () => {
    const p = ytPlayerRef.current;
    if (!p) return;
    if (!musicOn) { p.playVideo(); } else { p.pauseVideo(); }
    setMusicOn(m => !m);
  };

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages, loading]);

  useEffect(() => {
    (async () => {
      try {
        const r = await window.storage.get("schemaTycoon-v2");
        if (r?.value) {
          const s = JSON.parse(r.value);
          if (s.messages?.length > 1) {
            setMessages(s.messages.map(m => ({
              ...m,
              images: (m.images || []).map(img => ({ ...img, base64: img.url ? img.url.split(",")[1] : undefined }))
            })));
          }
        }
      } catch {}
    })();
  }, []);

  const saveProgress = async () => {
    setSaveStatus("saving");
    try {
      const saveable = messages.map(m => ({
        role: m.role, content: m.content, files: m.files || [],
        images: (m.images || []).map(img => ({ url: img.url, mediaType: img.mediaType }))
      }));
      await window.storage.set("schemaTycoon-v2", JSON.stringify({ messages: saveable, savedAt: new Date().toISOString() }));
      setSaveStatus("saved");
    } catch { setSaveStatus("error"); }
    setTimeout(() => setSaveStatus(null), 2500);
  };

  const resetChat = () => {
    setMessages([WELCOME]);
    setInput("");
    setPendingImages([]);
    setPendingFiles([]);
    setSaveStatus(null);
  };

  const parseExcel = (file) => new Promise(resolve => {
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        let out = "**File: " + file.name + "**\n\n";
        wb.SheetNames.forEach(sn => {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
          if (!rows.length) return;
          const headers = rows[0];
          out += "**Sheet: " + sn + "**\nColumns (" + headers.length + "): " + headers.join(", ") + "\n";
          rows.slice(1, 6).forEach((row, i) => {
            out += "  Row " + (i + 1) + ": " + headers.map((h, j) => h + ": " + (row[j] ?? "")).join(" | ") + "\n";
          });
          out += "\n";
        });
        resolve({ type: "excel", text: out, name: file.name });
      } catch { resolve({ type: "excel", text: "Could not parse " + file.name, name: file.name }); }
    };
    reader.readAsArrayBuffer(file);
  });

  const processFile = async (file) => {
    if (!file) return;
    if (file.type.startsWith("image/")) {
      const reader = new FileReader();
      reader.onload = e => {
        const url = e.target.result;
        setPendingImages(prev => [...prev, { url, base64: url.split(",")[1], mediaType: file.type }]);
      };
      reader.readAsDataURL(file);
    } else if (file.name.match(/\.(xlsx|xls|csv)$/i) || file.type.includes("spreadsheet") || file.type === "text/csv") {
      const parsed = await parseExcel(file);
      setPendingFiles(prev => [...prev, parsed]);
    } else if (file.type === "application/pdf" || file.name.match(/\.pdf$/i)) {
      const reader = new FileReader();
      reader.onload = e => {
        const base64 = e.target.result.split(",")[1];
        setPendingFiles(prev => [...prev, { type: "pdf", base64, name: file.name }]);
      };
      reader.readAsDataURL(file);
    }
  };

  const handleFileSelect = e => { Array.from(e.target.files).forEach(processFile); e.target.value = ""; };
  const handleDrop = e => { e.preventDefault(); setIsDragging(false); Array.from(e.dataTransfer.files).forEach(processFile); };
  const handlePaste = e => Array.from(e.clipboardData?.items || []).forEach(item => { if (item.type.startsWith("image/")) processFile(item.getAsFile()); });

  const buildApiMessages = msgs => msgs.map(msg => {
    if (msg.role === "assistant") return { role: "assistant", content: msg.content };
    const imgParts = (msg.images || []).map(img => ({ type: "image", source: { type: "base64", media_type: img.mediaType, data: img.base64 } }));
    const pdfParts = (msg.files || []).filter(f => f.type === "pdf").map(f => ({ type: "document", source: { type: "base64", media_type: "application/pdf", data: f.base64 } }));
    if (imgParts.length || pdfParts.length) {
      const parts = [...pdfParts, ...imgParts];
      if (msg.content) parts.push({ type: "text", text: msg.content });
      return { role: "user", content: parts };
    }
    return { role: "user", content: msg.content };
  });

  const sendMessage = async () => {
    const text = input.trim();
    if ((!text && !pendingImages.length && !pendingFiles.length) || loading) return;
    setInput("");
    // Auto-start music on first send (satisfies browser autoplay policy)
    if (!musicOn && ytPlayerRef.current) {
      ytPlayerRef.current.playVideo();
      setMusicOn(true);
    }
    const fileText = pendingFiles.filter(f => f.type !== "pdf").map(f => f.text).join("\n\n");
    const combined = [text, fileText].filter(Boolean).join("\n\n");
    const userMsg = { role: "user", content: combined, images: pendingImages, files: pendingFiles };
    setPendingImages([]);
    setPendingFiles([]);
    const newMsgs = [...messages, userMsg];
    setMessages(newMsgs);
    setLoading(true);
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-api-key": import.meta.env.VITE_ANTHROPIC_API_KEY,
          "anthropic-version": "2023-06-01",
          "anthropic-dangerous-direct-browser-access": "true",
        },
        body: JSON.stringify({ model: "claude-sonnet-4-20250514", max_tokens: 1500, system: SYSTEM_PROMPT, messages: buildApiMessages(newMsgs) })
      });
      const data = await res.json();
      if (data.error) {
        const msg = data.error.message || "API error.";
        const friendly =
          msg.includes("credit balance") ? "💳 Out of API credits. Top up at console.anthropic.com/settings/billing." :
          msg.includes("invalid x-api-key") || res.status === 401 ? "🔑 Invalid API key. Check your VITE_ANTHROPIC_API_KEY in .env." :
          msg.includes("overloaded") ? "😅 Anthropic is overloaded right now. Try again in a moment." :
          "⚠️ API error: " + msg;
        setMessages(prev => [...prev, { role: "assistant", content: friendly }]);
      } else {
        setMessages(prev => [...prev, { role: "assistant", content: data.content?.[0]?.text || "Something went wrong." }]);
      }
    } catch {
      setMessages(prev => [...prev, { role: "assistant", content: "🌐 Connection error. Check your internet and try again." }]);
    } finally {
      setLoading(false);
      setTimeout(() => inputRef.current?.focus(), 50);
    }
  };

  const handleKey = e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendMessage(); } };
  const msgCount = messages.filter(m => m.role === "user").length;
  const progressPct = Math.min(100, (msgCount / 6) * 100);
  const canSend = (input.trim() || pendingImages.length > 0 || pendingFiles.length > 0) && !loading;
  const CHIPS = ["Re-engagement campaigns", "Lifecycle segmentation", "Lookalike audiences", "Personalization"];

  return (
    <div
      style={{ fontFamily: "'VT323','Courier New',monospace", height: "100vh", display: "flex", flexDirection: "column", background: "repeating-linear-gradient(45deg," + C.grass + " 0px," + C.grass + " 18px,#2A6335 18px,#2A6335 36px)", maxWidth: 760, margin: "0 auto", position: "relative", overflow: "hidden" }}
      onDragOver={e => { e.preventDefault(); setIsDragging(true); }}
      onDragLeave={e => { if (!e.currentTarget.contains(e.relatedTarget)) setIsDragging(false); }}
      onDrop={handleDrop}
    >
      <style>{[
        "@import url('https://fonts.googleapis.com/css2?family=VT323&display=swap');",
        "* { box-sizing:border-box; margin:0; padding:0; }",
        "@keyframes rctBounce { 0%,80%,100%{transform:translateY(0)} 40%{transform:translateY(-5px)} }",
        "@keyframes rctFadeIn { from{opacity:0;transform:translateY(8px)} to{opacity:1;transform:translateY(0)} }",
        ".msg-enter { animation: rctFadeIn 0.25s ease; }",
        "textarea { resize:none; outline:none; border:none; font-family:'VT323','Courier New',monospace; background:transparent; }",
        "::-webkit-scrollbar { width:10px; }",
        "::-webkit-scrollbar-track { background:" + C.creamDark + "; }",
        "::-webkit-scrollbar-thumb { background:" + C.wood + "; border:2px solid " + C.woodDark + "; }",
        ".rct-btn { cursor:pointer; font-family:'VT323','Courier New',monospace; transition:transform 0.1s,box-shadow 0.1s; }",
        ".rct-btn:hover:not(:disabled) { transform:translate(-1px,-1px); filter:brightness(1.05); }",
        ".rct-btn:active:not(:disabled) { transform:translate(2px,2px); }",
      ].join(" ")}</style>

      {/* HEADER */}
      <div style={{ position: "relative", zIndex: 2, background: C.woodDark, borderBottom: "4px solid " + C.shadow }}>
        <div style={{ background: "repeating-linear-gradient(90deg," + C.red + " 0px," + C.red + " 20px," + C.yellow + " 20px," + C.yellow + " 40px)", height: 8 }} />
        <div style={{ background: C.wood, padding: "12px 20px 10px", borderBottom: "3px solid " + C.woodDark }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
            <div>
              <div style={{ fontSize: 11, fontWeight: 600, letterSpacing: 3, textTransform: "uppercase", color: C.woodDark, marginBottom: 2, fontFamily: "system-ui,sans-serif" }}>Hightouch</div>
              <div style={{ fontSize: 38, color: C.yellow, textShadow: "3px 3px 0 " + C.shadow + ",-1px -1px 0 " + C.woodDark, lineHeight: 1, letterSpacing: 1 }}>SCHEMA TYCOON</div>
              <div style={{ fontSize: 14, color: C.cream, marginTop: 3, letterSpacing: 0.5 }}>
                Design &amp; Build the Most{" "}
                <span style={{ color: C.yellow }}>Join-Shattering</span>,{" "}
                <span style={{ color: C.yellow }}>Marketer-Approved</span>{" "}
                Data Schemas Ever Seen!{" "}
                <span style={{ color: C.yellow }}>Fast! Opinionated! Surprisingly Fun!</span>
              </div>
            </div>
            <div style={{ display: "flex", gap: 8, alignItems: "flex-start", paddingTop: 4 }}>
              <button className="rct-btn" onClick={saveProgress} disabled={messages.length <= 1 || saveStatus === "saving"}
                style={{ fontSize: 14, color: saveStatus === "saved" ? C.grass : saveStatus === "error" ? C.red : C.dark, background: saveStatus === "saved" ? "#c8f0d0" : saveStatus === "error" ? "#ffd5d0" : C.cream, ...bx(C.woodDark, 3), padding: "6px 14px", opacity: messages.length <= 1 ? 0.5 : 1 }}>
                {saveStatus === "saving" ? "..." : saveStatus === "saved" ? "✓ SAVED!" : saveStatus === "error" ? "ERROR" : "💾 SAVE"}
              </button>
              <button className="rct-btn" onClick={resetChat}
                style={{ fontSize: 14, color: C.dark, background: C.creamDark, ...bx(C.woodDark, 3), padding: "6px 14px" }}>
                🔄 RESET
              </button>
              <button className="rct-btn" onClick={toggleMusic}
                title={musicOn ? "Pause music" : "Play RCT soundtrack"}
                style={{ fontSize: 14, color: musicOn ? C.yellow : C.dark, background: musicOn ? C.woodDark : C.creamDark, ...bx(C.woodDark, 3), padding: "6px 12px", minWidth: 44 }}>
                {musicOn ? "🔊" : "🔇"}
              </button>
            </div>
          </div>
        </div>

        {/* Progress track */}
        <div style={{ background: C.dirt, padding: "8px 20px", borderBottom: "3px solid " + C.shadow }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
            {["Use Cases", "Data Discovery", "Schema Plan"].map((label, i) => {
              const done = (i === 0 && msgCount >= 1) || (i === 1 && msgCount > 3);
              const active = (i === 0 && msgCount < 1) || (i === 1 && msgCount >= 1 && msgCount <= 3) || (i === 2 && msgCount > 3);
              return (
                <div key={label} style={{ fontSize: 13, color: done ? C.yellow : active ? C.cream : C.panelDark, fontWeight: done || active ? "bold" : "normal", display: "flex", alignItems: "center", gap: 4 }}>
                  {done ? "🏁" : active ? "🎢" : "⬜"} {label}
                </div>
              );
            })}
          </div>
          <div style={{ height: 16, background: C.dirtLight, border: "2px solid " + C.shadow, position: "relative", overflow: "hidden" }}>
            {Array.from({ length: 20 }).map((_, i) => (
              <div key={i} style={{ position: "absolute", left: (i * 5.2) + "%", top: 4, width: 3, height: 8, background: C.woodDark, opacity: 0.6 }} />
            ))}
            <div style={{ position: "absolute", top: 0, left: 0, height: "100%", width: progressPct + "%", background: "repeating-linear-gradient(90deg," + C.wood + " 0px," + C.wood + " 14px," + C.woodDark + " 14px," + C.woodDark + " 16px)", transition: "width 0.5s ease", borderRight: progressPct > 0 ? "3px solid " + C.shadow : "none" }} />
            {progressPct > 0 && (
              <div style={{ position: "absolute", top: -3, left: "calc(" + progressPct + "% - 20px)", fontSize: 18, lineHeight: 1, transition: "left 0.5s ease" }}>🎢</div>
            )}
          </div>
        </div>
      </div>

      {/* MESSAGES */}
      <div style={{ flex: 1, overflowY: "auto", padding: "16px 20px 8px", position: "relative", zIndex: 1 }}>
        <div style={{ position: "sticky", top: -16, height: 12, background: "repeating-linear-gradient(90deg," + C.grass + " 0px," + C.grass + " 18px," + C.grassLight + " 18px," + C.grassLight + " 36px)", marginLeft: -20, marginRight: -20, marginBottom: 12, zIndex: 2 }} />
        {messages.map((msg, i) => (
          <div key={i} className="msg-enter"><Message msg={msg} /></div>
        ))}
        {loading && (
          <div style={{ display: "flex", alignItems: "flex-end", gap: 8, marginBottom: 14 }}>
            <div style={{ width: 32, height: 32, background: C.grass, ...bx(C.dark, 2), display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16, flexShrink: 0 }}>🎢</div>
            <TypingIndicator />
          </div>
        )}
        <div ref={bottomRef} />
      </div>

      {/* CHIPS */}
      {messages.length === 1 && (
        <div style={{ padding: "0 20px 10px", display: "flex", gap: 8, flexWrap: "wrap", zIndex: 2, background: C.creamDark, borderTop: "3px solid " + C.panelDark }}>
          {CHIPS.map(s => (
            <button key={s} className="rct-btn" onClick={() => setInput(s)}
              style={{ fontSize: 13, padding: "5px 12px", background: C.creamDark, color: C.dark, ...bx(C.woodDark, 3), whiteSpace: "nowrap" }}>
              {s}
            </button>
          ))}
        </div>
      )}

      {/* INPUT */}
      <div style={{ zIndex: 2, background: C.woodDark, borderTop: "4px solid " + C.shadow, padding: "10px 16px 14px" }}>
        <Attachments
          images={pendingImages} files={pendingFiles}
          onRemoveImage={i => setPendingImages(p => p.filter((_, idx) => idx !== i))}
          onRemoveFile={i => setPendingFiles(p => p.filter((_, idx) => idx !== i))}
        />
        <div style={{ marginTop: pendingImages.length || pendingFiles.length ? 8 : 0, display: "flex", alignItems: "flex-end", gap: 8, background: C.cream, border: "3px solid " + C.shadow, padding: "8px 10px 8px 14px" }}>
          <button className="rct-btn" onClick={() => fileRef.current?.click()}
            style={{ width: 34, height: 34, background: C.creamDark, ...bx(C.woodDark, 3), display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16, flexShrink: 0 }}>
            📎
          </button>
          <input ref={fileRef} type="file" accept="image/*,.xlsx,.xls,.csv,.pdf" multiple onChange={handleFileSelect} style={{ display: "none" }} />
          <textarea
            ref={inputRef} value={input}
            onChange={e => setInput(e.target.value)}
            onKeyDown={handleKey}
            onPaste={handlePaste}
            placeholder={pendingImages.length || pendingFiles.length ? "Add a note about this file..." : "Type your answer here..."}
            rows={1}
            style={{ flex: 1, fontSize: 16, lineHeight: 1.5, color: C.dark, maxHeight: 100, overflowY: "auto", letterSpacing: 0.3 }}
            onInput={e => { e.target.style.height = "auto"; e.target.style.height = e.target.scrollHeight + "px"; }}
          />
          <button className="rct-btn" onClick={sendMessage} disabled={!canSend}
            style={{ height: 34, padding: "0 16px", background: canSend ? C.grass : C.panelDark, color: canSend ? C.white : C.panel, border: "3px solid " + (canSend ? C.grassLight : C.panelDark), boxShadow: "3px 3px 0 " + C.shadow, fontSize: 16, flexShrink: 0, opacity: canSend ? 1 : 0.6 }}>
            SEND ▶
          </button>
        </div>
        <div style={{ fontSize: 12, color: C.panelDark, textAlign: "center", marginTop: 6, letterSpacing: 1 }}>
          ENTER TO SEND · SHIFT+ENTER FOR NEW LINE · DRAG FILES OR PASTE IMAGES
        </div>
      </div>

      {/* HIDDEN YOUTUBE PLAYER TARGET */}
      <div id="yt-player" style={{ position: "absolute", width: 1, height: 1, opacity: 0, pointerEvents: "none", top: -9999 }} />

      {/* DRAG OVERLAY */}
      {isDragging && (
        <div style={{ position: "absolute", inset: 0, zIndex: 200, background: "rgba(44,24,16,0.85)", display: "flex", alignItems: "center", justifyContent: "center", border: "6px dashed " + C.yellow }}>
          <div style={{ textAlign: "center", color: C.yellow }}>
            <div style={{ fontSize: 48, marginBottom: 12 }}>🎢</div>
            <div style={{ fontSize: 28, letterSpacing: 2 }}>DROP YOUR FILE HERE!</div>
            <div style={{ fontSize: 16, color: C.cream, marginTop: 8, letterSpacing: 1 }}>Images, PDFs, .xlsx, .csv welcome</div>
          </div>
        </div>
      )}
    </div>
  );
}
