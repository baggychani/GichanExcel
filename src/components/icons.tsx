const emoji = {
  logo: "📊",
  new: "📄",
  open: "📂",
  "save-as": "📝",
  save: "💾",
  update: "🔄",
  warning: "⚠️",
  recovery: "🕘",
} as const;

const renders = import.meta.glob<string>("../assets/icons-3d/*.{png,webp}", {
  eager: true, query: "?url", import: "default",
});

export function AppIcon({ name }: { name: keyof typeof emoji }) {
  const base = "../assets/icons-3d/" + name;
  const src = renders[base + ".png"] ?? renders[base + ".webp"];
  return (
    <span className="app-icon" aria-hidden="true">
      {src ? <img src={src} alt="" draggable={false} /> : emoji[name]}
    </span>
  );
}
