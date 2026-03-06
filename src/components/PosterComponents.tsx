import React, { useState, useEffect } from 'react';

export const THEME_COLOR = "#FF8C00";
export const OHYOUNG_LOGO = "data:image/svg+xml;charset=utf-8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 240 60'%3E%3Cg transform='translate(10, 5)'%3E%3Ccircle cx='25' cy='25' r='23' fill='none' stroke='%231B5299' stroke-width='4.5'/%3E%3Cpath d='M25 28 L25 42 M25 22 L13 13 M25 22 L37 13' stroke='%231B5299' stroke-width='10' stroke-linecap='round' stroke-linejoin='round'/%3E%3Cpath d='M25 28 L25 42 M25 22 L13 13 M25 22 L37 13' stroke='white' stroke-width='3' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/g%3E%3Ctext x='75' y='38' font-family='Arial, sans-serif' font-weight='900' font-size='28' fill='%23111827' letter-spacing='0.5'%3EOHYOUNG%3C/text%3E%3C/svg%3E";

export const MetaBox = ({ label, value }: { label: string, value: string }) => (
  <div style={{ minWidth: "110px", background: "#F9FAFB", borderRadius: "8px", padding: "12px 14px", border: "1px solid #E5E7EB", flexShrink: 0 }}>
    <div style={{ color: THEME_COLOR, fontSize: "11px", fontWeight: "700", letterSpacing: "1px", marginBottom: "4px" }}>{label}</div>
    <div style={{ color: "#111827", fontSize: "15px", fontWeight: "700", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{value || "—"}</div>
  </div>
);

export function PhotoSlot({ img, color, label, isGenerating, prompt, onRegenerate }: { img: string | null, color: string, label: string, isGenerating: boolean, prompt: string, onRegenerate: (p: string) => void }) {
  const [localPrompt, setLocalPrompt] = useState(prompt || "");

  useEffect(() => {
    setLocalPrompt(prompt || "");
  }, [prompt]);

  return (
    <div style={{ flex: 1, border: `1px solid ${color}33`, borderRadius: "10px", overflow: "hidden", background: `${color}0A`, display: "flex", flexDirection: "column" }}>
      <div style={{ background: `${color}15`, padding: "7px 12px", color: color, fontSize: "10px", fontWeight: "700", letterSpacing: "2px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <span>{label}</span>
        <button onClick={() => onRegenerate(localPrompt)} disabled={isGenerating} className="hover:opacity-80 transition-opacity flex items-center gap-1" style={{ background: color, color: '#fff', border: 'none', borderRadius: '4px', padding: '3px 8px', fontSize: '9px', fontWeight: 'bold', cursor: isGenerating ? 'wait' : 'pointer' }}>
          {isGenerating ? <><span className="animate-spin text-[10px]">🔄</span> 생성중</> : '🔄 재생성'}
        </button>
      </div>

      <div style={{ position: "relative" }}>
        {img ? <img src={img} alt={label} style={{ width: "100%", height: "240px", objectFit: "cover", display: "block" }} />
             : <div style={{ width: "100%", height: "240px", background: `#F9FAFB`, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", opacity: 0.7 }}>
                 {isGenerating ? <div className="animate-spin text-3xl mb-2">⏳</div> : <div className="text-3xl mb-2 opacity-30 text-black">📷</div>}
                 <div style={{ fontSize: '11px', color: color, fontWeight: 'bold' }}>{isGenerating ? 'AI가 이미지를 그리는 중...' : '이미지 없음 (오류)'}</div>
               </div>}
      </div>

      <div style={{ padding: "8px 12px", background: "#ffffff", borderTop: `1px solid ${color}22`, display: "flex", gap: "6px", alignItems: "center" }}>
        <input
          type="text"
          value={localPrompt}
          onChange={(e) => setLocalPrompt(e.target.value)}
          onKeyDown={(e) => e.key === 'Enter' && onRegenerate(localPrompt)}
          placeholder="사진 형태 직접 묘사 (예: 불이 난 기계)"
          disabled={isGenerating}
          style={{ flex: 1, border: "1px solid #E5E7EB", borderRadius: "4px", padding: "6px 8px", fontSize: "11px", color: "#374151", outline: "none", background: "#F9FAFB" }}
        />
        <button
          onClick={() => onRegenerate(localPrompt)}
          disabled={isGenerating}
          style={{ background: "#4B5563", color: "white", padding: "6px 10px", borderRadius: "4px", fontSize: "11px", fontWeight: "bold", border: "none", cursor: isGenerating ? "wait" : "pointer", whiteSpace: "nowrap" }}
        >
          적용
        </button>
      </div>
    </div>
  );
}

export const formatDate = (dateStr: any) => {
  if (!dateStr) return "—";
  const str = String(dateStr);
  const match = str.match(/(?:20)?(\d{2})[^\d]+(\d{1,2})[^\d]+(\d{1,2})/);
  if (match) {
    return `${match[1]}. ${match[2].padStart(2, '0')}. ${match[3].padStart(2, '0')}`;
  }
  return str.slice(0, 10);
};

export const parseBullets = (text: any) => {
  if (!text) return ["—"];
  const arr = Array.isArray(text) ? text : String(text).split(/\n/);
  return arr.map(s => String(s).replace(/^[-•·\d.]+\s*/, "").trim()).filter(Boolean);
};
