import React from 'react';
import { THEME_COLOR, OHYOUNG_LOGO, MetaBox, PhotoSlot, formatDate, parseBullets } from './PosterComponents';

export function Poster({ data, beforeImg, afterImg, isGeneratingBefore, isGeneratingAfter, onRegenerateBefore, onRegenerateAfter }: any) {
  const C = THEME_COLOR;

  return (
    <div style={{ width: "794px", background: "#FFFFFF", fontFamily: "'Noto Sans KR',sans-serif", position: "relative", overflow: "hidden", boxSizing: "border-box" }}>
      <div style={{ position: "absolute", top: "-80px", right: "-80px", width: "300px", height: "300px", border: `2px solid ${C}18`, borderRadius: "50%" }} />
      <div style={{ position: "absolute", top: "-40px", right: "-40px", width: "200px", height: "200px", border: `2px solid ${C}28`, borderRadius: "50%" }} />

      <div style={{ padding: "32px 44px 0" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div style={{ display: "flex", alignItems: "center", gap: "12px" }}>
            <div style={{ width: "5px", height: "44px", background: C, borderRadius: "3px" }} />
            <div>
              <div style={{ color: C, fontSize: "10px", fontWeight: "800", letterSpacing: "4px" }}>NEAR MISS REPORT</div>
              <div style={{ color: "#6B7280", fontSize: "12px", fontWeight: "500" }}>아차사고 발굴개선표</div>
            </div>
          </div>
        </div>
        <div style={{ height: "1px", background: `linear-gradient(to right, ${C}, transparent)`, margin: "16px 0" }} />
        
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: "24px", gap: "16px" }}>
          <div style={{ color: "#111827", fontSize: "30px", fontWeight: "900", lineHeight: "1.3", wordBreak: "keep-all" }}>{data.title}</div>
          <div style={{ display: "flex", gap: "10px", flexShrink: 0 }}>
            <MetaBox label="발생일자" value={formatDate(data.date)} />
            <MetaBox label="부서" value={data.department} />
            <MetaBox label="발굴자" value={data.reporter} />
          </div>
        </div>
      </div>

      <div style={{ padding: "0 44px 36px", display: "flex", flexDirection: "column", gap: "20px" }}>
        {[
          { id: "01", icon: "📋", title: "재해내용", content: <p style={{ color: "#374151", fontSize: "18px", fontWeight: "600", lineHeight: "1.7", margin: 0, wordBreak: "keep-all" }}>{data.summary}</p> },
          { id: "02", icon: "🛡️", title: "예방대책", content: <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>{parseBullets(data.prevention).map((item: any, i: number) => (
            <div key={i} style={{ display: "flex", gap: "10px", alignItems: "flex-start" }}>
              <div style={{ width: "20px", height: "20px", borderRadius: "6px", background: C, display: "flex", alignItems: "center", justifyContent: "center", fontSize: "9px", fontWeight: "800", color: "#fff", flexShrink: 0, marginTop: "2px" }}>{(i + 1).toString().padStart(2, "0")}</div>
              <span style={{ color: "#4B5563", fontSize: "14px", fontWeight: "500", lineHeight: "1.65" }}>{item}</span>
            </div>))}</div> },
          { id: "03", icon: "🔄", title: "개선 전 / 후", content: 
            <div style={{ display: "flex", gap: "12px" }}>
              <PhotoSlot 
                img={beforeImg} color="#FF6B6B" label="🔴 개선 전" 
                isGenerating={isGeneratingBefore} 
                prompt={data.beforeImagePrompt}
                onRegenerate={onRegenerateBefore} 
              />
              <div style={{ display: "flex", alignItems: "center", color: C, fontSize: "18px" }}>→</div>
              <PhotoSlot 
                img={afterImg} color="#4ECA78" label="🟢 개선 후" 
                isGenerating={isGeneratingAfter} 
                prompt={data.afterImagePrompt}
                onRegenerate={onRegenerateAfter} 
              />
            </div> 
          }
        ].map(sec => (
          <div key={sec.id} style={{ background: "#F8F9FA", borderRadius: "12px", padding: "24px", border: "1px solid #E5E7EB" }}>
            <div style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "20px" }}>
              <span style={{ color: C, fontSize: "11px", fontWeight: "800", fontFamily: "monospace" }}>{sec.id}</span>
              <div style={{ width: "1px", height: "14px", background: `${C}44` }} />
              <span style={{ color: "#111827", fontSize: "14px", fontWeight: "800" }}>{sec.icon} {sec.title}</span>
            </div>
            {sec.content}
          </div>
        ))}
      </div>
      <div style={{ borderTop: "1px solid #E5E7EB", margin: "0 44px", padding: "12px 0", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <span style={{ color: "#9CA3AF", fontSize: "10px", fontWeight: "700", letterSpacing: "2px" }}>SAFETY FIRST • 안전이 최우선입니다</span>
        <img src={OHYOUNG_LOGO} alt="OHYOUNG Logo" style={{ height: "24px" }} />
      </div>
    </div>
  );
}
