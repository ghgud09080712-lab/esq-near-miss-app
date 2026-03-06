import { THEME_COLOR, OHYOUNG_LOGO, formatDate, parseBullets } from '../components/PosterComponents';

function wrapText(ctx: CanvasRenderingContext2D, text: string, maxW: number) {
  if (!text) return [""];
  const strText = String(text);
  const lines = [];
  const paragraphs = strText.split('\n');
  
  for (const p of paragraphs) {
    let cur = "";
    const words = p.split(" ");
    for (let i = 0; i < words.length; i++) {
      const word = words[i];
      const test = cur ? `${cur} ${word}` : word;
      if (ctx.measureText(test).width > maxW) {
        if (cur) {
          lines.push(cur);
          cur = word;
        } else {
          let charCur = "";
          for (const char of word) {
            const charTest = charCur + char;
            if (ctx.measureText(charTest).width > maxW && charCur) {
              lines.push(charCur);
              charCur = char;
            } else {
              charCur = charTest;
            }
          }
          cur = charCur;
        }
      } else {
        cur = test;
      }
    }
    if (cur) lines.push(cur);
  }
  return lines.length ? lines : [""];
}

export async function renderPosterCanvas(item: any) {
  await document.fonts.ready;
  
  const { data, beforeImg, afterImg } = item;
  const C = THEME_COLOR;
  const W = 794;
  const FONT_FAMILY = "'Noto Sans KR', sans-serif";

  const tmpCanvas = document.createElement("canvas");
  const tmpCtx = tmpCanvas.getContext("2d")!;

  // Polyfill roundRect if not supported
  if (!CanvasRenderingContext2D.prototype.roundRect) {
    CanvasRenderingContext2D.prototype.roundRect = function (x, y, w, h, r) {
      if (w < 2 * r) r = w / 2;
      if (h < 2 * r) r = h / 2;
      this.beginPath();
      this.moveTo(x + r, y);
      this.arcTo(x + w, y, x + w, y + h, r);
      this.arcTo(x + w, y + h, x, y + h, r);
      this.arcTo(x, y + h, x, y, r);
      this.arcTo(x, y, x + w, y, r);
      this.closePath();
      return this;
    };
  }
  
  tmpCtx.font = `bold 30px ${FONT_FAMILY}`;
  const titleLines = wrapText(tmpCtx, data.title || "", W - 460);
  const titleBlockH = titleLines.length * 40;
  
  tmpCtx.font = `bold 18px ${FONT_FAMILY}`;
  const sec1Lines = wrapText(tmpCtx, data.summary || "", W - 120);
  const sec1H = sec1Lines.length * 30;

  tmpCtx.font = `14px ${FONT_FAMILY}`;
  const sec2Pts = parseBullets(data.prevention);
  const sec2Lines = sec2Pts.map(pt => wrapText(tmpCtx, pt, W - 148));
  const sec2H = sec2Lines.reduce((sum, lines) => sum + lines.length * 24 + 10, 0);

  const sec3H = 34 + 240;

  let calcY = 104 + Math.max(titleBlockH, 52) + 32;
  calcY += (50 + sec1H + 24) + 24;
  calcY += (50 + sec2H + 24) + 24;
  calcY += (50 + sec3H + 24) + 24;
  const H = calcY + 60;

  const cv = document.createElement("canvas");
  const scale = 3;
  cv.width = W * scale; 
  cv.height = H * scale;
  const ctx = cv.getContext("2d")!;
  ctx.scale(scale, scale);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = "high";

  const rgb = (hex: string) => `${parseInt(hex.slice(1,3),16)},${parseInt(hex.slice(3,5),16)},${parseInt(hex.slice(5,7),16)}`;
  
  ctx.fillStyle = "#FFFFFF"; ctx.fillRect(0, 0, W, H);
  ctx.beginPath(); ctx.arc(W + 70, -70, 160, 0, Math.PI * 2); ctx.strokeStyle = `rgba(${rgb(C)}, 0.12)`; ctx.lineWidth = 2; ctx.stroke();
  
  ctx.fillStyle = C; ctx.beginPath(); (ctx as any).roundRect(44, 32, 5, 44, 3); ctx.fill();
  ctx.fillStyle = C; ctx.font = `bold 10px ${FONT_FAMILY}`; ctx.fillText("NEAR MISS REPORT", 60, 52);
  ctx.fillStyle = "#6B7280"; ctx.font = `500 12px ${FONT_FAMILY}`; ctx.fillText("아차사고 발굴개선표", 60, 70);

  const g = ctx.createLinearGradient(44, 0, W - 44, 0); g.addColorStop(0, C); g.addColorStop(1, "transparent");
  ctx.fillStyle = g; ctx.fillRect(44, 88, W - 88, 1);

  let y = 104;
  ctx.fillStyle = "#111827"; ctx.font = `900 30px ${FONT_FAMILY}`; 
  titleLines.forEach((l, i) => ctx.fillText(l, 44, y + 30 + i * 40));

  [["발생일자", formatDate(data.date)], ["부서", data.department], ["발굴자", data.reporter]].forEach(([label, value], idx, arr) => {
    const mx = W - 44 - (arr.length - idx) * 132 + 12;
    ctx.fillStyle = "#F9FAFB"; ctx.beginPath(); (ctx as any).roundRect(mx, y+4, 120, 52, 8); ctx.fill();
    ctx.strokeStyle = "#E5E7EB"; ctx.lineWidth = 1; ctx.stroke();
    ctx.fillStyle = C; ctx.font = `bold 11px ${FONT_FAMILY}`; ctx.fillText(label, mx + 14, y + 24);
    ctx.fillStyle = "#111827"; ctx.font = `bold 15px ${FONT_FAMILY}`; ctx.fillText((value || "—").slice(0, 12), mx + 14, y + 44);
  });
  y += Math.max(titleBlockH, 52) + 32;

  const drawSec = async (num: string, icon: string, title: string, contentHeight: number, drawContent: () => Promise<void>) => {
    const startY = y;
    const boxH = 50 + contentHeight + 24;
    ctx.fillStyle = "#F8F9FA"; ctx.beginPath(); (ctx as any).roundRect(44, startY, W - 88, boxH, 10); ctx.fill();
    ctx.strokeStyle = "#E5E7EB"; ctx.lineWidth = 1; ctx.stroke();
    
    ctx.fillStyle = C; ctx.font = `bold 11px monospace`; ctx.fillText(num, 60, startY + 28);
    ctx.fillStyle = `rgba(${rgb(C)}, 0.4)`; ctx.fillRect(80, startY + 16, 1, 14);
    ctx.fillStyle = "#111827"; ctx.font = `900 14px ${FONT_FAMILY}`; ctx.fillText(`${icon} ${title}`, 88, startY + 28);
    y = startY + 50;
    await drawContent();
    y = startY + boxH + 24; 
  };

  await drawSec("01", "📋", "재해내용", sec1H, async () => {
    ctx.fillStyle = "#374151"; ctx.font = `bold 18px ${FONT_FAMILY}`;
    sec1Lines.forEach((l, i) => { ctx.fillText(l, 60, y + 18 + i * 30); });
  });

  await drawSec("02", "🛡️", "예방대책", sec2H, async () => {
    let curY = y;
    sec2Pts.forEach((pt, i) => {
      ctx.fillStyle = C; ctx.beginPath(); (ctx as any).roundRect(60, curY, 22, 18, 4); ctx.fill();
      ctx.fillStyle = "#fff"; ctx.font = `bold 10px ${FONT_FAMILY}`; ctx.textAlign = "center"; ctx.fillText(String(i+1).padStart(2,"0"), 71, curY + 13); ctx.textAlign = "left";
      ctx.fillStyle = "#4B5563"; ctx.font = `500 14px ${FONT_FAMILY}`;
      sec2Lines[i].forEach((l, j) => { ctx.fillText(l, 94, curY + 14 + j * 24); }); 
      curY += sec2Lines[i].length * 24 + 10;
    });
  });

  await drawSec("03", "🔄", "개선 전 / 후", sec3H, async () => {
    const hW = (W - 128) / 2;
    ctx.fillStyle = "rgba(255,45,45,0.08)"; ctx.fillRect(60, y, hW, 24);
    ctx.fillStyle = "#FF6B6B"; ctx.font = `bold 11px ${FONT_FAMILY}`; ctx.fillText("🔴 개선 전", 72, y + 16);
    ctx.fillStyle = "rgba(40,167,69,0.08)"; ctx.fillRect(60 + hW + 20, y, hW, 24);
    ctx.fillStyle = "#4ECA78"; ctx.font = `bold 11px ${FONT_FAMILY}`; ctx.fillText("🟢 개선 후", 60 + hW + 32, y + 16);
    const imgY = y + 34;
    
    const drawImg = (src: string | null, bx: number) => new Promise<void>(r => {
      if (!src) {
        ctx.fillStyle = "#F9FAFB"; ctx.fillRect(bx, imgY, hW, 240);
        ctx.fillStyle = "rgba(0,0,0,0.3)"; ctx.font = `26px ${FONT_FAMILY}`; ctx.textAlign = "center"; ctx.fillText("📷", bx + hW/2, imgY + 128); ctx.textAlign = "left"; 
        r(); 
        return;
      }
      const img = new Image();
      img.crossOrigin = "Anonymous";
      img.onload = () => {
        ctx.save(); ctx.beginPath(); ctx.rect(bx, imgY, hW, 240); ctx.clip();
        const r1 = img.width / img.height, r2 = hW / 240;
        let dw = r1 > r2 ? img.width*(240/img.height) : hW, dh = r1 > r2 ? 240 : img.height*(hW/img.width);
        ctx.drawImage(img, bx + (hW-dw)/2, imgY + (240-dh)/2, dw, dh);
        ctx.restore(); r();
      }; 
      img.onerror = () => {
        ctx.fillStyle = "#F9FAFB"; ctx.fillRect(bx, imgY, hW, 240);
        ctx.fillStyle = "rgba(255,45,45,0.8)"; ctx.font = `14px ${FONT_FAMILY}`; ctx.textAlign = "center"; ctx.fillText("사진 로드 오류", bx + hW/2, imgY + 128); ctx.textAlign = "left"; r();
      };
      img.src = src;
    });
    await Promise.all([drawImg(beforeImg, 60), drawImg(afterImg, 60 + hW + 20)]);
  });

  ctx.fillStyle = "#E5E7EB"; ctx.fillRect(44, H - 42, W - 88, 1);
  ctx.fillStyle = "#9CA3AF"; ctx.font = `bold 10px ${FONT_FAMILY}`; ctx.fillText("SAFETY FIRST • 안전이 최우선입니다", 44, H - 22);
  
  await new Promise<void>(r => {
    const logoImg = new Image();
    logoImg.onload = () => {
      const logoH = 24;
      const logoW = 96;
      ctx.drawImage(logoImg, W - 44 - logoW, H - 34, logoW, logoH);
      r();
    };
    logoImg.onerror = () => r();
    logoImg.src = OHYOUNG_LOGO;
  });

  return cv;
}
