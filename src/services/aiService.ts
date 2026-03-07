import { GoogleGenAI, Type, ThinkingLevel } from "@google/genai";

function getAI() {
  const apiKey = process.env.API_KEY || process.env.GEMINI_API_KEY || "";
  return new GoogleGenAI({ apiKey });
}

export interface SafetyData {
  title: string;
  date: string;
  location: string;
  department: string;
  reporter: string;
  summary: string;
  beforeDesc: string;
  afterDesc: string;
  prevention: string | string[];
  beforeImagePrompt: string;
  afterImagePrompt: string;
  riskLevel: '상' | '중' | '하';
}

const SYSTEM_PROMPT = `당신은 산업안전 전문가입니다. 사용자가 업로드한 문서(사진/PDF)를 분석하여 아차사고(Near Miss) 내역을 추출하세요.
문서 안에 여러 건의 독립된 사고 사례가 있다면, 반드시 각 사례를 분리하여 JSON 배열(Array) 형태로 반환해야 합니다. 1건만 있어도 배열로 반환하세요.

[작성 가이드라인 - 중요!]
1. 'title(분석제목)' 작성:
   - 사고의 핵심 상황을 한 문장으로 요약하세요.
   - 제목 끝에 "아차사고", "사례", "보고서" 등의 단어를 절대 붙이지 마세요. (예: "지게차 충돌 위험" (O), "지게차 충돌 아차사고" (X))

2. 'summary(재해내용)' 작성:
   - 포스터에 들어갈 내용이므로, 상황을 핵심 위주로 간결하게 묘사하세요. (너무 길지 않게 핵심만 전달)
   - 사고가 발생할 뻔한 상황, 원인, 위험 요소를 2~3문장 내외로 요약하세요.
   - "~했습니다", "~였습니다" 같은 기계적이고 딱딱한 반복 어투를 피하고, 현장감 있게 작성하세요.

3. 'prevention(예방대책)':
   - 반드시 2~3개의 구체적인 대책을 리스트로 작성하세요.

4. 'department(부서)':
   - 문서에 명시된 부서명을 정확하게 추출하세요. (예: '생산1부', '생산2부' 등 숫자가 포함된 경우 그대로 유지)

5. 'riskLevel(위험등급)':
   - 하인리히의 법칙(1:29:300)을 참고하여 사고의 심각성을 다음 기준에 따라 '상', '중', '하' 중 하나로 분류하세요.
   - '상': 중대재해 처벌법상 '중대산업재해'로 이어질 수 있는 위험 (사망 1명 이상, 6개월 이상 치료 부상자 2명 이상, 직업성 질병자 3명 이상 발생 가능성 등).
   - '중': 생명에는 지장이 없으나 신체적 부상이나 위험이 수반되는 경미한 사고.
   - '하': 일상에서 자주 발생할 수 있는 사소한 위험 또는 단순 보고용 사례.`;

export async function analyzeDoc(file: File): Promise<SafetyData[]> {
  const b64 = await readFileAsBase64(file);
  const ai = getAI();
  
  const timeoutPromise = new Promise<never>((_, reject) => 
    setTimeout(() => reject(new Error("분석 시간이 초과되었습니다. (60초)")), 60000)
  );

  try {
    const aiPromise = ai.models.generateContent({
      model: "gemini-3.1-pro-preview",
      contents: [
        {
          parts: [
            { text: SYSTEM_PROMPT },
            {
              inlineData: {
                mimeType: file.type,
                data: b64,
              },
            },
            { text: "문서를 분석해 JSON 배열로만 출력하세요. 각 객체는 title, date, location, department, reporter, summary, beforeDesc, afterDesc, prevention, beforeImagePrompt, afterImagePrompt, riskLevel 속성을 가져야 합니다." }
          ],
        },
      ],
      config: {
        responseMimeType: "application/json",
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              title: { type: Type.STRING },
              date: { type: Type.STRING },
              location: { type: Type.STRING },
              department: { type: Type.STRING },
              reporter: { type: Type.STRING },
              summary: { type: Type.STRING },
              beforeDesc: { type: Type.STRING },
              afterDesc: { type: Type.STRING },
              prevention: { type: Type.ARRAY, items: { type: Type.STRING } },
              beforeImagePrompt: { type: Type.STRING },
              afterImagePrompt: { type: Type.STRING },
              riskLevel: { type: Type.STRING, enum: ['상', '중', '하'] },
            },
            required: ["title", "summary", "prevention", "beforeImagePrompt", "afterImagePrompt", "riskLevel"]
          }
        }
      }
    });

    const response = await Promise.race([aiPromise, timeoutPromise]);
    const text = response.text || "[]";
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [parsed];
  } catch (e: any) {
    console.error("Failed to analyze document", e);
    throw new Error(e.message || "문서 분석 중 오류가 발생했습니다.");
  }
}

export async function generateSafetyImage(prompt: string): Promise<string | null> {
  const baseStyle = ", industrial safety scene, 3d isometric render, high quality, textless, no letters, plain background";
  const fullPrompt = prompt + baseStyle;
  const ai = getAI();

  const timeoutPromise = new Promise<null>((resolve) => 
    setTimeout(() => resolve(null), 30000)
  );

  try {
    const aiPromise = (async () => {
      const response = await ai.models.generateContent({
        model: 'gemini-2.5-flash-image',
        contents: [{ parts: [{ text: fullPrompt }] }],
      });

      for (const part of response.candidates?.[0]?.content?.parts || []) {
        if (part.inlineData) {
          return `data:image/png;base64,${part.inlineData.data}`;
        }
      }
      return null;
    })();

    return await Promise.race([aiPromise, timeoutPromise]);
  } catch (e) {
    console.error("Image generation failed", e);
    return null;
  }
}

export interface ExcelSafetyData {
  no?: string;
  year: string;
  date: string;
  department: string;
  author: string;
  discoverer: string;
  location: string;
  type: string;
  description: string;
  count: string;
  scheduledDate: string;
  completionDate: string;
}

export async function analyzeForExcel(file: File): Promise<ExcelSafetyData[]> {
  const b64 = await readFileAsBase64(file);
  const ai = getAI();
  
  // Add a timeout to the AI call
  const timeoutPromise = new Promise<never>((_, reject) => 
    setTimeout(() => reject(new Error("분석 시간이 초과되었습니다.")), 60000)
  );

  try {
    const aiPromise = ai.models.generateContent({
      model: "gemini-3.1-pro-preview",
      contents: [
        {
          parts: [
            {
              inlineData: {
                mimeType: file.type,
                data: b64,
              },
            },
            { text: "문서를 분석하여 아차사고 데이터를 JSON 배열로 추출하세요." }
          ],
        },
      ],
      config: {
        systemInstruction: "당신은 산업안전 데이터 관리 전문가입니다. 사용자가 업로드한 아차사고 스캔본에서 데이터를 추출하여 엑셀 등록대장 형식으로 정리하세요. 여러 건의 사례가 있다면 모두 추출하여 배열로 반환하세요. 각 객체는 year(발생년도), date(발생일), department(부서), author(작성자), discoverer(발굴자), location(발생장소), type(사고유형), description(재해내용), count(발생건수), scheduledDate(개선예정일), completionDate(개선완료일) 속성을 가져야 합니다. 부서명은 문서에 명시된 그대로(예: '생산1부', '생산2부' 등) 정확하게 추출하고, 날짜는 문서 내용을 바탕으로 정확히 확인하여 추출하세요.",
        responseMimeType: "application/json",
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              year: { type: Type.STRING },
              date: { type: Type.STRING },
              department: { type: Type.STRING },
              author: { type: Type.STRING },
              discoverer: { type: Type.STRING },
              location: { type: Type.STRING },
              type: { type: Type.STRING },
              description: { type: Type.STRING },
              count: { type: Type.STRING },
              scheduledDate: { type: Type.STRING },
              completionDate: { type: Type.STRING },
            },
            required: ["year", "date", "department", "description"]
          }
        }
      }
    });

    const response = await Promise.race([aiPromise, timeoutPromise]);

    const text = response.text || "[]";
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [parsed];
  } catch (e: any) {
    console.error("Excel analysis error:", e);
    throw new Error(e.message || "엑셀 데이터 추출 중 오류가 발생했습니다.");
  }
}

export interface UnifiedSafetyData {
  poster: SafetyData;
  excel: ExcelSafetyData;
}

export async function analyzeSafetyAll(file: File): Promise<UnifiedSafetyData[]> {
  const b64 = await readFileAsBase64(file);
  const ai = getAI();
  
  const timeoutPromise = new Promise<never>((_, reject) => 
    setTimeout(() => reject(new Error("전체 분석 시간이 초과되었습니다. (90초)")), 90000)
  );

  try {
    const aiPromise = ai.models.generateContent({
      model: "gemini-3.1-pro-preview",
      contents: [
        {
          parts: [
            { text: SYSTEM_PROMPT },
            {
              inlineData: {
                mimeType: file.type,
                data: b64,
              },
            },
            { text: `문서를 분석하여 아차사고 데이터를 추출하세요. 
각 사례별로 포스터용 데이터(poster)와 엑셀용 데이터(excel)를 모두 포함하는 JSON 배열을 반환하세요.

[데이터 추출 규칙]
- poster.title: 사고 상황을 요약한 제목. 끝에 "아차사고"를 붙이지 말 것.
- poster.summary: 포스터용으로 상황을 핵심 위주로 간결하게 기술하세요. (2~3문장 내외)
- excel.description: 사고 상황을 1~2문장 정도로 아주 간결하게 요약하여 기술하세요. (절반 정도로 축소)
- poster.prevention: 예방 대책을 2~3개 항목으로 구성하세요.
- excel.department & poster.department: 문서에 명시된 부서명을 정확하게 기입하세요. (예: '생산1부', '생산2부' 등 구분자를 그대로 유지)
- date: 문서에 명시된 날짜(발생일자)를 매우 정확히 확인하여 추출하세요. 문서 하단이나 상단에 적힌 날짜를 꼼꼼히 확인하세요.

[poster 속성]
title, date, location, department, reporter, summary, beforeDesc, afterDesc, prevention, beforeImagePrompt, afterImagePrompt, riskLevel

[excel 속성]
year, date, department, author, discoverer, location, type, description, count, scheduledDate, completionDate` }
          ],
        },
      ],
      config: {
        responseMimeType: "application/json",
        thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              poster: {
                type: Type.OBJECT,
                properties: {
                  title: { type: Type.STRING },
                  date: { type: Type.STRING },
                  location: { type: Type.STRING },
                  department: { type: Type.STRING },
                  reporter: { type: Type.STRING },
                  summary: { type: Type.STRING },
                  beforeDesc: { type: Type.STRING },
                  afterDesc: { type: Type.STRING },
                  prevention: { type: Type.ARRAY, items: { type: Type.STRING } },
                  beforeImagePrompt: { type: Type.STRING },
                  afterImagePrompt: { type: Type.STRING },
                  riskLevel: { type: Type.STRING, enum: ['상', '중', '하'] },
                },
                required: ["title", "summary", "prevention", "beforeImagePrompt", "afterImagePrompt", "riskLevel"]
              },
              excel: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.STRING },
                  date: { type: Type.STRING },
                  department: { type: Type.STRING },
                  author: { type: Type.STRING },
                  discoverer: { type: Type.STRING },
                  location: { type: Type.STRING },
                  type: { type: Type.STRING },
                  description: { type: Type.STRING },
                  count: { type: Type.STRING },
                  scheduledDate: { type: Type.STRING },
                  completionDate: { type: Type.STRING },
                },
                required: ["year", "date", "department", "description"]
              }
            },
            required: ["poster", "excel"]
          }
        }
      }
    });

    const response = await Promise.race([aiPromise, timeoutPromise]);
    const text = response.text || "[]";
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [parsed];
  } catch (e: any) {
    console.error("Failed to parse JSON from Gemini", e);
    throw new Error(e.message || "문서 통합 분석 중 오류가 발생했습니다.");
  }
}

function readFileAsBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result as string;
      resolve(result.split(",")[1]);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}
