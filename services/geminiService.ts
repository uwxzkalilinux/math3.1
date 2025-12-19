
import { GoogleGenAI, Type, Modality } from "@google/genai";
import { PresentationData } from "../types";

const getAiClient = () => {
  const apiKey = process.env.API_KEY;
  if (!apiKey) {
    console.error("API Key is missing.");
    throw new Error("API_KEY is not defined.");
  }
  return new GoogleGenAI({ apiKey });
};

// --- Utils ---
export const fileToBase64 = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    reader.onload = () => {
      const result = reader.result as string;
      const base64 = result.split(',')[1];
      resolve(base64);
    };
    reader.onerror = (error) => reject(error);
  });
};

const extractImageFromResponse = (response: any): string | null => {
  if (!response.candidates?.[0]?.content?.parts) return null;
  for (const part of response.candidates[0].content.parts) {
    if (part.inlineData) {
      return `data:image/png;base64,${part.inlineData.data}`;
    }
  }
  return null;
};

// --- Features ---

export const generateDeepTutorResponse = async (
  prompt: string, 
  history: { role: string; parts: { text: string }[] }[]
) => {
  const ai = getAiClient();
  const chat = ai.chats.create({
    model: 'gemini-3-pro-preview',
    config: {
      thinkingConfig: { thinkingBudget: 16000 },
      systemInstruction: "أنت مدرس رياضيات محترف. استخدم LaTeX حصراً لتمثيل المعادلات الرياضية والرموز (مثال: $x^2$ أو $$\\frac{a}{b}$$). اجعل لغة الشرح عربية فصحى والأرقام والرموز داخل LaTeX بالإنجليزية.",
    },
    history: history,
  });

  const response = await chat.sendMessage({ message: prompt });
  return response.text || "عذراً، لم أتمكن من توليد إجابة حالياً.";
};

export const generateMathVisual = async (prompt: string, size: "1K" | "2K" | "4K") => {
  const ai = getAiClient();
  const visualPrompt = `A high-quality, professional educational mathematical diagram or geometry visualization for: ${prompt}. Clean minimalist academic style, white background, precise lines.`;

  try {
    const response = await ai.models.generateContent({
      model: 'gemini-2.5-flash-image',
      contents: {
        parts: [{ text: visualPrompt }],
      },
      config: {
        imageConfig: {
          aspectRatio: "16:9",
        },
      },
    });
    return extractImageFromResponse(response);
  } catch (error: any) {
    console.error("Image generation error:", error);
    return null;
  }
};

export const solveMathProblem = async (imageBase64: string, prompt: string) => {
  const ai = getAiClient();
  const response = await ai.models.generateContent({
    model: 'gemini-3-flash-preview', 
    contents: {
      parts: [
        ...(imageBase64 ? [{
          inlineData: {
            mimeType: 'image/jpeg', 
            data: imageBase64,
          },
        }] : []),
        {
          text: prompt || "حل المسألة الرياضية الموجودة في الصورة خطوة بخطوة باللغة العربية مع استخدام LaTeX للمعادلات.",
        },
      ],
    },
  });
  return response.text || "تعذر تحليل المسألة، يرجى التأكد من وضوح الصورة.";
};

export const quickExplain = async (prompt: string, useSearch: boolean) => {
  const ai = getAiClient();
  const arabicPrompt = `شرح مختصر جداً باللغة العربية مع استخدام LaTeX: ${prompt}`;
  
  if (useSearch) {
    const response = await ai.models.generateContent({
      model: 'gemini-3-flash-preview',
      contents: arabicPrompt,
      config: {
        tools: [{ googleSearch: {} }],
      },
    });
    
    const groundingChunks = response.candidates?.[0]?.groundingMetadata?.groundingChunks || [];
    const sources = groundingChunks
      .map((c: any) => c.web ? { uri: c.web.uri, title: c.web.title } : null)
      .filter((s: any) => s !== null);

    return { text: response.text || "لم أجد معلومات كافية.", sources };
  } else {
    const response = await ai.models.generateContent({
      model: 'gemini-flash-lite-latest',
      contents: arabicPrompt,
    });
    return { text: response.text || "لا توجد استجابة.", sources: [] };
  }
};

export const generatePresentationContent = async (topic: string, slideCount: number): Promise<PresentationData> => {
  const ai = getAiClient();
  // تعديل الحد الأقصى ليكون 20
  const safeSlideCount = Math.min(Math.max(slideCount, 5), 20);

  const prompt = `Create a professional and comprehensive educational presentation in Arabic about: "${topic}".
  Output a strictly valid JSON object.
  Total slides to generate: ${safeSlideCount}.
  
  Rules:
  - Each slide must focus on a distinct sub-topic.
  - Titles: Short and professional.
  - Bullets: Exactly 2 clear bullets per slide.
  - Math: Use simple text notation for math (e.g., x^2, sqrt(y)) for PPTX compatibility.
  - imageDescription: Detailed English prompt for a clear academic diagram/illustration.
  - speakerNotes: One helpful sentence for the presenter.`;

  try {
    const response = await ai.models.generateContent({
      model: 'gemini-3-flash-preview',
      contents: prompt,
      config: {
        responseMimeType: 'application/json',
        responseSchema: {
          type: Type.OBJECT,
          required: ["title", "slides"],
          properties: {
            title: { type: Type.STRING },
            slides: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                required: ["title", "bullets", "imageDescription"],
                properties: {
                  title: { type: Type.STRING },
                  bullets: { type: Type.ARRAY, items: { type: Type.STRING } },
                  examples: { type: Type.ARRAY, items: { type: Type.STRING } },
                  imageDescription: { type: Type.STRING },
                  speakerNotes: { type: Type.STRING }
                }
              }
            }
          }
        }
      }
    });

    const rawText = response.text;
    if (!rawText) {
      throw new Error("Empty response from AI");
    }

    const jsonStr = rawText.trim();
    return JSON.parse(jsonStr) as PresentationData;

  } catch (e) {
    console.error("Presentation generation error detail:", e);
    throw new Error("فشل في إنشاء محتوى العرض التقديمي. يرجى التأكد من أن الموضوع يسمح بتوليد هذا العدد من الشرائح.");
  }
};

export const generateSlideImage = async (prompt: string): Promise<string | null> => {
  const ai = getAiClient();
  const imagePrompt = `Minimalist professional educational vector diagram on pure white background: ${prompt}`;

  try {
    const response = await ai.models.generateContent({
      model: 'gemini-2.5-flash-image',
      contents: {
        parts: [{ text: imagePrompt }],
      },
      config: {
        imageConfig: {
          aspectRatio: "16:9",
        },
      },
    });
    return extractImageFromResponse(response);
  } catch (error: any) {
    console.error("Image generation error:", error);
    return null;
  }
};

export const generateSpeech = async (text: string): Promise<ArrayBuffer> => {
  const ai = getAiClient();
  const response = await ai.models.generateContent({
    model: 'gemini-2.5-flash-preview-tts',
    contents: { parts: [{ text: text.substring(0, 300) }] }, 
    config: {
      responseModalities: [Modality.AUDIO], 
      speechConfig: {
        voiceConfig: {
          prebuiltVoiceConfig: { voiceName: 'Puck' }, 
        },
      },
    },
  });

  const base64Audio = response.candidates?.[0]?.content?.parts?.[0]?.inlineData?.data;
  if (!base64Audio) throw new Error("No audio generated");
  
  const binaryString = window.atob(base64Audio);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes.buffer;
};
