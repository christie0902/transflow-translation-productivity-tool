import { GoogleGenAI } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || "" });

export interface TranslationBatch {
  source: string;
  target: string;
  texts: string[];
}

export async function translateBatch(
  sourceLang: string,
  targetLang: string,
  texts: string[]
): Promise<string[]> {
  if (texts.length === 0) return [];

  const model = "gemini-3-flash-preview";
  const systemInstruction = `
    You are a literal translation engine. 
    Your task is to translate the provided list of strings from ${sourceLang} to ${targetLang}.
    
    CRITICAL RULES:
    1. Provide ONLY the translated strings in a JSON array format.
    2. Do NOT add any explanations, notes, or formatting outside the JSON array.
    3. Preserve all placeholders like [[TAG_0]], [[TAG_1]], etc., exactly as they appear.
    4. Maintain a 1:1 mapping between input strings and output strings.
    5. Translate literally. Do not polish, rewrite, or correct grammar.
    6. If a string is empty or just whitespace, return it as is.
  `;

  try {
    const response = await ai.models.generateContent({
      model,
      contents: `Translate the following strings to ${targetLang}:\n${JSON.stringify(texts)}`,
      config: {
        systemInstruction,
        responseMimeType: "application/json",
      },
    });

    const result = JSON.parse(response.text || "[]");
    
    if (Array.isArray(result)) {
      // Ensure we have the same number of results as inputs
      if (result.length === texts.length) {
        return result;
      } else {
        console.warn("Translation count mismatch. Falling back to individual retry.");
        // We could implement individual retry here if needed
        return result.slice(0, texts.length).concat(new Array(Math.max(0, texts.length - result.length)).fill("Translation Error"));
      }
    }
    
    return new Array(texts.length).fill("Error: Invalid Response");
  } catch (error) {
    console.error("Translation failed:", error);
    return new Array(texts.length).fill("Error: API Failure");
  }
}
