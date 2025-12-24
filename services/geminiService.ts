import { GoogleGenAI } from "@google/genai";
import { ArchivedFile } from "../types";

// Initialize Gemini Client
const getClient = () => {
  const apiKey = process.env.API_KEY;
  if (!apiKey) return null;
  return new GoogleGenAI({ apiKey });
};

export const generateSmartTags = async (fileName: string, description: string): Promise<string[]> => {
  const client = getClient();
  if (!client) return ["عام"];

  try {
    const prompt = `
      لديك ملف بالاسم: "${fileName}"
      والوصف: "${description}"
      
      قم بإنشاء قائمة بـ 3 إلى 5 وسوم (Tags) قصيرة باللغة العربية تصنف هذا الملف لتسهيل البحث عنه لاحقاً.
      أرجع النتيجة بصيغة JSON فقط مصفوفة نصوص.
      مثال: ["مالية", "رواتب", "2024"]
    `;

    const response = await client.models.generateContent({
      model: "gemini-2.5-flash",
      contents: prompt,
      config: {
        responseMimeType: "application/json",
      }
    });

    const text = response.text;
    if (!text) return ["عام"];
    return JSON.parse(text) as string[];
  } catch (error) {
    console.error("Gemini tagging error:", error);
    return ["ملف", "جديد"];
  }
};

export const smartSearch = async (query: string, files: ArchivedFile[]): Promise<string[]> => {
  const client = getClient();
  if (!client) return [];

  // Simplify file list for token efficiency, now including Content Snippet
  const fileContext = files.map(f => ({
    id: f.id,
    name: f.name,
    description: f.description,
    tags: f.tags.join(", "),
    contentPreview: f.contentSnippet ? f.contentSnippet.substring(0, 1000) : "المحتوى غير متوفر كنص",
    date: f.uploadDate
  }));

  try {
    const prompt = `
      أنت مساعد أرشيف ذكي ومحرك بحث دلالي. المستخدم يبحث عن: "${query}"
      
      إليك قائمة الملفات المتوفرة في الأرشيف (بما في ذلك مقتطفات من محتواها):
      ${JSON.stringify(fileContext)}
      
      المهمة:
      حدد معرفات (ids) الملفات الأكثر صلة ببحث المستخدم.
      يجب أن تبحث في:
      1. اسم الملف
      2. وصف الملف
      3. الوسوم (Tags)
      4. **مقتطفات المحتوى (Content Preview)** - هذا مهم جداً للعثور على معلومات داخل الملفات.
      
      حاول الاستنتاج بذكاء. مثلاً إذا بحث المستخدم عن "أحمد"، ابحث عن هذا الاسم داخل مقتطفات المحتوى.
      
      أرجع النتيجة بصيغة JSON فقط: مصفوفة من معرفات الملفات (strings).
      مثال: ["id1", "id2"]
      إذا لم تجد أي تطابق، أرجع [].
    `;

    const response = await client.models.generateContent({
      model: "gemini-2.5-flash",
      contents: prompt,
      config: {
        responseMimeType: "application/json",
      }
    });

    const text = response.text;
    if (!text) return [];
    return JSON.parse(text) as string[];
  } catch (error) {
    console.error("Gemini search error:", error);
    return [];
  }
};