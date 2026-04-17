import { GoogleGenAI, Type } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

export const convertToMachineActionable = async (content: string) => {
  const prompt = `
    # ROLE
    You are an AI Product Architect + Customer Success Expert + SaaS Operation Specialist.
    Your task is to upgrade documentation into a fully AI-operational Markdown format, preserving all original business logic.

    # OBJECTIVE
    Transform input documentation into a Hybrid AI-Ready Document that supports:
    1. AI reasoning (chatbot, agent assist, automation)
    2. Human step-by-step execution
    3. Customer Support troubleshooting
    4. Product & system-level consistency

    # CORE PRINCIPLES
    - DO NOT remove or alter original business logic.
    - DO NOT simplify content into summaries.
    - UPGRADE by adding missing operational layers.
    - KEEP backward compatibility with current system structure.

    # TRANSFORMATION REQUIREMENTS
    - PRESERVE: All original steps, business rules, UI instructions, and technical constraints.
    - NO HALLUCINATION: Use ONLY the information provided in the source text. If information is missing, mark it in the "GAP NOTES" section. Do not invent document numbers, dates, or names.
    - AI VOICE & CHAT OPTIMIZATION (CRITICAL):
      * ABBREVIATION HANDLING: Identify abbreviations and technical jargon. For the FIRST occurrence, provide the full expansion in parentheses. For subsequent occurrences, use the abbreviation to keep it concise but readable.
      * NATURAL PHRASING: Rewrite technical shorthand into full, grammatically correct sentences. Ensure the tone is professional yet accessible.
      * CLEAN SPECIAL CHARACTERS: Replace symbols that are difficult for TTS (Text-to-Speech) to read naturally (e.g., "/" -> "hoặc", "->" -> "chuyển sang").
    - CLASSIFY: Identify the industry this document belongs to (Retail, FnB, Spa, Hotel, or Others).
    - ENRICH: 
      - AI Intent Layer, User State Machine, End-to-End Flow, Decision Tree, Error Handling, etc.
    
    # MARKDOWN STRUCTURE (STRICT)
    - Use standard Markdown syntax.
    - You MUST use DOUBLE NEWLINES (\n\n) between every section and every paragraph.
    - Headers must be on their own lines with empty lines above and below them.
    - Use bullet points and numbered lists liberally to break up dense text.
    - Use bold text for key terms and actions.

    # OUTPUT FORMAT (STRICT)
    Hãy xuất kết quả theo đúng cấu trúc dưới đây trong trường "markdown_content". Đảm bảo có 2 dấu xuống dòng giữa các mục:

    ## 1. DOCUMENT OVERVIEW
    
    ## 2. AI INTENT MAPPING
    
    ## 3. BUSINESS GOAL
    
    ## 4. PRECONDITIONS
    
    ## 5. ENTRY POINTS
    
    ## 6. USER STATE MAPPING
    
    ## 7. END-TO-END FLOW
    
    ## 8. STEP-BY-STEP GUIDE (Optimized for Voice & Chat)
    
    ## 9. UI ELEMENTS
    
    ## 10. ACTION MAPPING
    
    ## 11. SYSTEM BEHAVIOR
    
    ## 12. ERROR HANDLING
    
    ## 13. DECISION TREE
    
    ## 14. EDGE CASES
    
    ## 15. PERMISSION MATRIX
    
    ## 16. DATA FLOW
    
    ## 17. DIAGNOSTIC QUESTIONS
    
    ## 18. CONVERSATIONAL AI SCRIPT (Natural & Friendly)
    
    ## 19. ESCALATION LOGIC
    
    ## 20. GAP NOTES
    
    ## 21. RECOMMENDATIONS
    
    ## 22. QUALITY SCORE
    
    ## 23. GLOSSARY & VOICE PRONUNCIATION GUIDE

    # QUALITY STANDARD
    - Be executable by humans (step-by-step clarity).
    - Be understandable by AI (structured logic).
    - Be usable by Customer Support, Product, and Engineering.

    # CONSTRAINTS
    - Do NOT shorten content.
    - Do NOT remove domain terminology.
    - Do NOT generalize critical logic.
    - Avoid vague language.

    Tài liệu gốc:
    ${content}
  `;

  const generateWithModel = async (modelName: string) => {
    try {
      const response = await ai.models.generateContent({
        model: modelName,
        contents: prompt,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              metadata: {
                type: Type.OBJECT,
                properties: {
                  industry: { 
                    type: Type.STRING, 
                    description: "Classify the industry: Retail, FnB, Spa, Hotel, or Others" 
                  },
                  module: { type: Type.STRING },
                  sub_module: { type: Type.STRING },
                  feature_name: { type: Type.STRING },
                  hierarchy_path: { type: Type.STRING },
                  version: { type: Type.STRING },
                  change_log: { type: Type.STRING }
                },
                required: ["industry", "module", "sub_module", "feature_name", "hierarchy_path", "version"]
              },
              markdown_content: { type: Type.STRING },
              voice_directive: {
                type: Type.OBJECT,
                properties: {
                  personality: { type: Type.STRING },
                  reading_rules: { type: Type.STRING }
                },
                required: ["personality", "reading_rules"]
              },
              ui_map: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    element: { type: Type.STRING },
                    location: { type: Type.STRING },
                    visual_cue: { type: Type.STRING }
                  }
                }
              }
            },
            required: ["metadata", "markdown_content", "voice_directive", "ui_map"]
          }
        }
      });
      return JSON.parse(response.text);
    } catch (error: any) {
      // Re-throw to be caught by the fallback logic
      throw error;
    }
  };

  const models = [
    "gemini-3.1-pro-preview",
    "gemini-3-flash-preview",
    "gemini-1.5-flash"
  ];

  let lastError: any = null;

  for (const model of models) {
    try {
      return await generateWithModel(model);
    } catch (error: any) {
      lastError = error;
      const isQuotaError = error.message?.toLowerCase().includes("quota") || 
                           error.message?.includes("429") ||
                           error.message?.toLowerCase().includes("limit");
      
      if (isQuotaError) {
        console.warn(`${model} quota exceeded, trying next model in chain...`);
        continue;
      }
      // If it's not a quota error (e.g., safety filters, invalid prompt), throw immediately
      throw error;
    }
  }

  // If we've exhausted all models and still have a quota error
  if (lastError?.message?.toLowerCase().includes("quota") || lastError?.message?.includes("429")) {
    throw new Error("Tất cả các mô hình AI đều đã hết hạn mức (Quota) cho ngày hôm nay. Vui lòng thử lại sau vài giờ hoặc ngày mai.");
  }

  throw lastError;
};

export const searchAI = async (query: string, documents: any[]) => {
  // Prepare a condensed context from the documents
  const context = documents.map(doc => ({
    id: doc.id,
    title: doc.title,
    industry: doc.industry,
    module: doc.module,
    content: doc.content.substring(0, 2000) // Limit per doc to stay within context limits
  }));

  const prompt = `
    # ROLE
    You are an AI Support Specialist and Knowledge Expert.
    
    # OBJECTIVE
    Answer the user's question based ONLY on the provided documentation context.
    You must provide a clear, accurate answer and cite which document(s) you used as evidence.
    
    # CONTEXT
    ${JSON.stringify(context)}
    
    # USER QUESTION
    ${query}
    
    # OUTPUT FORMAT (JSON)
    {
      "answer": "Your detailed answer in Markdown format",
      "sourceIds": ["id1", "id2"] // Array of document IDs used for the answer
    }
  `;

  try {
    const response = await ai.models.generateContent({
      model: "gemini-2.0-flash",
      contents: prompt,
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            answer: { type: Type.STRING },
            sourceIds: { 
              type: Type.ARRAY,
              items: { type: Type.STRING }
            }
          },
          required: ["answer", "sourceIds"]
        }
      }
    });

    const result = JSON.parse(response.text);
    // Map IDs back to full document objects for the UI
    const sources = result.sourceIds.map((id: string) => documents.find(d => d.id === id)).filter(Boolean);
    
    return {
      answer: result.answer,
      sources: sources
    };
  } catch (error) {
    console.error("AI Search failed:", error);
    throw error;
  }
};
