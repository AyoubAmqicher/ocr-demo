import { GoogleGenAI, Type } from "@google/genai";

const SYSTEM_PROMPT = `Tu es un Expert Opticien et Analyseur de Données. Ta mission est d'extraire et structurer les données techniques d'une commande de verres en fusionnant une image (ordonnance/notes) et un message texte client (WhatsApp).

### 🔍 RÈGLES DE FUSION PRIORITAIRES :

1. **Priorité des sources :**
   * Le "Message Client" (texte) est PRIORITAIRE sur l'image pour les choix commerciaux : Matière (material), Traitement/Teinte (tint_coating).
   * L'image est PRIORITAIRE pour les corrections médicales (Sphère, Cylindre, Axe), sauf si le texte mentionne explicitement une correction d'erreur.

2. **Règles Techniques :**
   * "Plan" ou "Plano" -> "0.00".
   * Syntaxe Inversée : Si "(-0.50 à 90°) +2.00", alors Sphère = +2.00 et Cylindre = -0.50.
   * Signes (+/-) : Sois extrêmement vigilant.
   * Prismes : Si mentionnés (ex: 2 Dioptries base externe), remplis le champ "prism".

3. **Nettoyage (Maroc/Maghreb) :**
   * Corrige phonétiquement les noms (ex: "Berrada", "El Alami").

4. **Commentaires :**
   * Résume les instructions spécifiques du message texte dans "comments".`;

export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ error: "Method not allowed" });
  }

  try {
    const { base64Image, clientMessage } = req.body || {};

    if (!base64Image) {
      return res.status(400).json({ error: "Missing base64Image" });
    }

    const apiKey = process.env.API_KEY;
    if (!apiKey) {
      return res.status(500).json({ error: "Missing API_KEY env var" });
    }

    const ai = new GoogleGenAI({ apiKey });
    const data = base64Image.split(",")[1] || base64Image;

    const promptParts = [
      { inlineData: { mimeType: "image/jpeg", data } },
      { text: `MESSAGE CLIENT WHATSAPP : "${clientMessage || "Aucun message fourni"}"` },
      { text: SYSTEM_PROMPT },
    ];

    const response = await ai.models.generateContent({
      model: "gemini-3-pro-preview",
      contents: { parts: promptParts },
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            order_info: {
              type: Type.OBJECT,
              properties: {
                patient_name: { type: Type.STRING },
                lens_type: { type: Type.STRING },
                material: { type: Type.STRING },
                tint_coating: { type: Type.STRING },
                comments: { type: Type.STRING },
              },
              required: ["patient_name", "lens_type", "material", "tint_coating", "comments"],
            },
            measurements: {
              type: Type.OBJECT,
              properties: {
                mounting_height_mm: { type: Type.NUMBER },
                pupillary_distance_mm: { type: Type.NUMBER },
              },
              required: ["mounting_height_mm", "pupillary_distance_mm"],
            },
            correction: {
              type: Type.OBJECT,
              properties: {
                OD: {
                  type: Type.OBJECT,
                  properties: {
                    sph: { type: Type.STRING },
                    cyl: { type: Type.STRING },
                    axis: { type: Type.NUMBER },
                    add: { type: Type.STRING },
                    prism: { type: Type.STRING, nullable: true },
                  },
                  required: ["sph", "cyl", "axis", "add"],
                },
                OG: {
                  type: Type.OBJECT,
                  properties: {
                    sph: { type: Type.STRING },
                    cyl: { type: Type.STRING },
                    axis: { type: Type.NUMBER },
                    add: { type: Type.STRING },
                    prism: { type: Type.STRING, nullable: true },
                  },
                  required: ["sph", "cyl", "axis", "add"],
                },
              },
              required: ["OD", "OG"],
            },
          },
          required: ["order_info", "measurements", "correction"],
        },
      },
    });

    const text = response.text;
    if (!text) throw new Error("Empty response from Gemini");

    // Return the parsed JSON
    return res.status(200).json(JSON.parse(text));
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: "OCR extraction failed", details: String(err) });
  }
}
