import { PrescriptionResult } from "../types";

export const analyzePrescription = async (
  base64Image: string,
  clientMessage: string
): Promise<PrescriptionResult> => {
  const res = await fetch("/api/ocr", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ base64Image, clientMessage }),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error || "Server error");
  }

  return (await res.json()) as PrescriptionResult;
};
