import { NextRequest, NextResponse } from "next/server";
import mammoth from "mammoth";
const pdfParse = require("pdf-parse");

export async function POST(req: NextRequest) {
  try {
    const formData = await req.formData();
    const file = formData.get("file") as File;
    
    if (!file) {
      return NextResponse.json({ error: "Nenhum arquivo enviado" }, { status: 400 });
    }

    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    const arrayBuffer = await file.arrayBuffer();
    const buffer = Buffer.from(arrayBuffer);
    
    let text = "";

    if (ext === "pdf") {
      const data = await pdfParse(buffer);
      text = data.text;
    } else if (ext === "docx" || ext === "doc") {
      // mammoth usually handles docx, doc support is limited but we try
      const result = await mammoth.extractRawText({ buffer });
      text = result.value;
    } else {
      // For all other types, attempt to read as utf-8 string
      text = buffer.toString("utf-8");
    }

    return NextResponse.json({ text });
  } catch (err: any) {
    console.error("Erro na extração:", err);
    return NextResponse.json({ error: err.message || "Erro na extração do texto" }, { status: 500 });
  }
}
