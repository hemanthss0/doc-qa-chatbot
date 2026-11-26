import axios from "axios";

const API = axios.create({ baseURL: "http://localhost:8001" });

export interface DocumentInfo {
  doc_id: string;
  filename: string;
  num_chunks: number;
}

export interface SourceChunk {
  doc_id: string;
  filename: string;
  chunk_text: string;
  page?: number;
}

export interface ChatResponse {
  answer: string;
  sources: SourceChunk[];
}

export const uploadDocument = async (file: File): Promise<DocumentInfo> => {
  const formData = new FormData();
  formData.append("file", file);
  const res = await API.post<DocumentInfo>("/api/documents/upload", formData);
  return res.data;
};

export const fetchDocuments = async (): Promise<DocumentInfo[]> => {
  const res = await API.get<DocumentInfo[]>("/api/documents/");
  return res.data;
};

export const deleteDocument = async (docId: string): Promise<void> => {
  await API.delete(`/api/documents/${docId}`);
};

export const askQuestion = async (
  question: string,
  docIds?: string[]
): Promise<ChatResponse> => {
  const res = await API.post<ChatResponse>("/api/chat/", {
    question,
    doc_ids: docIds ?? null,
  });
  return res.data;
};
