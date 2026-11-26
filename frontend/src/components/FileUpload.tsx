import React, { useCallback, useState } from "react";
import { uploadDocument, DocumentInfo } from "../api/client";

interface Props {
  onUploaded: (doc: DocumentInfo) => void;
}

export default function FileUpload({ onUploaded }: Props) {
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [error, setError] = useState("");

  const handleFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    setError("");
    for (const file of Array.from(files)) {
      setUploading(true);
      try {
        const doc = await uploadDocument(file);
        onUploaded(doc);
      } catch (e: any) {
        setError(e?.response?.data?.detail ?? "Upload failed.");
      } finally {
        setUploading(false);
      }
    }
  };

  const onDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault();
      setDragging(false);
      handleFiles(e.dataTransfer.files);
    },
    []
  );

  return (
    <div className="p-4">
      <label
        onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        onDrop={onDrop}
        className={`flex flex-col items-center justify-center w-full h-36 border-2 border-dashed rounded-xl cursor-pointer transition-colors
          ${dragging ? "border-blue-500 bg-blue-50" : "border-gray-300 bg-gray-50 hover:bg-gray-100"}`}
      >
        <input
          type="file"
          multiple
          accept=".pdf,.docx,.doc,.txt"
          className="hidden"
          onChange={(e) => handleFiles(e.target.files)}
        />
        <span className="text-3xl mb-2">📄</span>
        <span className="text-sm text-gray-600">
          {uploading ? "Uploading & indexing…" : "Drop files or click to upload"}
        </span>
        <span className="text-xs text-gray-400 mt-1">PDF, DOCX, TXT</span>
      </label>
      {error && <p className="text-red-500 text-sm mt-2">{error}</p>}
    </div>
  );
}
