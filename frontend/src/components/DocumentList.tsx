import { DocumentInfo } from "../api/client";

interface Props {
  documents: DocumentInfo[];
  selected: Set<string>;
  onToggle: (id: string) => void;
  onDelete: (id: string) => void;
}

export default function DocumentList({ documents, selected, onToggle, onDelete }: Props) {
  if (documents.length === 0) {
    return <p className="text-sm text-gray-400 px-4 py-2">No documents uploaded yet.</p>;
  }

  return (
    <ul className="divide-y divide-gray-100">
      {documents.map((doc) => (
        <li
          key={doc.doc_id}
          className={`flex items-center gap-3 px-4 py-3 cursor-pointer hover:bg-gray-50 transition-colors
            ${selected.has(doc.doc_id) ? "bg-blue-50" : ""}`}
          onClick={() => onToggle(doc.doc_id)}
        >
          <input
            type="checkbox"
            readOnly
            checked={selected.has(doc.doc_id)}
            className="accent-blue-500 w-4 h-4"
          />
          <div className="flex-1 min-w-0">
            <p className="text-sm font-medium text-gray-800 truncate">{doc.filename}</p>
            <p className="text-xs text-gray-400">{doc.num_chunks} chunks indexed</p>
          </div>
          <button
            onClick={(e) => { e.stopPropagation(); onDelete(doc.doc_id); }}
            className="text-red-400 hover:text-red-600 text-xs font-medium px-2 py-1 rounded hover:bg-red-50 transition"
          >
            ✕
          </button>
        </li>
      ))}
    </ul>
  );
}
