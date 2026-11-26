import { useState, useEffect, useRef } from "react";
import FileUpload from "../components/FileUpload";
import DocumentList from "../components/DocumentList";
import ChatWindow from "../components/ChatWindow";
import { DocumentInfo, ChatResponse, fetchDocuments, deleteDocument, askQuestion } from "../api/client";

interface Message {
  role: "user" | "assistant";
  text: string;
  sources?: ChatResponse["sources"];
}

export default function App() {
  const [documents, setDocuments] = useState<DocumentInfo[]>([]);
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [messages, setMessages] = useState<Message[]>([]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const bottomRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const isDemo = new URLSearchParams(window.location.search).get("demo") === "true";
    if (isDemo) {
      setDocuments([
        { doc_id: "demo-1", filename: "Employee_Handbook_2026.pdf", num_chunks: 14 },
        { doc_id: "demo-2", filename: "Vendor_SLA_Agreement.docx", num_chunks: 8 },
        { doc_id: "demo-3", filename: "Financial_Report_Q3.pdf", num_chunks: 22 },
      ]);
      setSelected(new Set(["demo-1"]));
      setMessages([
        {
          role: "user",
          text: "What is the annual paid time off (PTO) policy and how many sick leaves are allotted per year?"
        },
        {
          role: "assistant",
          text: "Based on 'Employee_Handbook_2026.pdf':\n\n• Paid Time Off (PTO): Full-time employees receive 20 days of paid vacation annually, accrued at 1.67 days per month.\n• Sick Leave: Employees are allotted 10 dedicated sick leave days per calendar year. Doctor certification is required for absences exceeding 3 consecutive business days.\n• Carryover Limit: A maximum of 5 unused PTO days can be rolled over into the subsequent fiscal year.",
          sources: [
            {
              doc_id: "demo-1",
              filename: "Employee_Handbook_2026.pdf",
              chunk_text: "Section 4.2 - Leave & Benefits: All permanent employees are entitled to 20 days of Paid Time Off (PTO) per calendar year, accruing on a monthly basis. In addition, 10 days of paid sick leave are provided annually. Unused PTO may be carried over up to a maximum cap of 5 days.",
              page: 12
            },
            {
              doc_id: "demo-1",
              filename: "Employee_Handbook_2026.pdf",
              chunk_text: "Section 4.5 - Verification Protocol: Sick leave exceeding three consecutive days requires formal documentation from a certified medical practitioner submitted to HR.",
              page: 13
            }
          ]
        }
      ]);
      return;
    }
    fetchDocuments().then(setDocuments).catch(console.error);
  }, []);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages, loading]);

  const handleUploaded = (doc: DocumentInfo) => {
    setDocuments((prev) => [...prev, doc]);
  };

  const handleToggle = (id: string) => {
    setSelected((prev) => {
      const next = new Set(prev);
      next.has(id) ? next.delete(id) : next.add(id);
      return next;
    });
  };

  const handleDelete = async (id: string) => {
    await deleteDocument(id);
    setDocuments((prev) => prev.filter((d) => d.doc_id !== id));
    setSelected((prev) => { const n = new Set(prev); n.delete(id); return n; });
  };

  const handleSend = async () => {
    if (!input.trim() || loading) return;
    const question = input.trim();
    setInput("");
    setMessages((prev) => [...prev, { role: "user", text: question }]);
    setLoading(true);
    try {
      const docIds = selected.size > 0 ? Array.from(selected) : undefined;
      const res = await askQuestion(question, docIds);
      setMessages((prev) => [...prev, { role: "assistant", text: res.answer, sources: res.sources }]);
    } catch {
      setMessages((prev) => [...prev, { role: "assistant", text: "⚠️ Error getting answer. Is the backend running?" }]);
    } finally {
      setLoading(false);
    }
  };

  const allSelected = documents.length > 0 && selected.size === documents.length;

  return (
    <div className="flex h-screen bg-gray-100 font-sans">
      {/* Sidebar */}
      <aside className="w-72 flex-shrink-0 bg-white border-r border-gray-200 flex flex-col shadow-sm">
        <div className="p-4 border-b border-gray-100">
          <h1 className="text-lg font-bold text-gray-800">📄 Doc Q&A</h1>
          <p className="text-xs text-gray-400 mt-0.5">Powered by Gemini + RAG</p>
        </div>
        <FileUpload onUploaded={handleUploaded} />
        <div className="px-4 py-2 flex items-center justify-between border-t border-gray-100">
          <span className="text-xs font-semibold text-gray-500 uppercase tracking-wide">
            Documents ({documents.length})
          </span>
          {documents.length > 0 && (
            <button
              onClick={() =>
                setSelected(allSelected ? new Set() : new Set(documents.map((d) => d.doc_id)))
              }
              className="text-xs text-blue-500 hover:underline"
            >
              {allSelected ? "Deselect all" : "Select all"}
            </button>
          )}
        </div>
        <div className="flex-1 overflow-y-auto">
          <DocumentList
            documents={documents}
            selected={selected}
            onToggle={handleToggle}
            onDelete={handleDelete}
          />
        </div>
        {selected.size > 0 && (
          <div className="p-3 border-t border-gray-100 bg-blue-50">
            <p className="text-xs text-blue-600">
              🔍 Searching {selected.size} selected doc{selected.size > 1 ? "s" : ""}
            </p>
          </div>
        )}
        {selected.size === 0 && documents.length > 0 && (
          <div className="p-3 border-t border-gray-100 bg-yellow-50">
            <p className="text-xs text-yellow-700">🌐 Searching all documents</p>
          </div>
        )}
      </aside>

      {/* Main chat area */}
      <main className="flex-1 flex flex-col">
        <ChatWindow messages={messages} loading={loading} />
        <div ref={bottomRef} />
        {/* Input bar */}
        <div className="border-t border-gray-200 bg-white p-4">
          <div className="flex gap-3 items-center max-w-4xl mx-auto">
            <input
              className="flex-1 border border-gray-300 rounded-xl px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400 transition"
              placeholder="Ask a question about your documents…"
              value={input}
              onChange={(e) => setInput(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && !e.shiftKey && handleSend()}
              disabled={loading || documents.length === 0}
            />
            <button
              onClick={handleSend}
              disabled={loading || !input.trim() || documents.length === 0}
              className="bg-blue-500 hover:bg-blue-600 disabled:bg-gray-300 text-white px-5 py-3 rounded-xl text-sm font-medium transition"
            >
              Send
            </button>
          </div>
          {documents.length === 0 && (
            <p className="text-xs text-center text-gray-400 mt-2">Upload a document to start chatting.</p>
          )}
        </div>
      </main>
    </div>
  );
}
