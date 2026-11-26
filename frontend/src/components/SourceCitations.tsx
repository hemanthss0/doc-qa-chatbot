import { SourceChunk } from "../api/client";

interface Props {
  sources: SourceChunk[];
}

export default function SourceCitations({ sources }: Props) {
  if (!sources.length) return null;

  return (
    <div className="mt-3 border-t border-gray-100 pt-3">
      <p className="text-xs font-semibold text-gray-500 uppercase tracking-wide mb-2">Sources</p>
      <div className="space-y-2">
        {sources.map((s, i) => (
          <details key={i} className="group" open={i === 0}>
            <summary className="cursor-pointer text-xs text-blue-600 hover:underline list-none flex items-center gap-1">
              <span>📎</span>
              <span>{s.filename}{s.page ? ` · p.${s.page}` : ""}</span>
              <span className="ml-auto text-gray-400 group-open:rotate-90 transition-transform">▶</span>
            </summary>
            <p className="mt-1 text-xs text-gray-600 bg-gray-50 rounded p-2 leading-relaxed whitespace-pre-wrap">
              {s.chunk_text}
            </p>
          </details>
        ))}
      </div>
    </div>
  );
}
