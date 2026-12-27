import React from 'react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import { parseCitations, type CitationTarget } from '@gemini-office/shared';
import { FileText, Presentation, Table2, ExternalLink } from 'lucide-react';

interface MarkdownWithCitationsProps {
  text: string;
  onCitationClick: (target: CitationTarget) => void;
}

const CITATION_HREF_PREFIX = '#gemini-cite:';

function unwrapBacktickedCitations(markdown: string): string {
  const parts = markdown.split(/(```[\s\S]*?```)/g);
  return parts
    .map((part, idx) => {
      if (idx % 2 === 1) return part;
      return part.replace(
        /`(\[\[(?:word|excel|ppt|pdf):[^\]|`]+(?:\|[^\]`]+)?\]\])`/g,
        '$1',
      );
    })
    .join('');
}

function injectCitationLinks(markdown: string): string {
  const segments = parseCitations(unwrapBacktickedCitations(markdown));
  return segments
    .map((seg) => {
      if (seg.type === 'text') return seg.text;
      const encoded = encodeURIComponent(JSON.stringify(seg.target));
      const safeLabel = seg.target.label.replace(/[\[\]]/g, '');
      return `[${safeLabel}](${CITATION_HREF_PREFIX}${encoded})`;
    })
    .join('');
}

function CitationIcon({ host }: { host: CitationTarget['host'] }) {
  if (host === 'word') return <FileText className="w-3 h-3 shrink-0" />;
  if (host === 'excel') return <Table2 className="w-3 h-3 shrink-0" />;
  if (host === 'pdf') return <FileText className="w-3 h-3 shrink-0 text-violet-600" />;
  return <Presentation className="w-3 h-3 shrink-0" />;
}

export const MarkdownWithCitations: React.FC<MarkdownWithCitationsProps> = ({
  text,
  onCitationClick,
}) => {
  const processed = React.useMemo(() => injectCitationLinks(text), [text]);

  return (
    <div className="md-content text-[14.5px] text-black">
      <ReactMarkdown
        remarkPlugins={[remarkGfm]}
        components={{
          a: ({ href, children }) => {
            if (href && href.startsWith(CITATION_HREF_PREFIX)) {
              const raw = href.slice(CITATION_HREF_PREFIX.length);
              try {
                const target = JSON.parse(decodeURIComponent(raw)) as CitationTarget;
                const colorCls =
                  target.host === 'excel'
                    ? 'bg-emerald-50 text-black border-emerald-300 hover:bg-emerald-100'
                    : target.host === 'powerpoint'
                      ? 'bg-orange-50 text-black border-orange-300 hover:bg-orange-100'
                      : target.host === 'pdf'
                        ? 'bg-violet-50 text-black border-violet-300 hover:bg-violet-100'
                        : 'bg-blue-50 text-black border-blue-300 hover:bg-blue-100';

                return (
                  <button
                    type="button"
                    onClick={() => onCitationClick(target)}
                    title={`点击定位到 ${target.label}`}
                    className={`inline-flex items-center gap-1 px-2 py-0.5 mx-0.5 rounded-md border text-[13px] font-medium align-baseline cursor-pointer transition-colors ${colorCls}`}
                  >
                    <CitationIcon host={target.host} />
                    <span>{children}</span>
                  </button>
                );
              } catch {
                return <span>{children}</span>;
              }
            }

            return (
              <a
                href={href}
                target="_blank"
                rel="noopener noreferrer"
                className="text-black underline decoration-blue-500 hover:text-blue-700 inline-flex items-center gap-0.5"
              >
                {children}
                <ExternalLink className="w-3 h-3 inline" />
              </a>
            );
          },
        }}
      >
        {processed}
      </ReactMarkdown>
    </div>
  );
};
