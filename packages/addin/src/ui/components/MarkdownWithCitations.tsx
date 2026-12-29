import React from 'react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import remarkCjkFriendly from 'remark-cjk-friendly';
import remarkMath from 'remark-math';
import rehypeKatex from 'rehype-katex';
import type { CitationTarget } from '@gemini-office/shared';
import { FileText, Presentation, Table2, ExternalLink } from 'lucide-react';
import {
  CITATION_HREF_PREFIX,
  prepareMarkdownForRender,
  remarkSafeHtmlBreaks,
} from './markdownMath';

interface MarkdownWithCitationsProps {
  text: string;
  onCitationClick: (target: CitationTarget) => void;
}

const REMARK_PLUGINS = [
  remarkGfm,
  remarkCjkFriendly,
  remarkMath,
  remarkSafeHtmlBreaks,
];

const REHYPE_PLUGINS = [[rehypeKatex, { strict: 'ignore' }] as const];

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
  const processed = React.useMemo(() => prepareMarkdownForRender(text), [text]);

  return (
    <div className="md-content text-[14.5px] text-black">
      <ReactMarkdown
        remarkPlugins={REMARK_PLUGINS}
        rehypePlugins={REHYPE_PLUGINS as never}
        components={{
          table: ({ children }) => (
            <div className="md-table-wrap">
              <table>{children}</table>
            </div>
          ),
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
                    className={`md-cite-chip inline-flex items-center gap-1 px-2 py-0.5 mx-0.5 rounded-md border text-[13px] font-medium align-baseline cursor-pointer transition-colors ${colorCls}`}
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
