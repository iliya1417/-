import React, { useState } from 'react';
import { ChevronDown, ChevronLeft, Maximize2 } from 'lucide-react';

export type CollapsibleCardSize = 'sm' | 'md' | 'lg' | 'auto';
export type CollapsibleCardAccent =
  | 'slate'
  | 'teal'
  | 'indigo'
  | 'amber'
  | 'emerald'
  | 'sky'
  | 'violet'
  | 'rose'
  | 'cyan';

interface CollapsibleCardProps {
  id?: string;
  title: string;
  subtitle?: string;
  badge?: React.ReactNode;
  headerActions?: React.ReactNode;
  defaultOpen?: boolean;
  open?: boolean;
  onOpenChange?: (open: boolean) => void;
  resizable?: boolean;
  defaultSize?: CollapsibleCardSize;
  accent?: CollapsibleCardAccent;
  stickyBody?: boolean;
  className?: string;
  bodyClassName?: string;
  children: React.ReactNode;
}

const ACCENT_SECTION_CLASSES: Record<CollapsibleCardAccent, string> = {
  slate: 'bg-white border border-slate-200 shadow-xs',
  teal: 'bg-white border border-teal-200/90 shadow-xs',
  indigo: 'bg-white border border-indigo-200/90 shadow-xs',
  amber: 'bg-white border border-amber-200/90 shadow-xs',
  emerald: 'bg-white border border-emerald-200/90 shadow-xs',
  sky: 'bg-white border border-sky-200/90 shadow-xs',
  violet: 'bg-white border border-violet-200/90 shadow-xs',
  rose: 'bg-white border border-rose-200/90 shadow-xs',
  cyan: 'bg-white border border-cyan-200/90 shadow-xs',
};

const ACCENT_HEADER_CLASSES: Record<CollapsibleCardAccent, string> = {
  slate: 'border-b border-slate-200/80 bg-gradient-to-l from-slate-50 to-white',
  teal: 'border-b border-teal-200/80 bg-gradient-to-l from-teal-50/90 to-white',
  indigo: 'border-b border-indigo-200/80 bg-gradient-to-l from-indigo-50/90 to-white',
  amber: 'border-b border-amber-200/80 bg-gradient-to-l from-amber-50/90 to-white',
  emerald: 'border-b border-emerald-200/80 bg-gradient-to-l from-emerald-50/90 to-white',
  sky: 'border-b border-sky-200/80 bg-gradient-to-l from-sky-50/90 to-white',
  violet: 'border-b border-violet-200/80 bg-gradient-to-l from-violet-50/90 to-white',
  rose: 'border-b border-rose-200/80 bg-gradient-to-l from-rose-50/90 to-white',
  cyan: 'border-b border-cyan-200/80 bg-gradient-to-l from-cyan-50/90 to-white',
};

const ACCENT_TITLE_CLASSES: Record<CollapsibleCardAccent, string> = {
  slate: 'text-slate-900 group-hover:text-teal-900',
  teal: 'text-teal-950 group-hover:text-teal-800',
  indigo: 'text-indigo-950 group-hover:text-indigo-800',
  amber: 'text-amber-950 group-hover:text-amber-800',
  emerald: 'text-emerald-950 group-hover:text-emerald-800',
  sky: 'text-sky-950 group-hover:text-sky-800',
  violet: 'text-violet-950 group-hover:text-violet-800',
  rose: 'text-rose-950 group-hover:text-rose-800',
  cyan: 'text-cyan-950 group-hover:text-cyan-800',
};

const ACCENT_CHEVRON_CLASSES: Record<CollapsibleCardAccent, string> = {
  slate: 'border-slate-200 text-slate-600 group-hover:text-teal-800 group-hover:border-teal-300',
  teal: 'border-teal-200 text-teal-700 group-hover:bg-teal-50',
  indigo: 'border-indigo-200 text-indigo-700 group-hover:bg-indigo-50',
  amber: 'border-amber-200 text-amber-700 group-hover:bg-amber-50',
  emerald: 'border-emerald-200 text-emerald-700 group-hover:bg-emerald-50',
  sky: 'border-sky-200 text-sky-700 group-hover:bg-sky-50',
  violet: 'border-violet-200 text-violet-700 group-hover:bg-violet-50',
  rose: 'border-rose-200 text-rose-700 group-hover:bg-rose-50',
  cyan: 'border-cyan-200 text-cyan-700 group-hover:bg-cyan-50',
};

const SIZE_LABELS: Record<CollapsibleCardSize, string> = {
  sm: 'کوچک',
  md: 'متوسط',
  lg: 'بزرگ',
  auto: 'کامل',
};

const SIZE_MAX_HEIGHT_CLASSES: Record<CollapsibleCardSize, string> = {
  sm: 'max-h-56 overflow-auto',
  md: 'max-h-[360px] overflow-auto',
  lg: 'max-h-[560px] overflow-auto',
  auto: 'overflow-x-auto',
};

export const CollapsibleCard: React.FC<CollapsibleCardProps> = ({
  id,
  title,
  subtitle,
  badge,
  headerActions,
  defaultOpen = true,
  open,
  onOpenChange,
  resizable = true,
  defaultSize = 'auto',
  accent = 'slate',
  stickyBody = false,
  className = '',
  bodyClassName = '',
  children,
}) => {
  const [internalOpen, setInternalOpen] = useState<boolean>(defaultOpen);
  const isOpen = open !== undefined ? open : internalOpen;
  const toggleOpen = () => {
    const next = !isOpen;
    if (open === undefined) {
      setInternalOpen(next);
    }
    onOpenChange?.(next);
  };
  const [size, setSize] = useState<CollapsibleCardSize>(defaultSize);

  return (
    <section
      id={id}
      aria-label={title}
      className={`${ACCENT_SECTION_CLASSES[accent]} rounded-xl ${
        stickyBody ? 'overflow-x-clip' : 'overflow-hidden'
      } ${className}`}
    >
      <div
        className={`px-3.5 sm:px-4 py-2.5 ${ACCENT_HEADER_CLASSES[accent]} flex flex-wrap items-center justify-between gap-2`}
      >
        <button
          type="button"
          aria-expanded={isOpen}
          onClick={toggleOpen}
          className="flex items-center gap-2 text-right group min-w-[200px] flex-1 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-teal-600/30 rounded"
        >
          <span
            className={`p-1 rounded-md bg-white border transition-colors shrink-0 ${ACCENT_CHEVRON_CLASSES[accent]}`}
          >
            {isOpen ? (
              <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
            ) : (
              <ChevronLeft className="w-3.5 h-3.5" aria-hidden="true" />
            )}
          </span>
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2
                className={`text-[13px] sm:text-sm font-bold transition-colors ${ACCENT_TITLE_CLASSES[accent]}`}
              >
                {title}
              </h2>
              {badge}
            </div>
            {subtitle && (
              <p className="text-[11px] text-slate-500 mt-0.5 leading-snug line-clamp-1">
                {subtitle}
              </p>
            )}
          </div>
        </button>

        <div className="flex flex-wrap items-center gap-1.5 max-w-full">
          {isOpen && resizable && (
            <div
              className="inline-flex items-center gap-0.5 p-0.5 bg-white/80 border border-slate-200 rounded-md"
              role="group"
              aria-label={`تنظیم اندازه کادر ${title}`}
            >
              <Maximize2
                className="w-3 h-3 text-slate-400 mx-1 hidden sm:inline"
                aria-hidden="true"
              />
              {(['sm', 'md', 'lg', 'auto'] as CollapsibleCardSize[]).map(
                (preset) => (
                  <button
                    key={preset}
                    type="button"
                    onClick={() => setSize(preset)}
                    className={`px-2 py-0.5 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                      size === preset
                        ? 'bg-slate-900 text-white shadow-2xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {SIZE_LABELS[preset]}
                  </button>
                )
              )}
            </div>
          )}
          {headerActions}
        </div>
      </div>

      {isOpen && (
        <div
          className={`${
            stickyBody && size === 'auto' ? '' : SIZE_MAX_HEIGHT_CLASSES[size]
          } ${resizable ? 'resize-y min-h-[60px]' : ''} ${bodyClassName}`}
        >
          {children}
        </div>
      )}
    </section>
  );
};
