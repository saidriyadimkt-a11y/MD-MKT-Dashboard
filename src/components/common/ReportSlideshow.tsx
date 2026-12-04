import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  Maximize2,
  Minimize2,
  Moon,
  Pause,
  Play,
  Presentation,
  Sun,
  X,
} from 'lucide-react';
import { useRetailStore } from '../../context/RetailStoreContext';

export interface ReportSlideItem {
  id: string;
  title: string;
  subtitle?: string;
  content: React.ReactNode;
}

interface ReportSlideProps {
  id: string;
  title: string;
  subtitle?: string;
  children: React.ReactNode;
}

export const ReportSlide: React.FC<ReportSlideProps> = ({ children }) => {
  return <>{children}</>;
};

interface SlideshowTriggerButtonProps {
  onClick: () => void;
  label?: string;
  disabled?: boolean;
  className?: string;
}

export const SlideshowTriggerButton: React.FC<SlideshowTriggerButtonProps> = ({
  onClick,
  label = 'Slide Show',
  disabled = false,
  className = '',
}) => {
  return (
    <button
      type="button"
      onClick={onClick}
      disabled={disabled}
      title="Mulai Presentasi Slide Report"
      className={`no-print inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-[#D4CCB0] dark:border-slate-700 bg-[#FAF5E4] hover:bg-[#DDD5B8] dark:bg-slate-800 dark:hover:bg-slate-700 text-[#5C4E0E] dark:text-slate-100 text-xs sm:text-sm font-semibold transition-colors whitespace-nowrap shrink-0 disabled:opacity-50 disabled:cursor-not-allowed ${className}`}
    >
      <Presentation className="w-4 h-4 text-[#7A6A22] dark:text-indigo-400 shrink-0" />
      <span>{label}</span>
    </button>
  );
};

interface ReportSlideDeckProps {
  isOpen: boolean;
  onClose: () => void;
  reportTitle: string;
  reportSubtitle?: string;
  initialSlideIndex?: number;
  presentationSlides?: ReportSlideItem[];
  children: React.ReactNode;
}

export const ReportSlideDeck: React.FC<ReportSlideDeckProps> = ({
  isOpen,
  onClose,
  reportTitle,
  reportSubtitle,
  initialSlideIndex = 0,
  presentationSlides,
  children,
}) => {
  const { settings, updateSettings } = useRetailStore();
  const overlayRef = useRef<HTMLDivElement | null>(null);
  const enteredFullscreenRef = useRef(false);

  const [activeIndex, setActiveIndex] = useState(initialSlideIndex);
  const [isAutoPlay, setIsAutoPlay] = useState(false);
  const [autoIntervalSec, setAutoIntervalSec] = useState<number>(10);
  const [isFullscreen, setIsFullscreen] = useState(false);

  const slides = useMemo<ReportSlideItem[]>(() => {
    if (presentationSlides && presentationSlides.length > 0) {
      return presentationSlides;
    }
    const collected: ReportSlideItem[] = [];
    React.Children.forEach(children, (child, idx) => {
      if (!React.isValidElement<ReportSlideProps>(child)) return;
      const props = child.props;
      if (props && typeof props.title === 'string') {
        collected.push({
          id: props.id || `slide-${idx}`,
          title: props.title,
          subtitle: props.subtitle,
          content: props.children,
        });
      }
    });
    return collected;
  }, [presentationSlides, children]);

  const totalSlides = slides.length;
  const safeIndex =
    totalSlides > 0 ? Math.max(0, Math.min(activeIndex, totalSlides - 1)) : 0;
  const currentSlide = slides[safeIndex];

  // Reset initial slide when opening
  useEffect(() => {
    if (isOpen) {
      setActiveIndex(
        Math.max(0, Math.min(initialSlideIndex, Math.max(0, totalSlides - 1)))
      );
      setIsAutoPlay(false);
    } else if (enteredFullscreenRef.current && document.fullscreenElement) {
      enteredFullscreenRef.current = false;
      void document.exitFullscreen().catch(() => {});
    }
  }, [isOpen, initialSlideIndex, totalSlides]);

  // Lock body scroll while presentation overlay is active
  useEffect(() => {
    if (!isOpen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => {
      document.body.style.overflow = prevOverflow;
    };
  }, [isOpen]);

  // Track native fullscreen changes
  useEffect(() => {
    const onFsChange = () => {
      const active = Boolean(document.fullscreenElement);
      setIsFullscreen(active);
      if (!active) {
        enteredFullscreenRef.current = false;
      }
    };
    document.addEventListener('fullscreenchange', onFsChange);
    return () => document.removeEventListener('fullscreenchange', onFsChange);
  }, []);

  // Auto-play timer
  useEffect(() => {
    if (!isOpen || !isAutoPlay || totalSlides <= 1) return;
    const timer = window.setInterval(() => {
      setActiveIndex((prev) => (prev + 1) % totalSlides);
    }, autoIntervalSec * 1000);
    return () => window.clearInterval(timer);
  }, [isOpen, isAutoPlay, autoIntervalSec, totalSlides]);

  const handleToggleFullscreen = async () => {
    try {
      if (!document.fullscreenElement) {
        const target = overlayRef.current ?? document.documentElement;
        await target.requestFullscreen();
        enteredFullscreenRef.current = true;
      } else {
        enteredFullscreenRef.current = false;
        await document.exitFullscreen();
      }
    } catch {
      // Ignore iframe fullscreen restrictions cleanly
    }
  };

  // Keyboard navigation while presentation is open
  useEffect(() => {
    if (!isOpen || totalSlides === 0) return;

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
        return;
      }

      const target = e.target as HTMLElement | null;
      const tagName = target?.tagName?.toUpperCase();
      const isEditing =
        tagName === 'INPUT' ||
        tagName === 'TEXTAREA' ||
        tagName === 'SELECT' ||
        Boolean(target?.isContentEditable);

      if (isEditing) return;

      if (e.key === 'ArrowRight' || e.key === 'PageDown') {
        e.preventDefault();
        setActiveIndex((prev) => (prev + 1) % totalSlides);
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        setActiveIndex((prev) => (prev - 1 + totalSlides) % totalSlides);
      } else if (e.key === 'Home') {
        e.preventDefault();
        setActiveIndex(0);
      } else if (e.key === 'End') {
        e.preventDefault();
        setActiveIndex(totalSlides - 1);
      } else if (e.key === ' ') {
        e.preventDefault();
        setIsAutoPlay((prev) => !prev);
      } else if (e.key === 'f' || e.key === 'F') {
        e.preventDefault();
        void handleToggleFullscreen();
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, totalSlides, onClose]);

  if (!isOpen || !currentSlide) {
    return <div className="space-y-5">{children}</div>;
  }

  const progressPct = totalSlides > 0 ? ((safeIndex + 1) / totalSlides) * 100 : 100;

  return (
    <div
      ref={overlayRef}
      role="dialog"
      aria-modal="true"
      aria-label={`Presentasi Slide ${reportTitle}`}
      className="fixed inset-0 z-[90] flex flex-col bg-[#FDF9EC] dark:bg-slate-950 text-slate-900 dark:text-slate-100 no-print"
    >
      {/* Top Presenter Bar */}
      <header className="shrink-0 bg-[#DDD5B8] dark:bg-slate-900/95 border-b border-[#C9C09D] dark:border-slate-800 px-4 sm:px-6 py-2.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5 min-w-0">
          <span className="w-8 h-8 rounded-xl bg-[#FDF9EC] dark:bg-slate-800 border border-[#C9C09D] dark:border-slate-700 flex items-center justify-center shrink-0 text-[#5C4E0E] dark:text-indigo-400">
            <Presentation className="w-4 h-4" />
          </span>
          <div className="min-w-0">
            <div className="flex items-center gap-2 text-xs sm:text-sm font-bold text-[#5C4E0E] dark:text-white truncate">
              <span className="truncate">{reportTitle}</span>
              <span aria-hidden="true" className="opacity-45">
                ·
              </span>
              <span className="font-mono-num tabular-nums shrink-0 text-[#7A6A22] dark:text-indigo-300">
                Slide {safeIndex + 1}/{totalSlides}
              </span>
            </div>
            {reportSubtitle && (
              <p className="text-[11px] text-[#7A6A22] dark:text-slate-400 truncate">
                {reportSubtitle}
              </p>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5 sm:gap-2 shrink-0">
          {/* Direct Slide Jump */}
          <select
            value={safeIndex}
            onChange={(e) => setActiveIndex(Number(e.target.value))}
            aria-label="Pilih Slide Presentasi"
            className="max-w-[190px] sm:max-w-[240px] px-2.5 py-1.5 rounded-xl border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-xs font-semibold text-[#5C4E0E] dark:text-slate-100 outline-none cursor-pointer"
          >
            {slides.map((s, idx) => (
              <option key={s.id} value={idx}>
                {idx + 1}. {s.title}
              </option>
            ))}
          </select>

          {/* Prev / Next Navigation */}
          <div className="inline-flex items-center rounded-xl border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 p-0.5">
            <button
              type="button"
              onClick={() => setActiveIndex((prev) => (prev - 1 + totalSlides) % totalSlides)}
              disabled={totalSlides <= 1}
              title="Slide Sebelumnya (Panah Kiri)"
              aria-label="Slide Sebelumnya"
              className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 disabled:opacity-40 transition-colors"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <span className="px-2 text-xs font-mono-num tabular-nums font-bold text-[#5C4E0E] dark:text-slate-200 whitespace-nowrap">
              {String(safeIndex + 1).padStart(2, '0')} / {String(totalSlides).padStart(2, '0')}
            </span>
            <button
              type="button"
              onClick={() => setActiveIndex((prev) => (prev + 1) % totalSlides)}
              disabled={totalSlides <= 1}
              title="Slide Berikutnya (Panah Kanan)"
              aria-label="Slide Berikutnya"
              className="p-1.5 rounded-lg text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700 disabled:opacity-40 transition-colors"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          {/* Auto-Play Control */}
          {totalSlides > 1 && (
            <div className="inline-flex items-center rounded-xl border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 p-0.5">
              <button
                type="button"
                onClick={() => setIsAutoPlay((prev) => !prev)}
                title={isAutoPlay ? 'Jeda Auto-Play (Spasi)' : 'Putar Otomatis (Spasi)'}
                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors whitespace-nowrap ${
                  isAutoPlay
                    ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                    : 'text-[#5C4E0E] dark:text-slate-200 hover:bg-[#DDD5B8]/60 dark:hover:bg-slate-700'
                }`}
              >
                {isAutoPlay ? <Pause className="w-3.5 h-3.5" /> : <Play className="w-3.5 h-3.5" />}
                <span className="hidden md:inline">{isAutoPlay ? 'Jeda' : 'Putar'}</span>
              </button>
              <select
                value={autoIntervalSec}
                onChange={(e) => setAutoIntervalSec(Number(e.target.value))}
                aria-label="Durasi Pergantian Slide Otomatis"
                className="px-1.5 py-1 bg-transparent text-[11px] font-mono-num font-semibold text-[#5C4E0E] dark:text-slate-300 outline-none cursor-pointer"
              >
                <option value={5}>5d</option>
                <option value={10}>10d</option>
                <option value={15}>15d</option>
                <option value={30}>30d</option>
              </select>
            </div>
          )}

          {/* Theme Switch */}
          <button
            type="button"
            onClick={() =>
              updateSettings({ themeMode: settings.themeMode === 'dark' ? 'light' : 'dark' })
            }
            title={settings.themeMode === 'dark' ? 'Ubah ke Mode Cerah' : 'Ubah ke Mode Gelap'}
            aria-label="Ubah Tema Presentasi"
            className="p-2 rounded-xl border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 transition-colors shrink-0"
          >
            {settings.themeMode === 'dark' ? (
              <Sun className="w-4 h-4" />
            ) : (
              <Moon className="w-4 h-4" />
            )}
          </button>

          {/* Fullscreen Button */}
          <button
            type="button"
            onClick={() => void handleToggleFullscreen()}
            title={isFullscreen ? 'Keluar Layar Penuh (F)' : 'Layar Penuh (F)'}
            aria-label="Toggle Layar Penuh Presentasi"
            className="p-2 rounded-xl border border-[#C9C09D] dark:border-slate-700 bg-[#FDF9EC] dark:bg-slate-800 text-[#5C4E0E] dark:text-slate-200 hover:bg-[#FAF5E4] dark:hover:bg-slate-700 transition-colors shrink-0"
          >
            {isFullscreen ? <Minimize2 className="w-4 h-4" /> : <Maximize2 className="w-4 h-4" />}
          </button>

          {/* Close Button */}
          <button
            type="button"
            onClick={onClose}
            title="Tutup Slide Show (Esc)"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#7A6A22] hover:bg-[#5C4E0E] dark:bg-rose-600 dark:hover:bg-rose-700 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <X className="w-4 h-4" />
            <span>Tutup</span>
          </button>
        </div>
      </header>

      {/* Progress Bar */}
      <div className="h-1 w-full bg-[#E8E2CC] dark:bg-slate-800 shrink-0 overflow-hidden">
        <div
          className="h-full bg-[#7A6A22] dark:bg-[#F9A602] transition-all duration-200"
          style={{ width: `${progressPct}%` }}
        />
      </div>

      {/* Main Slide Canvas */}
      <div className="flex-1 overflow-y-auto px-4 sm:px-8 lg:px-10 py-6">
        <div
          key={currentSlide.id}
          className="max-w-[1380px] mx-auto w-full space-y-5 transition-opacity duration-200"
        >
          {/* Slide Title Header */}
          <div className="flex flex-wrap items-end justify-between gap-3 border-b border-[#E8E2CC] dark:border-slate-800 pb-4">
            <div className="space-y-1">
              <div className="flex items-center gap-2 text-xs font-semibold text-[#7A6A22] dark:text-indigo-300">
                <span className="font-mono-num tabular-nums">
                  Slide {String(safeIndex + 1).padStart(2, '0')} dari {String(totalSlides).padStart(2, '0')}
                </span>
                <span aria-hidden="true">·</span>
                <span>{reportTitle}</span>
              </div>
              <h2 className="font-display text-xl sm:text-2xl lg:text-3xl font-bold text-[#5C4E0E] dark:text-white tracking-tight text-balance">
                {currentSlide.title}
              </h2>
              {currentSlide.subtitle && (
                <p className="text-xs sm:text-sm text-[#7A6A22] dark:text-slate-400">
                  {currentSlide.subtitle}
                </p>
              )}
            </div>
          </div>

          {/* Live Slide Content */}
          <div className="space-y-5">{currentSlide.content}</div>
        </div>
      </div>

      {/* Bottom Presenter Navigator */}
      <footer className="shrink-0 border-t border-[#E8E2CC] dark:border-slate-800 bg-[#FAF5E4]/95 dark:bg-slate-900/95 px-4 sm:px-6 py-2 flex items-center justify-between gap-4">
        <div className="flex items-center gap-1.5 overflow-x-auto py-0.5 min-w-0">
          {slides.map((slide, idx) => {
            const active = idx === safeIndex;
            return (
              <button
                key={slide.id}
                type="button"
                onClick={() => setActiveIndex(idx)}
                className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 ${
                  active
                    ? 'bg-[#7A6A22] dark:bg-[#F9A602] text-white'
                    : 'text-[#7A6A22] dark:text-slate-400 hover:bg-[#DDD5B8]/70 dark:hover:bg-slate-800 hover:text-[#5C4E0E] dark:hover:text-white'
                }`}
              >
                <span className="font-mono-num mr-1">{String(idx + 1).padStart(2, '0')}.</span>
                <span>{slide.title}</span>
              </button>
            );
          })}
        </div>

        <div className="hidden xl:flex items-center gap-2 text-[11px] text-[#7A6A22] dark:text-slate-400 whitespace-nowrap shrink-0">
          <span>← / → Pindah Slide</span>
          <span aria-hidden="true">·</span>
          <span>Spasi Putar/Jeda</span>
          <span aria-hidden="true">·</span>
          <span>F Layar Penuh</span>
          <span aria-hidden="true">·</span>
          <span>Esc Tutup</span>
        </div>
      </footer>
    </div>
  );
};
