import React, { useState } from 'react';
import { Eye, EyeOff, Lock, LogIn, User, AlertCircle, Clock, Sun, Moon } from 'lucide-react';
import { useAuth } from '../../context/AuthContext';
import { useRetailStore } from '../../context/RetailStoreContext';
import { useLanguage } from '../../context/LanguageContext';
import { ErpBrandLogo } from '../common/ModuleIcons';

export const LoginView: React.FC = () => {
  const { idleLogoutNotice, clearIdleLogoutNotice } = useAuth();
  const { settings, updateSettings, loginWithUsername } = useRetailStore();
  const { language, setLanguage, t } = useLanguage();

  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [rememberMe, setRememberMe] = useState(true);
  const [submitting, setSubmitting] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setErrorMsg(null);
    clearIdleLogoutNotice();
    setSubmitting(true);
    try {
      const res = await loginWithUsername(username, password, rememberMe);
      if (!res.ok) {
        setErrorMsg(res.error || t('loginErrorFallback'));
      }
    } finally {
      setSubmitting(false);
    }
  };

  const isDark = settings.themeMode === 'dark';

  return (
    <div className="relative min-h-screen bg-[#FAF6EF] dark:bg-[#0B1021] text-[#3B2314] dark:text-slate-100 flex items-center justify-center p-4 sm:p-6 transition-colors">
      {/* Top-right compact ID | EN & Light | Dark switches */}
      <div className="fixed top-4 right-4 sm:top-5 sm:right-6 z-20 flex items-center gap-2">
        <div
          className="inline-flex items-center p-0.5 rounded-lg bg-white/90 dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700/80 shadow-xs text-[11px] font-bold"
          role="group"
          aria-label="Language"
        >
          <button
            type="button"
            onClick={() => setLanguage('id')}
            className={`px-2.5 py-1 rounded-md transition-colors ${
              language === 'id'
                ? 'bg-[#3B2314] text-[#F9A602] dark:bg-[#F9A602] dark:text-[#1A1200]'
                : 'text-[#6B4E31] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
            }`}
          >
            ID
          </button>
          <button
            type="button"
            onClick={() => setLanguage('en')}
            className={`px-2.5 py-1 rounded-md transition-colors ${
              language === 'en'
                ? 'bg-[#3B2314] text-[#F9A602] dark:bg-[#F9A602] dark:text-[#1A1200]'
                : 'text-[#6B4E31] dark:text-slate-400 hover:text-[#3B2314] dark:hover:text-white'
            }`}
          >
            EN
          </button>
        </div>

        <button
          type="button"
          onClick={() => updateSettings({ themeMode: isDark ? 'light' : 'dark' })}
          title={isDark ? t('switchToLight') : t('switchToDark')}
          aria-label={isDark ? t('switchToLight') : t('switchToDark')}
          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-white/90 dark:bg-[#151C2C] border border-[#E6DCC6] dark:border-slate-700/80 shadow-xs text-[11px] font-semibold text-[#5A3A22] dark:text-slate-200 hover:bg-[#F3EBD8] dark:hover:bg-slate-800 transition-colors"
        >
          {isDark ? <Sun className="w-3.5 h-3.5 text-amber-400" /> : <Moon className="w-3.5 h-3.5 text-[#5A3A22]" />}
          <span className="hidden sm:inline">{isDark ? 'Light' : 'Dark'}</span>
        </button>
      </div>

      {/* Ultra-Clean Centered Login Card */}
      <div className="w-full max-w-[390px] bg-white dark:bg-[#151C2C] rounded-2xl border border-[#E8DEC8] dark:border-slate-800 shadow-[0_18px_48px_-18px_rgba(59,35,20,0.16)] dark:shadow-none p-7 sm:p-8">
        <div className="flex flex-col items-center text-center mb-7">
          <ErpBrandLogo className="w-14 h-14 text-xl mb-3.5" />
          <h1 className="font-display text-xl font-bold tracking-tight text-[#3B2314] dark:text-white">
            {t('brandTitle')}
          </h1>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          {idleLogoutNotice && !errorMsg && (
            <div
              role="status"
              className="flex items-start gap-2.5 p-3 rounded-xl bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-800/70 text-xs text-amber-800 dark:text-amber-300"
            >
              <Clock className="w-4 h-4 shrink-0 mt-0.5" />
              <span>
                {language === 'en'
                  ? 'Your session ended automatically after 1 hour of inactivity. Please sign in again.'
                  : 'Sesi berakhir otomatis karena tidak ada aktivitas selama 1 jam. Silakan login kembali.'}
              </span>
            </div>
          )}

          {errorMsg && (
            <div
              role="alert"
              className="flex items-start gap-2.5 p-3 rounded-xl bg-rose-50 dark:bg-rose-950/40 border border-rose-200 dark:border-rose-900 text-xs text-rose-700 dark:text-rose-300"
            >
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
              <span>{errorMsg}</span>
            </div>
          )}

          <div>
            <label
              htmlFor="login-username"
              className="block text-xs font-semibold text-[#5A3A22] dark:text-slate-300 mb-1.5"
            >
              {t('loginEmailLabel')}
            </label>
            <div className="relative">
              <User className="w-4 h-4 text-[#8C6D46] dark:text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                id="login-username"
                type="text"
                autoComplete="username"
                autoFocus
                required
                value={username}
                onChange={(e) => {
                  setUsername(e.target.value);
                  if (errorMsg) setErrorMsg(null);
                }}
                placeholder={t('loginEmailPlaceholder')}
                className="w-full pl-10 pr-4 py-2.5 text-sm rounded-xl border border-[#E5DAC2] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white placeholder:text-[#A38A68] dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#D4A017]/35 dark:focus:ring-[#F9A602]/35 focus:border-[#D4A017] dark:focus:border-[#F9A602]"
              />
            </div>
          </div>

          <div>
            <label
              htmlFor="login-password"
              className="block text-xs font-semibold text-[#5A3A22] dark:text-slate-300 mb-1.5"
            >
              {t('loginPasswordLabel')}
            </label>
            <div className="relative">
              <Lock className="w-4 h-4 text-[#8C6D46] dark:text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                id="login-password"
                type={showPassword ? 'text' : 'password'}
                autoComplete="current-password"
                required
                value={password}
                onChange={(e) => {
                  setPassword(e.target.value);
                  if (errorMsg) setErrorMsg(null);
                }}
                placeholder={t('loginPasswordPlaceholder')}
                className="w-full pl-10 pr-11 py-2.5 text-sm rounded-xl border border-[#E5DAC2] dark:border-slate-700 bg-[#FAF6EF]/60 dark:bg-[#0F172A] text-[#3B2314] dark:text-white placeholder:text-[#A38A68] dark:placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-[#D4A017]/35 dark:focus:ring-[#F9A602]/35 focus:border-[#D4A017] dark:focus:border-[#F9A602]"
              />
              <button
                type="button"
                onClick={() => setShowPassword((v) => !v)}
                className="p-1.5 rounded-lg text-[#8C6D46] hover:text-[#3B2314] dark:text-slate-400 dark:hover:text-slate-200 absolute right-2 top-1/2 -translate-y-1/2 transition-colors"
                aria-label={showPassword ? t('hidePassword') : t('showPassword')}
              >
                {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
              </button>
            </div>
          </div>

          <div className="pt-0.5">
            <label className="inline-flex items-center gap-2 text-xs text-[#6B4E31] dark:text-slate-400 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={rememberMe}
                onChange={(e) => setRememberMe(e.target.checked)}
                className="w-4 h-4 rounded border-[#D4C5A9] dark:border-slate-600 text-[#3B2314] dark:text-[#F9A602] focus:ring-[#D4A017] dark:focus:ring-[#F9A602]"
              />
              <span>{t('loginRemember')}</span>
            </label>
          </div>

          <button
            type="submit"
            disabled={submitting}
            className="w-full mt-2 inline-flex items-center justify-center gap-2 px-5 py-2.5 rounded-xl bg-[#3B2314] hover:bg-[#5A3A22] dark:bg-[#F9A602] dark:hover:bg-[#D98E00] disabled:opacity-60 text-[#FAF6EF] dark:text-[#1A1200] text-sm font-semibold transition-colors whitespace-nowrap focus:outline-none focus:ring-2 focus:ring-[#F9A602]/40"
          >
            <LogIn className="w-4 h-4 text-[#F9A602] dark:text-[#1A1200]" />
            <span>{submitting ? t('loginSubmitting') : t('loginSubmit')}</span>
          </button>
        </form>
      </div>
    </div>
  );
};
