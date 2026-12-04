import React, { useState } from 'react';
import { Package, User } from 'lucide-react';

interface ProductThumbProps {
  src?: string;
  alt: string;
  size?: 'sm' | 'md' | 'lg';
}

export const ProductThumb: React.FC<ProductThumbProps> = ({ src, alt, size = 'md' }) => {
  const [errored, setErrored] = useState(false);

  const dims =
    size === 'sm' ? 'w-9 h-9 rounded-lg' : size === 'lg' ? 'w-12 h-12 rounded-xl' : 'w-10 h-10 rounded-xl';

  if (!src || errored) {
    return (
      <div
        className={`${dims} shrink-0 bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700 flex items-center justify-center text-slate-400 dark:text-slate-500`}
        title={alt}
      >
        <Package className="w-4 h-4" />
      </div>
    );
  }

  return (
    <div
      className={`${dims} shrink-0 overflow-hidden bg-slate-100 dark:bg-slate-800 border border-slate-200/80 dark:border-slate-700`}
    >
      <img
        src={src}
        alt={alt}
        referrerPolicy="no-referrer"
        onError={() => setErrored(true)}
        className="w-full h-full object-cover"
      />
    </div>
  );
};

interface AvatarThumbProps {
  src?: string;
  name: string;
  size?: 'sm' | 'md' | 'lg';
}

export const AvatarThumb: React.FC<AvatarThumbProps> = ({ src, name, size = 'md' }) => {
  const [errored, setErrored] = useState(false);

  const dims =
    size === 'sm'
      ? 'w-7 h-7'
      : size === 'lg'
        ? 'w-16 h-16'
        : 'w-9 h-9';
  const iconDims =
    size === 'sm'
      ? 'w-3.5 h-3.5'
      : size === 'lg'
        ? 'w-8 h-8'
        : 'w-4 h-4';

  if (!src || errored) {
    return (
      <div
        className={`${dims} rounded-full shrink-0 bg-[#EFE9D4] dark:bg-indigo-950/60 border border-[#C9C09D] dark:border-indigo-800 flex items-center justify-center text-[#7A6A22] dark:text-indigo-300`}
        aria-label={name}
      >
        <User className={iconDims} />
      </div>
    );
  }

  return (
    <img
      src={src}
      alt={name}
      referrerPolicy="no-referrer"
      onError={() => setErrored(true)}
      className={`${dims} rounded-full shrink-0 object-cover border border-[#C9C09D] dark:border-slate-700`}
    />
  );
};
