import * as React from 'react';

/** A muted palette that keeps white initials readable (all above 4.5:1 contrast). */
const AVATAR_COLORS = ['#0f766e', '#4338ca', '#9333ea', '#be123c', '#b45309', '#15803d', '#0369a1', '#7c2d12'];

export function initials(title: string): string {
  const words = title.split(/[\s\-_.,&/|:()]+/).filter((w) => w.length > 0);
  if (words.length === 0) {
    return '?';
  }
  return (words.length === 1 ? words[0].substring(0, 2) : words[0][0] + words[1][0]).toUpperCase();
}

/** The same site always gets the same colour. */
export function avatarColor(url: string): string {
  let hash = 0;
  for (let i = 0; i < url.length; i++) {
    hash = (hash * 31 + url.toLowerCase().charCodeAt(i)) | 0;
  }
  return AVATAR_COLORS[Math.abs(hash) % AVATAR_COLORS.length];
}

export const SiteAvatar: React.FC<{ url: string; title: string; className?: string }> = ({ url, title, className }) => (
  <span className={className} style={{ background: avatarColor(url) }} aria-hidden="true">
    {initials(title)}
  </span>
);
