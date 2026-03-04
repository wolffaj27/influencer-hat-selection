# Influencer Hat Selection (Next.js App Router + TS + Tailwind)

Below is a complete, working Next.js project. Copy into a new folder, matching file paths.

---

## 1) package.json
```json
{
  "name": "influencer-hat-selection",
  "private": true,
  "version": "1.0.0",
  "type": "module",
  "scripts": {
    "dev": "next dev",
    "build": "next build",
    "start": "next start",
    "lint": "next lint"
  },
  "dependencies": {
    "@radix-ui/react-accordion": "^1.2.0",
    "clsx": "^2.1.1",
    "next": "^14.2.5",
    "nodemailer": "^6.9.14",
    "react": "^18.3.1",
    "react-dom": "^18.3.1",
    "xlsx": "^0.18.5",
    "zod": "^3.23.8"
  },
  "devDependencies": {
    "@types/node": "^20.14.10",
    "@types/nodemailer": "^6.4.15",
    "@types/react": "^18.3.3",
    "@types/react-dom": "^18.3.0",
    "autoprefixer": "^10.4.20",
    "eslint": "^8.57.0",
    "eslint-config-next": "^14.2.5",
    "postcss": "^8.4.41",
    "tailwindcss": "^3.4.10",
    "typescript": "^5.5.4"
  }
}
```

---

## 2) next.config.mjs
```js
/** @type {import('next').NextConfig} */
const nextConfig = {
  images: {
    remotePatterns: [
      { protocol: 'https', hostname: '**' },
      { protocol: 'http', hostname: '**' }
    ]
  }
};

export default nextConfig;
```

---

## 3) tailwind.config.ts
```ts
import type { Config } from 'tailwindcss';

export default {
  content: [
    './app/**/*.{js,ts,jsx,tsx,mdx}',
    './components/**/*.{js,ts,jsx,tsx,mdx}',
    './lib/**/*.{js,ts,jsx,tsx,mdx}'
  ],
  theme: {
    extend: {
      boxShadow: {
        soft: '0 8px 24px rgba(0,0,0,0.06)'
      }
    }
  },
  plugins: []
} satisfies Config;
```

---

## 4) postcss.config.mjs
```js
export default {
  plugins: {
    tailwindcss: {},
    autoprefixer: {}
  }
};
```

---

## 5) app/globals.css
```css
@tailwind base;
@tailwind components;
@tailwind utilities;

:root {
  color-scheme: light;
}

html, body {
  height: 100%;
}

body {
  background: #fff;
  color: #111827;
}

/* Larger tap targets */
button, input, select, textarea {
  touch-action: manipulation;
}
```

---

## 6) app/layout.tsx
```tsx
import './globals.css';
import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Influencer Hat Selection | Funky Junque',
  description: 'Creators select up to 5 hats to receive for promotion.'
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>
        <div className="min-h-screen">
          {children}
        </div>
      </body>
    </html>
  );
}
```

---

## 7) lib/types.ts
```ts
export type Product = {
  section: string;
  title: string;
  sku: string;
  imageUrl: string;
};

export type CreatorInfo = {
  fullName: string;
  email: string;
  instagram: string;
  tiktok: string;
  address1: string;
  address2?: string;
  city: string;
  state: string;
  postalCode: string;
  country: string;
  youtube?: string;
  niche?: string;
  notes?: string;
};

export type RankedSelection = {
  rank: 1 | 2 | 3 | 4 | 5;
  sku: string;
  title: string;
};
```

---

## 8) lib/catalog.ts
Reads Excel server-side at runtime.

Place your spreadsheet here:
- `data/FOR LANDING PAGE.xlsx`

(If you only have CSV, you can also put `data/FOR LANDING PAGE.csv` — this parser supports both.)

```ts
import fs from 'node:fs/promises';
import path from 'node:path';
import * as XLSX from 'xlsx';
import { Product } from './types';

const REQUIRED_HEADERS = ['SECTION', 'Title', 'SKU', 'URL'] as const;

function normalizeHeader(h: unknown) {
  return String(h ?? '').trim();
}

export async function loadCatalog(): Promise<{ products: Product[]; sections: string[] }> {
  const dataDir = path.join(process.cwd(), 'data');

  const xlsxPath = path.join(dataDir, 'FOR LANDING PAGE.xlsx');
  const csvPath = path.join(dataDir, 'FOR LANDING PAGE.csv');

  let filePath: string | null = null;

  try {
    await fs.access(xlsxPath);
    filePath = xlsxPath;
  } catch {
    try {
      await fs.access(csvPath);
      filePath = csvPath;
    } catch {
      filePath = null;
    }
  }

  if (!filePath) {
    throw new Error('Catalog file not found. Put FOR LANDING PAGE.xlsx (or .csv) into /data');
  }

  const buf = await fs.readFile(filePath);

  // XLSX can read both xlsx and csv from a buffer when type is 'buffer'
  const workbook = XLSX.read(buf, { type: 'buffer' });
  const sheetName = workbook.SheetNames[0];
  if (!sheetName) throw new Error('Spreadsheet has no sheets.');
  const sheet = workbook.Sheets[sheetName];

  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
    defval: ''
  });

  // Validate headers exist (best-effort): check first row keys
  const keys = new Set(Object.keys(rows?.[0] ?? {}).map(normalizeHeader));
  for (const h of REQUIRED_HEADERS) {
    if (!keys.has(h)) {
      // Some exports might have different casing; attempt fuzzy match
      const hasFuzzy = [...keys].some(k => k.toLowerCase() === h.toLowerCase());
      if (!hasFuzzy) {
        throw new Error(`Missing required column: ${h}`);
      }
    }
  }

  const products: Product[] = [];

  for (const r of rows) {
    const section = String(r['SECTION'] ?? r['Section'] ?? r['section'] ?? '').trim();
    const title = String(r['Title'] ?? r['title'] ?? '').trim();
    const sku = String(r['SKU'] ?? r['sku'] ?? '').trim();
    const imageUrl = String(r['URL'] ?? r['Url'] ?? r['url'] ?? '').trim();

    if (!section || !title || !sku || !imageUrl) continue; // skip invalid rows

    products.push({
      section,
      title,
      sku,
      imageUrl
    });
  }

  // Stable key by SKU: remove dupes by keeping first occurrence
  const seen = new Set<string>();
  const deduped = products.filter(p => {
    if (seen.has(p.sku)) return false;
    seen.add(p.sku);
    return true;
  });

  const sections = Array.from(new Set(deduped.map(p => p.section))).sort((a, b) => a.localeCompare(b));

  return { products: deduped, sections };
}
```

---

## 9) lib/validation.ts
```ts
import { z } from 'zod';

export const NICHES = [
  'Fashion',
  'Mom / Family',
  'Lifestyle',
  'Beauty',
  'Fitness',
  'Travel',
  'Sports',
  'Pets',
  'Humor / Memes',
  'Other'
] as const;

export const creatorSchema = z.object({
  fullName: z.string().min(2, 'Full Name is required'),
  email: z.string().email('Valid email required'),
  instagram: z.string().min(1, 'Instagram handle required'),
  tiktok: z.string().min(1, 'TikTok handle required'),
  address1: z.string().min(2, 'Shipping address is required'),
  address2: z.string().optional().or(z.literal('')),
  city: z.string().min(1, 'City is required'),
  state: z.string().min(1, 'State/Province is required'),
  postalCode: z.string().min(1, 'Postal Code is required'),
  country: z.string().min(1, 'Country is required'),
  youtube: z.string().optional().or(z.literal('')),
  niche: z.string().optional().or(z.literal('')),
  notes: z.string().max(2000).optional().or(z.literal(''))
});

export const selectionSchema = z.object({
  ranked: z
    .array(
      z.object({
        rank: z.number().int().min(1).max(5),
        sku: z.string().min(1),
        title: z.string().min(1)
      })
    )
    .min(1)
    .max(5)
});

export const submitSchema = creatorSchema.and(selectionSchema);

export type SubmitPayload = z.infer<typeof submitSchema>;
```

---

## 10) app/actions.ts (Server Action: sends email)
```ts
'use server';

import nodemailer from 'nodemailer';
import { submitSchema, SubmitPayload } from '@/lib/validation';

function env(name: string, fallback = '') {
  return process.env[name] ?? fallback;
}

function formatEmailBody(data: SubmitPayload) {
  const ts = new Date().toISOString();
  const lines: string[] = [];

  lines.push(`Timestamp: ${ts}`);
  lines.push('');
  lines.push('Creator Information');
  lines.push('-------------------');
  lines.push(`Full Name: ${data.fullName}`);
  lines.push(`Email: ${data.email}`);
  lines.push(`Instagram: ${data.instagram}`);
  lines.push(`TikTok: ${data.tiktok}`);
  if (data.youtube) lines.push(`YouTube: ${data.youtube}`);
  if (data.niche) lines.push(`Niche: ${data.niche}`);
  lines.push('');
  lines.push('Shipping Address');
  lines.push('---------------');
  lines.push(`Address 1: ${data.address1}`);
  if (data.address2) lines.push(`Address 2: ${data.address2}`);
  lines.push(`City: ${data.city}`);
  lines.push(`State/Province: ${data.state}`);
  lines.push(`Postal Code: ${data.postalCode}`);
  lines.push(`Country: ${data.country}`);
  lines.push('');
  if (data.notes) {
    lines.push('Notes');
    lines.push('-----');
    lines.push(data.notes);
    lines.push('');
  }

  lines.push('Ranked Selections');
  lines.push('-----------------');

  const ranked = [...data.ranked].sort((a, b) => a.rank - b.rank);
  for (const item of ranked) {
    lines.push(`Rank ${item.rank}`);
    lines.push(`Title: ${item.title}`);
    lines.push(`SKU: ${item.sku}`);
    lines.push('');
  }

  return lines.join('\n');
}

async function sendWithSMTP({ subject, text }: { subject: string; text: string }) {
  const host = env('SMTP_HOST');
  const port = Number(env('SMTP_PORT', '587'));
  const user = env('SMTP_USER');
  const pass = env('SMTP_PASS');

  if (!host || !port || !user || !pass) {
    throw new Error('SMTP is not configured. Set SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS.');
  }

  const transporter = nodemailer.createTransport({
    host,
    port,
    secure: port === 465, // true for 465, false for other ports
    auth: { user, pass }
  });

  await transporter.sendMail({
    from: env('EMAIL_FROM', 'samples@funky-junque.com'),
    to: env('EMAIL_TO', 'allen@funky-junque.com'),
    subject,
    text
  });
}

/**
 * OPTIONAL ALTERNATIVES:
 * 
 * 1) Resend:
 *    - Add dependency: resend
 *    - Set RESEND_API_KEY
 *    - Implement:
 *      const { Resend } = await import('resend');
 *      const resend = new Resend(process.env.RESEND_API_KEY);
 *      await resend.emails.send({ from, to, subject, text });
 *
 * 2) SendGrid:
 *    - Add dependency: @sendgrid/mail
 *    - Set SENDGRID_API_KEY
 *    - Implement sendgridMail.setApiKey(...)
 */

export async function submitInfluencerForm(payload: unknown) {
  const parsed = submitSchema.safeParse(payload);
  if (!parsed.success) {
    return {
      ok: false as const,
      error: 'Validation failed',
      issues: parsed.error.flatten()
    };
  }

  const data = parsed.data;
  const subject = `Influencer Hat Request – ${data.fullName}`;
  const text = formatEmailBody(data);

  try {
    await sendWithSMTP({ subject, text });
    return { ok: true as const };
  } catch (e: any) {
    return {
      ok: false as const,
      error: e?.message ?? 'Email send failed'
    };
  }
}
```

---

## 11) components/ui.tsx
```tsx
import clsx from 'clsx';

export function Label({ children }: { children: React.ReactNode }) {
  return <label className="text-sm font-medium text-gray-800">{children}</label>;
}

export function Input(props: React.InputHTMLAttributes<HTMLInputElement>) {
  return (
    <input
      {...props}
      className={clsx(
        'w-full rounded-xl border border-gray-200 bg-white px-3 py-2 text-base outline-none',
        'focus:ring-2 focus:ring-black/10 focus:border-gray-300',
        props.className
      )}
    />
  );
}

export function Textarea(props: React.TextareaHTMLAttributes<HTMLTextAreaElement>) {
  return (
    <textarea
      {...props}
      className={clsx(
        'w-full rounded-xl border border-gray-200 bg-white px-3 py-2 text-base outline-none',
        'focus:ring-2 focus:ring-black/10 focus:border-gray-300',
        props.className
      )}
    />
  );
}

export function Select(props: React.SelectHTMLAttributes<HTMLSelectElement>) {
  return (
    <select
      {...props}
      className={clsx(
        'w-full rounded-xl border border-gray-200 bg-white px-3 py-2 text-base outline-none',
        'focus:ring-2 focus:ring-black/10 focus:border-gray-300',
        props.className
      )}
    />
  );
}

export function Button({
  variant = 'primary',
  ...props
}: React.ButtonHTMLAttributes<HTMLButtonElement> & { variant?: 'primary' | 'ghost' }) {
  const base =
    'inline-flex items-center justify-center rounded-xl px-4 py-2 text-base font-semibold transition disabled:opacity-50 disabled:cursor-not-allowed';
  const styles =
    variant === 'primary'
      ? 'bg-black text-white hover:bg-black/90'
      : 'bg-white text-gray-900 border border-gray-200 hover:bg-gray-50';

  return <button {...props} className={clsx(base, styles, props.className)} />;
}

export function Chip({
  active,
  children,
  onClick
}: {
  active?: boolean;
  children: React.ReactNode;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={clsx(
        'rounded-full px-3 py-1.5 text-sm font-medium border transition',
        active ? 'bg-black text-white border-black' : 'bg-white text-gray-800 border-gray-200 hover:bg-gray-50'
      )}
      aria-pressed={active}
    >
      {children}
    </button>
  );
}

export function ErrorText({ children }: { children?: React.ReactNode }) {
  if (!children) return null;
  return <p className="text-sm text-red-600">{children}</p>;
}
```

---

## 12) components/ImageWithFallback.tsx
```tsx
'use client';

import Image from 'next/image';
import { useMemo, useState } from 'react';

function svgDataUri(text: string) {
  const svg = `<svg xmlns='http://www.w3.org/2000/svg' width='600' height='600'>
    <rect width='100%' height='100%' fill='#f3f4f6'/>
    <text x='50%' y='50%' dominant-baseline='middle' text-anchor='middle' font-family='Arial' font-size='18' fill='#6b7280'>${text}</text>
  </svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

export default function ImageWithFallback({
  src,
  alt
}: {
  src: string;
  alt: string;
}) {
  const [failed, setFailed] = useState(false);
  const placeholder = useMemo(() => svgDataUri('Image unavailable'), []);

  return (
    <div className="relative aspect-square w-full overflow-hidden rounded-xl bg-gray-100">
      <Image
        src={failed ? placeholder : src}
        alt={alt}
        fill
        sizes="(max-width: 768px) 50vw, (max-width: 1200px) 25vw, 25vw"
        className="object-cover"
        loading="lazy"
        onError={() => setFailed(true)}
      />
    </div>
  );
}
```

---

## 13) components/StickyBar.tsx
```tsx
'use client';

import { Button } from './ui';

export default function StickyBar({
  selectedCount,
  canSubmit,
  submitting,
  onSubmitClick
}: {
  selectedCount: number;
  canSubmit: boolean;
  submitting: boolean;
  onSubmitClick: () => void;
}) {
  return (
    <div className="sticky top-0 z-30 border-b border-gray-200 bg-white/95 backdrop-blur">
      <div className="mx-auto flex max-w-6xl items-center justify-between gap-3 px-4 py-3">
        <div className="flex items-baseline gap-2">
          <p className="text-sm text-gray-600">Selected</p>
          <p className="text-lg font-bold">{selectedCount}/5</p>
        </div>
        <Button
          type="button"
          onClick={onSubmitClick}
          disabled={!canSubmit || submitting}
          className="min-w-[120px]"
        >
          {submitting ? 'Submitting…' : 'Submit'}
        </Button>
      </div>
    </div>
  );
}
```

---

## 14) components/Top5Panel.tsx (Option 1 ranking dropdowns; mobile-friendly)
```tsx
'use client';

import { Button, ErrorText, Select } from './ui';
import type { Product } from '@/lib/types';

export type SelectedMap = Record<string, { sku: string; title: string; rank?: number }>;

export default function Top5Panel({
  selected,
  onRankChange,
  onRemove,
  rankError
}: {
  selected: SelectedMap;
  onRankChange: (sku: string, rank: number) => void;
  onRemove: (sku: string) => void;
  rankError?: string;
}) {
  const items = Object.values(selected);
  const taken = new Set(items.map(i => i.rank).filter(Boolean) as number[]);

  const sorted = [...items].sort((a, b) => (a.rank ?? 99) - (b.rank ?? 99) || a.title.localeCompare(b.title));

  return (
    <div className="rounded-2xl border border-gray-200 bg-white p-4 shadow-soft">
      <div className="flex items-center justify-between">
        <h3 className="text-base font-bold">Your Top 5</h3>
        <p className="text-sm text-gray-600">{items.length}/5 selected</p>
      </div>

      <ErrorText>{rankError}</ErrorText>

      {items.length === 0 ? (
        <p className="mt-3 text-sm text-gray-600">Select up to 5 hats from the catalog below. Then assign ranks 1–5.</p>
      ) : (
        <ul className="mt-3 space-y-3">
          {sorted.map(item => (
            <li key={item.sku} className="rounded-xl border border-gray-200 p-3">
              <div className="flex items-start justify-between gap-3">
                <div className="min-w-0">
                  <p className="truncate font-semibold">{item.title}</p>
                  <p className="text-sm text-gray-600">SKU: {item.sku}</p>
                </div>
                <Button type="button" variant="ghost" onClick={() => onRemove(item.sku)} className="px-3 py-2">
                  Remove
                </Button>
              </div>

              <div className="mt-3 flex items-center gap-3">
                <p className="text-sm font-medium text-gray-800">Rank</p>
                <Select
                  value={item.rank ?? ''}
                  onChange={e => onRankChange(item.sku, Number(e.target.value))}
                  className="max-w-[140px]"
                >
                  <option value="" disabled>
                    Select…
                  </option>
                  {[1, 2, 3, 4, 5].map(r => (
                    <option key={r} value={r} disabled={taken.has(r) && item.rank !== r}>
                      {r}
                    </option>
                  ))}
                </Select>
              </div>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
```

---

## 15) components/ProductCard.tsx
```tsx
'use client';

import type { Product } from '@/lib/types';
import ImageWithFallback from './ImageWithFallback';
import { Button } from './ui';

export default function ProductCard({
  product,
  selected,
  onToggle
}: {
  product: Product;
  selected: boolean;
  onToggle: () => void;
}) {
  return (
    <div className="rounded-2xl border border-gray-200 bg-white p-3 shadow-soft">
      <ImageWithFallback src={product.imageUrl} alt={product.title} />
      <div className="mt-3 space-y-1">
        <p className="line-clamp-2 text-sm font-semibold">{product.title}</p>
        <p className="text-xs text-gray-600">SKU: {product.sku}</p>
      </div>
      <div className="mt-3">
        <Button
          type="button"
          onClick={onToggle}
          variant={selected ? 'primary' : 'ghost'}
          className="w-full"
        >
          {selected ? 'Selected' : 'Select'}
        </Button>
      </div>
    </div>
  );
}
```

---

## 16) components/InfluencerForm.tsx (Client)
```tsx
'use client';

import { useMemo, useRef, useState } from 'react';
import type { Product } from '@/lib/types';
import { NICHES } from '@/lib/validation';
import { submitInfluencerForm } from '@/app/actions';
import StickyBar from './StickyBar';
import Top5Panel, { SelectedMap } from './Top5Panel';
import ProductCard from './ProductCard';
import { Button, Chip, ErrorText, Input, Label, Select, Textarea } from './ui';

function cleanHandle(v: string) {
  return v.trim();
}

export default function InfluencerForm({
  products,
  sections
}: {
  products: Product[];
  sections: string[];
}) {
  const [step, setStep] = useState<'A' | 'B' | 'DONE'>('A');

  // Creator fields
  const [fullName, setFullName] = useState('');
  const [email, setEmail] = useState('');
  const [instagram, setInstagram] = useState('');
  const [tiktok, setTiktok] = useState('');
  const [address1, setAddress1] = useState('');
  const [address2, setAddress2] = useState('');
  const [city, setCity] = useState('');
  const [stateProv, setStateProv] = useState('');
  const [postalCode, setPostalCode] = useState('');
  const [country, setCountry] = useState('');
  const [youtube, setYoutube] = useState('');
  const [niche, setNiche] = useState('');
  const [notes, setNotes] = useState('');

  // Catalog UI
  const [query, setQuery] = useState('');
  const [sectionFilter, setSectionFilter] = useState<string>('All');

  // Selection state
  const [selected, setSelected] = useState<SelectedMap>({});

  // Errors
  const [selectError, setSelectError] = useState<string>('');
  const [rankError, setRankError] = useState<string>('');
  const [submitError, setSubmitError] = useState<string>('');
  const [submitting, setSubmitting] = useState(false);

  const [confirmation, setConfirmation] = useState<{ ranked: { rank: number; title: string; sku: string }[] } | null>(
    null
  );

  const topRef = useRef<HTMLDivElement>(null);

  const selectedCount = Object.keys(selected).length;

  const takenRanks = useMemo(() => {
    const s = new Set<number>();
    for (const v of Object.values(selected)) {
      if (v.rank) s.add(v.rank);
    }
    return s;
  }, [selected]);

  const isSelectionValid = useMemo(() => {
    const items = Object.values(selected);
    if (items.length === 0) return false;
    // each selected must have rank 1..5
    for (const i of items) {
      if (!i.rank) return false;
      if (i.rank < 1 || i.rank > 5) return false;
    }
    // ranks unique
    const ranks = items.map(i => i.rank!).sort((a, b) => a - b);
    for (let i = 1; i < ranks.length; i++) {
      if (ranks[i] === ranks[i - 1]) return false;
    }
    return true;
  }, [selected]);

  const creatorInfoValid = useMemo(() => {
    return (
      fullName.trim().length >= 2 &&
      /.+@.+\..+/.test(email) &&
      instagram.trim().length >= 1 &&
      tiktok.trim().length >= 1 &&
      address1.trim().length >= 2 &&
      city.trim().length >= 1 &&
      stateProv.trim().length >= 1 &&
      postalCode.trim().length >= 1 &&
      country.trim().length >= 1
    );
  }, [fullName, email, instagram, tiktok, address1, city, stateProv, postalCode, country]);

  const canSubmit = step === 'B' && creatorInfoValid && isSelectionValid && !submitting;

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return products
      .filter(p => (sectionFilter === 'All' ? true : p.section === sectionFilter))
      .filter(p => {
        if (!q) return true;
        return p.title.toLowerCase().includes(q) || p.sku.toLowerCase().includes(q);
      });
  }, [products, query, sectionFilter]);

  const grouped = useMemo(() => {
    const map = new Map<string, Product[]>();
    for (const p of filtered) {
      if (!map.has(p.section)) map.set(p.section, []);
      map.get(p.section)!.push(p);
    }
    return map;
  }, [filtered]);

  function toggleProduct(p: Product) {
    setSubmitError('');
    setRankError('');

    setSelected(prev => {
      const next = { ...prev };
      const exists = Boolean(next[p.sku]);

      if (!exists) {
        if (Object.keys(next).length >= 5) {
          setSelectError('You can only select up to 5 items.');
          return prev;
        }
        setSelectError('');
        next[p.sku] = { sku: p.sku, title: p.title };
      } else {
        delete next[p.sku];
        setSelectError('');
      }
      return next;
    });
  }

  function removeProduct(sku: string) {
    setSelected(prev => {
      const next = { ...prev };
      delete next[sku];
      return next;
    });
    setRankError('');
  }

  function setRank(sku: string, rank: number) {
    setRankError('');
    setSelected(prev => {
      const next = { ...prev };
      const item = next[sku];
      if (!item) return prev;

      // Enforce uniqueness inline
      const alreadyUsedByAnother = Object.values(next).some(v => v.sku !== sku && v.rank === rank);
      if (alreadyUsedByAnother) {
        setRankError('Each rank (1–5) can only be used once.');
        return prev;
      }

      next[sku] = { ...item, rank };
      return next;
    });
  }

  function goToStepB() {
    if (!creatorInfoValid) {
      // simple nudge; fields show required notes via ErrorText blocks below
      topRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    setStep('B');
    setTimeout(() => topRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' }), 50);
  }

  async function handleSubmit() {
    if (!canSubmit) {
      if (!isSelectionValid) {
        setRankError('Please assign a unique rank (1–5) for each selected item.');
      }
      return;
    }

    setSubmitting(true);
    setSubmitError('');

    const ranked = Object.values(selected)
      .filter(i => i.rank)
      .map(i => ({ rank: i.rank!, sku: i.sku, title: i.title }))
      .sort((a, b) => a.rank - b.rank);

    try {
      const res = await submitInfluencerForm({
        fullName: fullName.trim(),
        email: email.trim(),
        instagram: cleanHandle(instagram),
        tiktok: cleanHandle(tiktok),
        address1: address1.trim(),
        address2: address2.trim(),
        city: city.trim(),
        state: stateProv.trim(),
        postalCode: postalCode.trim(),
        country: country.trim(),
        youtube: youtube.trim(),
        niche: niche.trim(),
        notes: notes.trim(),
        ranked
      });

      if (!res.ok) {
        setSubmitError(res.error ?? 'Submit failed');
        setSubmitting(false);
        return;
      }

      setConfirmation({ ranked });
      setStep('DONE');
      setSubmitting(false);
      setTimeout(() => topRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' }), 50);
    } catch (e: any) {
      setSubmitError(e?.message ?? 'Submit failed');
      setSubmitting(false);
    }
  }

  if (step === 'DONE' && confirmation) {
    return (
      <div ref={topRef} className="mx-auto w-full max-w-3xl px-4 pb-16 pt-8">
        <div className="rounded-3xl border border-gray-200 bg-white p-6 shadow-soft">
          <h1 className="text-2xl font-black tracking-tight">Thanks! We got your picks.</h1>
          <p className="mt-2 text-gray-700">
            We’ll review your selections and get your samples headed your way.
          </p>

          <div className="mt-6">
            <h2 className="text-lg font-bold">Your ranked selections</h2>
            <ul className="mt-3 space-y-3">
              {confirmation.ranked.map(item => (
                <li key={item.sku} className="rounded-2xl border border-gray-200 p-4">
                  <p className="font-bold">Rank {item.rank}</p>
                  <p className="mt-1">{item.title}</p>
                  <p className="text-sm text-gray-600">SKU: {item.sku}</p>
                </li>
              ))}
            </ul>
          </div>

          <div className="mt-8">
            <Button type="button" onClick={() => window.location.reload()}>
              Submit another response
            </Button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="w-full">
      <div ref={topRef} />

      <StickyBar
        selectedCount={selectedCount}
        canSubmit={canSubmit}
        submitting={submitting}
        onSubmitClick={handleSubmit}
      />

      <div className="mx-auto max-w-6xl px-4 pb-20 pt-6">
        <header className="mb-6">
          <p className="inline-flex items-center rounded-full border border-gray-200 bg-white px-3 py-1 text-xs font-semibold text-gray-700">
            Funky Junque Creator Samples
          </p>
          <h1 className="mt-3 text-2xl font-black tracking-tight md:text-3xl">Influencer Hat Selection</h1>
          <p className="mt-2 max-w-2xl text-gray-700">
            Pick up to 5 hats you’d like us to send you to feature on your channels. Rank them 1–5 and submit.
          </p>
        </header>

        {/* STEP A: Creator info */}
        <section className="rounded-3xl border border-gray-200 bg-white p-5 shadow-soft">
          <div className="flex items-center justify-between gap-3">
            <h2 className="text-lg font-bold">Step A: Creator Info</h2>
            {step === 'B' ? (
              <span className="rounded-full bg-gray-100 px-3 py-1 text-xs font-semibold text-gray-700">Completed</span>
            ) : null}
          </div>

          <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2">
            <div className="space-y-1">
              <Label>Full Name *</Label>
              <Input value={fullName} onChange={e => setFullName(e.target.value)} placeholder="Your name" />
              {!fullName.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>Email *</Label>
              <Input value={email} onChange={e => setEmail(e.target.value)} placeholder="you@email.com" inputMode="email" />
              {email.trim() && !/.+@.+\..+/.test(email) ? <ErrorText>Valid email required</ErrorText> : null}
              {!email.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>Instagram Handle *</Label>
              <Input value={instagram} onChange={e => setInstagram(e.target.value)} placeholder="@yourhandle" />
              {!instagram.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>TikTok Handle *</Label>
              <Input value={tiktok} onChange={e => setTiktok(e.target.value)} placeholder="@yourhandle" />
              {!tiktok.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1 md:col-span-2">
              <Label>Shipping Address Line 1 *</Label>
              <Input value={address1} onChange={e => setAddress1(e.target.value)} placeholder="Street address" />
              {!address1.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1 md:col-span-2">
              <Label>Address Line 2</Label>
              <Input value={address2} onChange={e => setAddress2(e.target.value)} placeholder="Apt, suite, unit (optional)" />
            </div>

            <div className="space-y-1">
              <Label>City *</Label>
              <Input value={city} onChange={e => setCity(e.target.value)} />
              {!city.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>State/Province *</Label>
              <Input value={stateProv} onChange={e => setStateProv(e.target.value)} />
              {!stateProv.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>Postal Code *</Label>
              <Input value={postalCode} onChange={e => setPostalCode(e.target.value)} />
              {!postalCode.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>Country *</Label>
              <Input value={country} onChange={e => setCountry(e.target.value)} />
              {!country.trim() && <ErrorText>Required</ErrorText>}
            </div>

            <div className="space-y-1">
              <Label>YouTube</Label>
              <Input value={youtube} onChange={e => setYoutube(e.target.value)} placeholder="Channel URL or @handle" />
            </div>

            <div className="space-y-1">
              <Label>Niche</Label>
              <Select value={niche} onChange={e => setNiche(e.target.value)}>
                <option value="">Select…</option>
                {NICHES.map(n => (
                  <option key={n} value={n}>
                    {n}
                  </option>
                ))}
              </Select>
            </div>

            <div className="space-y-1 md:col-span-2">
              <Label>Notes</Label>
              <Textarea value={notes} onChange={e => setNotes(e.target.value)} rows={4} placeholder="Anything we should know?" />
            </div>
          </div>

          {step === 'A' ? (
            <div className="mt-5 flex items-center justify-between gap-3">
              <p className="text-sm text-gray-600">Next: browse the catalog and pick your top 5.</p>
              <Button type="button" onClick={goToStepB}>
                Continue to Step B
              </Button>
            </div>
          ) : null}
        </section>

        {/* STEP B: Catalog */}
        <section className="mt-6">
          <div className="grid grid-cols-1 gap-6 lg:grid-cols-[360px,1fr]">
            <div className="space-y-4">
              <div className="rounded-3xl border border-gray-200 bg-white p-5 shadow-soft">
                <div className="flex items-center justify-between">
                  <h2 className="text-lg font-bold">Step B: Choose + Rank</h2>
                  {step === 'A' ? (
                    <span className="rounded-full bg-gray-100 px-3 py-1 text-xs font-semibold text-gray-700">Locked</span>
                  ) : null}
                </div>
                <p className="mt-2 text-sm text-gray-700">
                  Select up to 5 hats. Then assign a unique rank 1–5.
                </p>

                {step === 'A' ? (
                  <div className="mt-4">
                    <Button type="button" onClick={goToStepB} className="w-full">
                      Finish Step A to unlock
                    </Button>
                  </div>
                ) : (
                  <div className="mt-4">
                    <Top5Panel
                      selected={selected}
                      onRankChange={setRank}
                      onRemove={removeProduct}
                      rankError={rankError}
                    />
                  </div>
                )}

                <ErrorText>{selectError}</ErrorText>
                <ErrorText>{submitError}</ErrorText>
              </div>

              <div className="rounded-3xl border border-gray-200 bg-white p-5 shadow-soft">
                <h3 className="text-base font-bold">Search</h3>
                <p className="mt-1 text-sm text-gray-600">Find by Title or SKU.</p>
                <div className="mt-3">
                  <Input value={query} onChange={e => setQuery(e.target.value)} placeholder="Search…" />
                </div>

                <h3 className="mt-5 text-base font-bold">Filter by Section</h3>
                <div className="mt-3 flex flex-wrap gap-2">
                  <Chip active={sectionFilter === 'All'} onClick={() => setSectionFilter('All')}>
                    All
                  </Chip>
                  {sections.map(s => (
                    <Chip key={s} active={sectionFilter === s} onClick={() => setSectionFilter(s)}>
                      {s}
                    </Chip>
                  ))}
                </div>
              </div>
            </div>

            <div>
              <div className="rounded-3xl border border-gray-200 bg-white p-5 shadow-soft">
                <div className="flex items-center justify-between gap-3">
                  <h3 className="text-base font-bold">Catalog</h3>
                  <p className="text-sm text-gray-600">{filtered.length} items</p>
                </div>

                {step === 'A' ? (
                  <p className="mt-3 text-sm text-gray-600">
                    Complete Step A above to enable selecting items.
                  </p>
                ) : null}

                <div className="mt-4 space-y-10">
                  {[...(sectionFilter === 'All' ? grouped.keys() : [sectionFilter])]
                    .filter(Boolean)
                    .map(section => {
                      const items = grouped.get(section) ?? [];
                      if (items.length === 0) return null;
                      return (
                        <div key={section} className="space-y-4">
                          <div className="flex items-end justify-between">
                            <h4 className="text-lg font-black tracking-tight">{section}</h4>
                            <p className="text-sm text-gray-600">{items.length}</p>
                          </div>

                          <div className="grid grid-cols-2 gap-3 md:grid-cols-4 md:gap-4">
                            {items.map(p => (
                              <div key={p.sku} className="min-w-0">
                                <ProductCard
                                  product={p}
                                  selected={Boolean(selected[p.sku])}
                                  onToggle={() => {
                                    if (step === 'A') return;
                                    toggleProduct(p);
                                  }}
                                />
                              </div>
                            ))}
                          </div>
                        </div>
                      );
                    })}
                </div>

                {filtered.length === 0 ? (
                  <p className="mt-6 text-sm text-gray-600">No items match your search.</p>
                ) : null}
              </div>
            </div>
          </div>
        </section>

        <footer className="mt-10 text-center text-xs text-gray-500">
          By submitting, you confirm your shipping info is correct. Funky Junque will use this solely to send samples.
        </footer>
      </div>
    </div>
  );
}
```

---

## 17) app/page.tsx (Server component: loads Excel and renders)
```tsx
import { loadCatalog } from '@/lib/catalog';
import InfluencerForm from '@/components/InfluencerForm';

export const dynamic = 'force-dynamic'; // reads file at runtime

export default async function Page() {
  try {
    const { products, sections } = await loadCatalog();

    if (products.length === 0) {
      return (
        <main className="mx-auto max-w-3xl px-4 py-10">
          <div className="rounded-3xl border border-gray-200 bg-white p-6 shadow-soft">
            <h1 className="text-2xl font-black">Catalog is empty</h1>
            <p className="mt-2 text-gray-700">
              We couldn’t find valid rows in the spreadsheet. Please ensure each row includes SECTION, Title, SKU, and URL.
            </p>
          </div>
        </main>
      );
    }

    return (
      <main>
        <InfluencerForm products={products} sections={sections} />
      </main>
    );
  } catch (e: any) {
    return (
      <main className="mx-auto max-w-3xl px-4 py-10">
        <div className="rounded-3xl border border-gray-200 bg-white p-6 shadow-soft">
          <h1 className="text-2xl font-black">Oops — we couldn’t load the catalog.</h1>
          <p className="mt-2 text-gray-700">
            Please try again in a moment. If this keeps happening, the spreadsheet may be missing or formatted differently.
          </p>
          <p className="mt-4 rounded-2xl bg-gray-50 p-3 text-xs text-gray-700">
            {e?.message ?? 'Unknown error'}
          </p>
        </div>
      </main>
    );
  }
}
```

---

## 18) .env.local.example
```bash
# SMTP (recommended)
SMTP_HOST=smtp.yourprovider.com
SMTP_PORT=587
SMTP_USER=your_user
SMTP_PASS=your_pass

EMAIL_TO=allen@funky-junque.com
EMAIL_FROM=samples@funky-junque.com

# Optional alternative providers
# RESEND_API_KEY=
# SENDGRID_API_KEY=
```

---

## 19) data/
Put the spreadsheet here:
- `data/FOR LANDING PAGE.xlsx`

If you only have CSV, use:
- `data/FOR LANDING PAGE.csv`

(Keep column headers exactly: SECTION, Title, SKU, URL)

---

## 20) README.md
```md
# Influencer Hat Selection

Mobile-first landing page + form for creators to pick up to 5 hats and rank them 1–5.

## Requirements
- Node.js 18+

## Setup
1) Create the project folder and add the files from this repo layout.
2) Put your spreadsheet here:
   - `data/FOR LANDING PAGE.xlsx` (preferred)
   - or `data/FOR LANDING PAGE.csv`

3) Create `.env.local` from `.env.local.example` and fill SMTP values.

## Run locally
```bash
npm install
npm run dev
```
Open http://localhost:3000

## How to update the catalog
Replace the file in `data/FOR LANDING PAGE.xlsx` and redeploy (or restart the server locally).

## Deploy (Vercel recommended)
1) Push to GitHub.
2) Import the repo in Vercel.
3) Add environment variables in Vercel Project Settings:
   - SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS
   - EMAIL_TO, EMAIL_FROM
4) Add the spreadsheet file into the repository under `/data` (or use Vercel storage + adjust loader).
5) Deploy.

> Note: This app reads the spreadsheet at runtime. On Vercel, files included in the deployment are available read-only.

## Notes
- Product images are loaded from remote URLs; if an image fails, a placeholder is shown.
- Selection rules enforced:
  - max 5 selected
  - ranks 1–5 must be unique and required for each selected
  - submit button disabled until valid

```

---

## 21) Project structure
```txt
influencer-hat-selection/
  app/
    actions.ts
    globals.css
    layout.tsx
    page.tsx
  components/
    ImageWithFallback.tsx
    InfluencerForm.tsx
    ProductCard.tsx
    StickyBar.tsx
    Top5Panel.tsx
    ui.tsx
  lib/
    catalog.ts
    types.ts
    validation.ts
  data/
    FOR LANDING PAGE.xlsx   (or .csv)
  .env.local.example
  next.config.mjs
  package.json
  postcss.config.mjs
  tailwind.config.ts
  tsconfig.json
  README.md
```

---

## 22) tsconfig.json
```json
{
  "compilerOptions": {
    "target": "ES2022",
    "lib": ["dom", "dom.iterable", "esnext"],
    "allowJs": false,
    "skipLibCheck": true,
    "strict": true,
    "noEmit": true,
    "esModuleInterop": true,
    "module": "esnext",
    "moduleResolution": "bundler",
    "resolveJsonModule": true,
    "isolatedModules": true,
    "jsx": "preserve",
    "incremental": true,
    "plugins": [{ "name": "next" }],
    "paths": {
      "@/*": ["./*"]
    }
  },
  "include": ["next-env.d.ts", "**/*.ts", "**/*.tsx"],
  "exclude": ["node_modules"]
}
```

---

### Behavior summary
- **Mobile-first** UI, 2-column grid on mobile, 4-column on desktop.
- Sticky top bar with Selected X/5 + Submit (disabled until valid).
- Search + SECTION filter chips.
- Max 5 selection enforced.
- Rank dropdown per selected item, with already-taken ranks disabled.
- Server action sends email via SMTP using Nodemailer + env vars.
- Friendly errors for catalog load failure, image failure placeholder, and no double submit.
