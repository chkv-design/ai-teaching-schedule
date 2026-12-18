import type { Metadata } from 'next';
import './globals.css';

export const metadata: Metadata = {
  title: 'AI Teaching Schedule Generator (2026–2027)',
  description:
    'Generate complete S.1 / S.2 / S.3 year-long teaching schedules from class timetables, school calendars, and subject lesson sequences.',
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body className="min-h-screen antialiased">{children}</body>
    </html>
  );
}
