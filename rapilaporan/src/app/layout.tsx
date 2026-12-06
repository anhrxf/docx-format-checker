import type { Metadata, Viewport } from "next";
import { Inter } from "next/font/google";
import "./globals.css";

const inter = Inter({ subsets: ["latin"] });

export const metadata: Metadata = {
  title: "RapiLaporan — Cek & Rapikan Format Dokumen Akademik",
  description:
    "Audit dan perbaiki otomatis margin, kertas A4, font, serta spasi file .docx skripsi atau laporan langsung di browser.",
  manifest: "/manifest.webmanifest",
  appleWebApp: {
    capable: true,
    statusBarStyle: "default",
    title: "RapiLaporan",
  },
  other: {
    "apple-mobile-web-app-capable": "yes",
    "mobile-web-app-capable": "yes",
  },
};

export const viewport: Viewport = {
  width: "device-width",
  initialScale: 1,
  themeColor: "#f8fafc",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="id">
      <body className={`${inter.className} bg-slate-50 text-slate-900 antialiased`}>
        {children}
        {/* Opsional Vercel Analytics: setelah menginstal @vercel/analytics, import Analytics lalu render <Analytics /> */}
      </body>
    </html>
  );
}