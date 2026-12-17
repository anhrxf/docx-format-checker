import type { Metadata, Viewport } from "next";
import { Inter } from "next/font/google";
import { MotionProvider } from "@/components/MotionProvider";
import { WorkspaceProvider } from "@/context/WorkspaceContext";
import { AppNavbar } from "@/components/AppNavbar";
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
        <a
          href="#main-content"
          className="sr-only focus:not-sr-only focus:fixed focus:left-4 focus:top-4 focus:z-50 focus:inline-flex focus:min-h-11 focus:items-center focus:rounded-lg focus:bg-indigo-700 focus:px-4 focus:py-2 focus:text-sm focus:font-semibold focus:text-white focus:shadow-lg focus:outline-none focus:ring-2 focus:ring-indigo-600 focus:ring-offset-2"
        >
          Lewati ke konten utama
        </a>
        <MotionProvider>
          <WorkspaceProvider>
            <AppNavbar />
            {children}
          </WorkspaceProvider>
        </MotionProvider>
        {/* Opsional Vercel Analytics: setelah menginstal @vercel/analytics, import Analytics lalu render <Analytics /> */}
      </body>
    </html>
  );
}