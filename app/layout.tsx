import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Sistema Condominium · Administración Integral',
  description: 'Plataforma de gestión financiera, operativa y de mantenimiento para condominios'
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="es">
      <head>
        <meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover" />
        <link
          href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@500;700&family=DM+Sans:wght@400;500;700&display=swap"
          rel="stylesheet"
        />
      </head>
      <body>{children}</body>
    </html>
  );
}
