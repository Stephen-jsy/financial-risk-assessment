import type { Metadata } from 'next';
import './globals.css';

export const metadata: Metadata = {
  title: '公司财务风险评估',
  description: '公司财务风险评估工具，支持Excel导入，自动评估清算、偿债、造血、持续经营、业绩五大风险。',
  keywords: ['财务风险评估', '财务分析', '风险评估', '企业财务'],
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="zh-CN">
      <body className="antialiased">
        {children}
      </body>
    </html>
  );
}
