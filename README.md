# 公司财务风险评估工具

一个专业的财务风险评估工具，支持 Excel 数据导入，自动评估企业五大风险指标。

## 功能特点

- **Excel 导入** - 支持 .xlsx, .xls, .csv 格式，自动识别公司名称
- **五大风险评估**
  - 清算风险（净资产状况）
  - 偿债风险（流动比率、短期偿债能力）
  - 造血能力风险（经营性现金流）
  - 持续经营风险（现金消耗时间）
  - 经营业绩风险（营收、净利润增速）
- **财务总结报告** - 自动生成供应商优势分析和风险提示
- **PDF 导出** - 一键导出完整的财务风险评估报告
- **响应式设计** - 支持桌面端和移动端

## 技术栈

- **框架**: Next.js 16 (App Router)
- **UI**: React 19 + Tailwind CSS 4
- **组件**: shadcn/ui
- **Excel 解析**: xlsx
- **PDF 生成**: jsPDF + html2canvas

## 快速开始

### 安装依赖

```bash
npm install
# 或
pnpm install
```

### 开发模式

```bash
npm run dev
```

访问 http://localhost:3000

### 生产构建

```bash
npm run build
npm run start
```

## 部署到 Vercel

### 方式一：一键部署

[![Deploy with Vercel](https://vercel.com/button)](https://vercel.com/new/clone?repository-url=https://github.com/你的用户名/financial-risk-assessment)

### 方式二：手动部署

1. 将代码推送到 GitHub
2. 访问 [Vercel Dashboard](https://vercel.com/dashboard)
3. 点击 **Add New Project**
4. 导入你的 GitHub 仓库
5. 点击 **Deploy**

详细步骤请查看 [VERCEL_DEPLOY.md](./VERCEL_DEPLOY.md)

## 使用说明

### 数据输入

1. 点击 **上传数据** 按钮，选择 Excel 文件
2. 或手动输入各年度财务数据
3. 支持两种 Excel 格式：
   - 格式1：风险类型 + 指标 + 年份数据
   - 格式2：指标 + 年份数据（无风险类型列）

### 风险评价

- 查看五大风险维度的评估结果
- 红色圆点 = 触发风险
- 绿色圆点 = 未触发风险

### 财务总结

- 查看供应商优势分析
- 查看风险提示
- 导出 PDF 报告

## 项目结构

```
├── src/
│   ├── app/
│   │   ├── page.tsx          # 主页面
│   │   ├── layout.tsx        # 布局
│   │   └── globals.css       # 全局样式
│   ├── components/
│   │   └── ui/               # UI 组件
│   └── lib/
│       └── utils.ts          # 工具函数
├── package.json
├── next.config.ts
├── tailwind.config.ts
└── tsconfig.json
```

## License

MIT
