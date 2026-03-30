# Vercel 部署指南

## 项目信息

- **项目名称**: 公司财务风险评估工具
- **技术栈**: Next.js 16 + React 19 + TypeScript
- **包管理器**: pnpm

---

## 方式一：通过 Vercel CLI 部署（推荐）

### 步骤 1：安装 Vercel CLI

```bash
npm install -g vercel
```

### 步骤 2：登录 Vercel

```bash
vercel login
```

### 步骤 3：部署项目

在项目根目录执行：

```bash
vercel
```

首次部署会询问一些问题：
- **Set up and deploy?** → Yes
- **Which scope?** → 选择你的账户
- **Link to existing project?** → No
- **Project name** → 输入项目名称（或使用默认）
- **Directory** → ./ （当前目录）
- **Modify settings?** → No

### 步骤 4：生产环境部署

```bash
vercel --prod
```

部署成功后会显示访问 URL，例如：`https://your-project.vercel.app`

---

## 方式二：通过 GitHub 自动部署

### 步骤 1：将代码推送到 GitHub

```bash
git init
git add .
git commit -m "Initial commit: 财务风险评估工具"
git branch -M main
git remote add origin https://github.com/你的用户名/你的仓库名.git
git push -u origin main
```

### 步骤 2：在 Vercel 导入项目

1. 访问 [Vercel Dashboard](https://vercel.com/dashboard)
2. 点击 **Add New** → **Project**
3. 选择 **Import Git Repository**
4. 授权 GitHub 并选择你的仓库
5. 点击 **Import**

### 步骤 3：配置项目

Vercel 会自动检测 Next.js 项目，默认配置即可：

- **Framework Preset**: Next.js
- **Root Directory**: ./
- **Build Command**: `pnpm run build`
- **Output Directory**: .next
- **Install Command**: `pnpm install`

### 步骤 4：部署

点击 **Deploy** 按钮，等待部署完成。

---

## 重要配置

### 环境变量（如需要）

本项目当前不需要环境变量。如果未来添加了需要环境变量的功能：

1. 在 Vercel Dashboard 中进入项目设置
2. 选择 **Environment Variables**
3. 添加所需的环境变量

### 构建配置

确保 `package.json` 中有以下脚本：

```json
{
  "scripts": {
    "build": "npx next build",
    "start": "npx next start"
  }
}
```

---

## 常见问题

### 1. 构建失败：找不到模块

确保使用 pnpm 安装依赖：

```bash
pnpm install
```

### 2. 部署后页面空白

检查浏览器控制台错误，通常是客户端代码问题。

### 3. 需要更新部署

**CLI 方式**：
```bash
vercel --prod
```

**GitHub 方式**：
```bash
git add .
git commit -m "Update"
git push
```
Vercel 会自动重新部署。

---

## 访问你的应用

部署成功后，你可以通过以下 URL 访问：

- **生产环境**: `https://你的项目名.vercel.app`
- **预览环境**: 每次推送都会生成一个预览 URL

---

## 项目功能

- ✅ Excel 文件导入（支持 .xlsx, .xls, .csv）
- ✅ 自动识别公司名称
- ✅ 五大风险评估（清算、偿债、造血能力、持续经营、经营业绩）
- ✅ 财务总结报告
- ✅ PDF 导出功能
- ✅ 响应式设计，支持移动端

---

## 技术支持

如有问题，请检查：
1. Vercel Dashboard 中的构建日志
2. 浏览器开发者工具的控制台
