# 店铺管理系统

基于 Vite + Supabase 的店铺管理 Web 应用。

## 快速开始

### 1. 创建 Supabase 项目

1. 打开 https://supabase.com 注册/登录
2. 点击 "New project"，填写信息创建
3. 创建后进入 SQL Editor，粘贴 `supabase-schema.sql` 中的内容运行
4. 进入 Project Settings → API，复制：
   - `Project URL` → 即 `VITE_SUPABASE_URL`
   - `anon public key` → 即 `VITE_SUPABASE_ANON_KEY`

### 2. 配置环境变量

```bash
cp .env.example .env
# 编辑 .env 填入上面获取的值
```

### 3. 本地运行

```bash
npm install
npm run dev
```

### 4. 部署到 Vercel

1. 在 GitHub 创建仓库，推送代码
2. 打开 https://vercel.com → Add New Project
3. 导入 GitHub 仓库
4. 在 Environment Variables 中添加：
   - `VITE_SUPABASE_URL`
   - `VITE_SUPABASE_ANON_KEY`
5. Deploy

## 技术栈

- Vite
- Supabase (PostgreSQL)
- Vanilla JS
- Vercel
