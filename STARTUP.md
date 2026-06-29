# 启动说明

这个项目是一个基于 Vite 的 PowerBI 风格在线仪表盘网站。

主要功能：

```text
上传 Excel / CSV 表格
覆盖保存最新数据
自选 X/Y 轴创建图表
保存仪表盘配置
支持指标卡、柱状图、折线图、饼图、组合图
支持日期字段按年、月、日聚合
再次上传相同字段表格后自动刷新仪表盘
```

## 外网访问地址

当前 Vercel 公网地址：

```text
https://shop-manager-li-n.vercel.app
```

如果打开后跳转到 Vercel 登录页，通常是 Vercel 开启了访问保护。

处理位置：

```text
Vercel Project Settings -> Deployment Protection
```

关闭 SSO / Password 等访问保护后，公网地址即可直接访问。

## 本地启动

在项目目录中运行：

```bash
npm install
npm run dev
```

启动后访问终端显示的地址，通常是：

```text
http://localhost:5173
```

## 局域网访问

如果需要让同一网络下的其他设备访问本机启动的项目，运行：

```bash
npm run dev -- --host 0.0.0.0
```

然后用本机局域网 IP 访问：

```text
http://你的电脑IP:5173
```

## 生产构建

构建项目：

```bash
npm run build
```

本地预览构建结果：

```bash
npm run preview
```

## Vercel 部署

项目已关联 GitHub 仓库：

```text
https://github.com/a895469093-commits/shop-manager.git
```

Vercel 项目名：

```text
shop-manager
```

Vercel 构建配置：

```text
Framework: Vite
Build Command: npm run build
Output Directory: dist
```

如果需要重新部署，可以在 Vercel 后台点击 Redeploy，或本地登录 Vercel CLI 后运行：

```bash
npx vercel --prod
```

## 数据保存方式

当前版本使用浏览器 `localStorage` 保存数据和仪表盘配置。

注意事项：

```text
每次上传 CSV 会替换旧数据
图表配置会保留
清理浏览器数据会清空数据和配置
换浏览器或换设备访问时不会自动同步旧配置
```

如果后续需要多设备同步、账号登录或长期云端保存，可以再接入 Supabase 数据库。

## 支持上传格式

```text
.xlsx
.xls
.csv
```

WPS 的 `.et` 格式浏览器端解析不稳定，建议先在 WPS 中另存为 `.xlsx` 后上传。
