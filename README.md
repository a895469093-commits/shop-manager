# PowerBI 风格在线仪表盘

基于 Vite 的在线仪表盘 Web 应用。交互参考 Power BI：左侧字段面板、中间报表画布、右侧可视化配置。

## 快速开始

### 本地运行

```bash
npm install
npm run dev
```

### 生产构建

```bash
npm run build
```

## 功能

- 上传 CSV 表格
- 上传 Excel 表格
- 每次上传替换当前保存的数据
- 自动识别字段
- 数据预览
- 自选 X 轴和 Y 轴
- 保存图表配置
- 指标卡、柱状图、折线图、饼图
- 组合图
- 图表新增、编辑、删除
- 日期字段按年、月、日聚合
- 再次上传相同字段数据后自动套用仪表盘配置

## 支持格式

```text
.xlsx
.xls
.csv
```

WPS 的 `.et` 文件建议先在 WPS 中另存为 `.xlsx` 后上传。

## 数据保存

当前版本使用浏览器 `localStorage` 保存数据和图表配置，不依赖后端服务。

如果更换浏览器、清理浏览器数据或换设备访问，需要重新上传数据并配置仪表盘。

## 部署到 Vercel

1. 在 GitHub 创建仓库，推送代码
2. 打开 https://vercel.com → Add New Project
3. 导入 GitHub 仓库
4. Framework 选择 Vite
5. Build Command 使用 `npm run build`
6. Output Directory 使用 `dist`
7. Deploy

## 技术栈

- Vite
- Vanilla JS
- Vercel
