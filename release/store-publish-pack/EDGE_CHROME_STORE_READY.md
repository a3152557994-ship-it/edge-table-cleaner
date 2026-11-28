# EdgeTableCleaner — Microsoft Edge Add-ons (¥0 免费入驻) & Chrome / Firefox 商店一键上架包

> **为什么首推 Microsoft Edge Add-ons 扩展商店？**
> 1. **开发者注册 100% 免费（¥0，免绑外币信用卡）**：打开 `https://partner.microsoft.com/dashboard/microsoftedge/public/login` 用微软个人账号直接开通；
> 2. **受众精准匹配**：国内政府、财务、招投标、高校内网电脑 100% 预装 Microsoft Edge 浏览器，搜「网页表格转 Excel / 合并单元格导出」自然搜索长尾极稳；
> 3. **零前置收费 + 后端定制变现**：插件本体 100% 免费开放攒口碑与装机量，弹窗底部自带「企业内网 ERP / 招投标系统批量报表定制联系入口」。

## 1. 待上传成品文件清单（均已通过 `web-ext lint` 0 报错校验）
- **Microsoft Edge / Chrome 商店安装包**：`../../dist/edge-table-cleaner-mv3.zip`
- **Firefox Add-ons (AMO) 商店安装包**：`../../dist/edge-table-cleaner-firefox-mv3.zip`（已含 `gecko.id` 与 `data_collection_permissions: none`，`0 errors / 0 warnings`）
- **商店主宣传截图 (`1280×800` PNG)**：`./store_screenshot_1280x800.png`
- **商店磁贴宣传图 (`440×280` PNG)**：`./store_tile_440x280.png`
- **必填公开隐私政策网址 (Privacy Policy URL)**：`https://a3152557994-ship-it.github.io/edge-table-cleaner/privacy.html`
- **官方网站网址 (Homepage URL)**：`https://a3152557994-ship-it.github.io/edge-table-cleaner/`

## 2. 商店表单直接复制粘贴文案

- **名称 (Name)**：`Edge Table Cleaner — 网页财务表格一键清洗转 Excel`
- **简短摘要 (Short Summary, ≤132 字)**：`100% 本地离线清洗网页复杂跨行(rowspan/colspan)表格，剥离货币符号与千分位，跨分页合并导出标准 Excel(.xlsx) 与 UTF-8 CSV。`
- **分类 (Category)**：`Productivity`（效率与办公）
- **权限审核说明 (Permissions Justification — 粘贴给审核员秒过)**：
  - `activeTab` & `scripting`: Triggered strictly when the user clicks the toolbar icon to read `<table>` DOM nodes on the current tab and unmerge `rowspan`/`colspan` cells locally.
  - `storage`: Stores temporary multi-page table rows locally in `chrome.storage.local` on the user's device before Excel/CSV export. Zero external network transmission.
