iPhone 到货扫码 PWA 独立版

这是一套可部署的网页应用源码，不是已经上线的网址。
将整个文件夹部署到支持 HTTPS 的静态网站托管服务后，用 iPhone Safari 打开网址。

功能：
- 导入 Excel 四列：CODICE、ARTICOLO、QUANTITA、PREZZO
- 支持中文/意大利语常见表头别名，前 30 行查找表头
- 摄像头连续识别常见 EAN/UPC/Code 128 条码（ZXing）
- 单次扫码标记该条码所有匹配商品行已到货；数量仅供人工参考
- 重复扫码提醒、未知条码提示
- 多进货单、搜索、历史记录、删除
- IndexedDB 本机保存；PWA 缓存应用和扫码库

安装：
1. 把本文件夹内所有文件按原结构上传到 HTTPS 静态托管。
2. iPhone 用 Safari 打开网址，允许摄像头权限。
3. 首次访问保持联网，让页面和扫码库加载、缓存完成。
4. Safari 分享 -> 添加到主屏幕。
5. 导入 Excel -> 选择进货单 -> 打开摄像头扫码。

注意：
- iPhone 摄像头网页访问必须使用 HTTPS（或 localhost）。
- 首次加载需要联网；成功缓存后可离线使用已导入数据。
- 数据仅保存在当前 iPhone Safari 的 IndexedDB，不与 Windows 同步。
- 清除 Safari 网站数据可能删除进货单，请谨慎操作。
- 支持 .xlsx/.xlsm；旧 .xls 请另存为 .xlsx。
- 如果 Excel 已把条码开头的 0 删除，软件无法恢复，建议 CODICE 列设为文本。
- 目前未包含云备份/导出功能。
