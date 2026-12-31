# FCST 渠道看板

[下载看板](https://github.com/Jatandleah/fcst-dashboard/raw/refs/heads/main/index.html) 后用浏览器打开即可离线使用。如浏览器显示源码，请在仓库中打开 index.html 并选择 Download raw file。

按月份、店铺和系列筛选，点击系列查看 SKU。2026 年 11 月实绩截至 16 日。页面内嵌经营数据，请仅向获授权的人员分享，勿公开发布。

## 月度维护

下载仓库并解压，在项目的上一级目录放置原始的抖音三店-FCST预估.xlsx 和视频号-FCST预估.xlsx。请勿将原始工作簿提交到仓库。

在看板底部导出更新底表，填好当月每店每款的累计数据和截止日期。保存为 UTF-8 CSV，放入项目下的月度更新目录，文件名以年月日开头。按文件名排序，后续文件覆盖同一月份、店铺和编码的非空字段。更换截止日请重新提供全部实际指标。

使用 Python 3.10 或更高版本安装 openpyxl 后，在项目目录运行 python build.py。核对月度合计后提交新的 index.html。保留历次月报以便重新生成。

