# iCost 账单导入

iCost 账单导入是一个给 ChatGPT 用的个人记账 Skill，支持**微信支付和支付宝**导出的账单。它按你的记账习惯整理交易，把拿不准的地方集中列给你确认，再用 **iCost 官方通用导入模板**生成 `.xlsx`。拿到表格后，你可以在 iCost 里预览并导入。

这是个人维护的非官方 Skill。

## 出表前先准备官方模板

打开 [iCost 官方模板导入说明](https://help.icostapp.com/guide/import/template.html)，点页面里的「点击下载模板」，把下载的 `icost_template.xlsx` 和账单一起上传到 ChatGPT。当前对话已经有可读取的模板时，可以直接复用。

暂时没有模板也可以先核对账单。生成 Excel 前，需要补上这份官方模板。

## 在 ChatGPT 安装和更新

从 [GitHub Releases](https://github.com/KZDS-QIU/icost-import/releases/latest) 下载 `icost-import.zip`。在 ChatGPT 的「插件」页上传 ZIP，打开详情后点「安装插件」。新开一个对话，输入 `@`，选中「iCost 账单导入」。也可以搜索 `icost-import`。

以后要升级，下载更高版本的 ZIP，在**原插件详情页**点「上传新版本」。 [ChatGPT ZIP 安装与更新](https://help.openai.com/en/articles/20001256-plugins-in-chatgpt)

## 第一次怎么用

1. **先拿几笔消费试一下。** 发微信或支付宝账单和官方模板。如果手边有 iCost 历史导出，也可以一起发，方便参考分类、账户和备注，以及核对重复交易。
2. **直接告诉它你怎么记。** 比如「地铁归到交通，备注写通勤」。历史里没有的习惯也可以补充。换新对话时，把上次的规则摘要贴进去，就能接着用。
3. **确认有疑问的交易。** 等它把拿不准的项目集中列出来，你确认后再下载校验过的 Excel。
4. **在 iCost 里预览并导入。** 先选好账本，核对几笔的金额、账户和分类。试跑对得上，再处理整批账单。

实际账单和生成的表格可以保存在你自己的目录里。
