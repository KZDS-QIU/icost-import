# iCost 账单导入

我做了一个整理个人账单的小工具。把**微信支付或支付宝**导出的账单发给它，它会按你的习惯整理，把拿不准的交易列出来让你确认。确认后，它用 **iCost 官方通用导入模板**生成一份 `.xlsx`，你拿这份表格到 iCost 里预览并导入。这个 Skill 是个人项目，非 iCost 或 OpenAI 官方发布。 [iCost 模板说明](https://help.icostapp.com/guide/import/template.html)

## 出表前先准备官方模板

**请手动下载原版 [icost_template.xlsx](https://file.icostapp.com/icost_template.xlsx)，和账单一起上传到当前 ChatGPT 对话。** 在 Codex 本地使用时，直接给它可读取的模板文件路径即可。模板已经在当前对话里且能读取时，可以直接复用。

暂时没有模板也可以先核对账单。生成 Excel 前，需要补上这份官方模板。

## 手动安装和更新

[下载最新版 icost-import.zip](https://github.com/KZDS-QIU/icost-import/releases/latest/download/icost-import.zip)。这是私有仓库，下载账号需要有读取权限。

### ChatGPT 普通聊天和 Work

在 ChatGPT 的「插件」页上传 ZIP，打开插件详情后点「安装插件」。新开一个普通聊天或 Work 对话，输入 `@`，选中「iCost 账单导入」。也可以按安装标识 `icost-import` 搜索。

以后要升级，下载更高版本的 ZIP，在**原插件详情页**点「上传新版本」。 [ChatGPT ZIP 安装与更新](https://help.openai.com/en/articles/20001256-plugins-in-chatgpt)

### Codex 本地

解压同一个 ZIP，把里面的 `skills/icost-import/` 整个文件夹复制到项目的 `.agents/skills/icost-import`。新开一个 Codex 对话，输入 `$` 选择「iCost 账单导入」，也可以搜索 `icost-import`。以后可以下载新版 ZIP，替换这份文件夹。 [Codex 技能目录说明](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills)

## 第一次怎么用

1. **先拿几笔消费试一下。** 发微信或支付宝账单和官方模板。如果手边有 iCost 历史导出，也可以一起发，方便参考分类、账户和备注，以及核对重复交易。
2. **直接告诉它你怎么记。** 比如「地铁归到交通，备注写通勤」。历史里没有的习惯也可以补充。换新对话时，把上次的规则摘要贴进去，就能接着用。
3. **确认有疑问的交易。** 等它把拿不准的项目集中列出来，你确认后再下载校验过的 Excel。
4. **在 iCost 里预览并导入。** 先选好账本，核对几笔的金额、账户和分类。试跑对得上，再处理整批账单。

<details>
<summary>用虚构清单在本机试跑脚本</summary>

需要 Python 3.10 或更新版本。把下面的模板和输出路径换成自己电脑上的位置，输出使用新文件名。

```powershell
python plugins/icost-import/skills/icost-import/scripts/export_icost.py `
  plugins/icost-import/skills/icost-import/references/confirmation-example.json `
  --template "C:/path/to/icost_template.xlsx" `
  --output "C:/path/to/icost-mock.xlsx"
```

脚本会重新打开成品，核对每行和模板结构。实际账单、记账规则、确认清单和导出的文件请留在自己的私有目录。

</details>
