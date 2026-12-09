# iCost Import

我做了一个整理账单的小工具。把**微信支付或支付宝**导出的账单发给它，它会先按你的习惯整理，再把拿不准的交易集中列出来。你确认后，它用 **iCost 官方通用导入模板**做成一份 `.xlsx`，你拿这份 Excel 到 iCost 里选账本、预览并导入。这个 Skill 是个人项目，iCost 和 OpenAI 都没有发布它。 [iCost 模板说明](https://help.icostapp.com/guide/import/template.html)

## 怎么用

1. 在 ChatGPT 新对话里输入 `@`，选中 `icost-import`，先上传几笔消费试一试。你也可以附上 iCost 历史导出，方便它参考已有的分类、账户和备注，并检查重复账单。
2. 直接告诉它你怎么记。比如「地铁归到交通，备注统一写通勤」。有些情况历史里没出现，你可以在对话里直接补充。如果换了新对话，把上次的已确认规则摘要贴过去，方便接着用。
3. 核对它列出的疑问和出表范围，再下载校验过的 Excel。当前对话若拿不到模板，就同轮上传 [iCost 官方模板](https://file.icostapp.com/icost_template.xlsx)。
4. 到 iCost 里选好关联账本，先看预览。几笔试跑对得上，再处理大批账单。

## 在哪里用

| 入口 | 使用情况 |
| --- | --- |
| **ChatGPT Work** | 已完成账单整理、出表和下载试跑。 |
| **ChatGPT 普通聊天** | 已实测从 GitHub Releases 下载插件 ZIP，在 ChatGPT 上传并安装后，可以在普通聊天里用 `@` 调用 `icost-import`。普通聊天里的 Excel 出表仍待实测。 |
| **Codex** | 本地已验证。安装后新开一个本机 Codex 对话，用 `$` 搜索 `icost-import`。 |

桌面端的 GitHub 插件市场是这台电脑的安装来源。想在网页版 ChatGPT 用，需要让那个账号或工作区也能访问该插件。私有仓库需要读取权限才能下载或同步。 [ChatGPT 插件使用说明](https://learn.chatgpt.com/docs/plugins)

## 安装和更新

### ChatGPT

**普通聊天和 Work 都可以用 ZIP 安装。** 从 [GitHub Releases 下载插件 ZIP](https://github.com/KZDS-QIU/icost-import/releases/latest/download/icost-import.zip)，用有上传权限的账号在 ChatGPT「插件」页添加。上传后打开插件详情，点「安装插件」。新开一个「聊天」或「工作」对话，输入 `@` 并选中 `icost-import`。

以后要升级，下载新版 ZIP，在**原插件**的详情页点「上传新版本」。ZIP 方式由你决定什么时候更新。 [ChatGPT ZIP 安装与更新](https://help.openai.com/en/articles/20001256-plugins-in-chatgpt)

如果想从 GitHub 自动同步，工作区管理员可以在后台导入此插件市场并跟踪 `main`。工作区会每日检查，也可以点 **Sync now**。已有 ZIP 插件可按官方说明迁移并保留原来的插件入口。 [GitHub 同步说明](https://learn.chatgpt.com/docs/enterprise/plugin-management)

### Codex

在桌面端添加插件市场，来源填 `https://github.com/KZDS-QIU/icost-import.git`，Git 引用填 `main`，稀疏路径留空。添加后，在市场里安装 `icost-import`。也可以把下面两行交给本机 Codex 执行。 [Codex 安装说明](https://learn.chatgpt.com/docs/cli/reference#codex-plugin)

```powershell
codex plugin marketplace add https://github.com/KZDS-QIU/icost-import.git --ref main
codex plugin add icost-import@icost-marketplace
```

更新时先刷新市场，再安装新版。 [Codex 更新示例](https://github.com/openai/community-plugins#update-or-remove)

```powershell
codex plugin marketplace upgrade icost-marketplace
codex plugin add icost-import@icost-marketplace
```

<details>
<summary>用虚构清单在本机试跑脚本</summary>

需要 Python 3.10 或更新版本。下载 [iCost 官方模板](https://file.icostapp.com/icost_template.xlsx)，把下面的模板路径和输出路径换成自己的位置。输出用一个新文件名。

```powershell
python plugins/icost-import/skills/icost-import/scripts/export_icost.py `
  plugins/icost-import/skills/icost-import/references/confirmation-example.json `
  --template "C:/path/to/icost_template.xlsx" `
  --output "C:/path/to/icost-mock.xlsx"
```

脚本会重新打开成品，核对行值和模板结构。实际账单、记账规则、确认清单和导出的文件请留在自己的私有目录。

</details>
