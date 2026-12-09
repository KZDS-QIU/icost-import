# iCost Import

iCost Import 是整理微信和支付宝账单的 Skill。它参考 iCost 历史记录和用户明确规则，集中核对疑问，再用脚本填写并校验 iCost 官方导入模板。用户在 iCost 选择账本并导入。

## 从 GitHub 安装到 Codex

发布此仓库后，将下面的 `OWNER/REPO` 换成 GitHub 仓库的实际路径。私有仓库需要当前 Git 凭据有读取权限。 [Codex 插件命令](https://learn.chatgpt.com/docs/cli/reference#codex-plugin-marketplace)

```powershell
codex plugin marketplace add OWNER/REPO --ref main
codex plugin add icost-import@icost-marketplace
```

有新版时刷新 GitHub 来源，再安装对应版本。 [OpenAI 插件目录示例](https://github.com/openai/community-plugins#update-or-remove)

```powershell
codex plugin marketplace upgrade icost-marketplace
codex plugin add icost-import@icost-marketplace
```

## 在 ChatGPT Work 中同步

工作区管理员可在 **Admin → Plugins → Add → Import marketplace** 导入仓库地址，跟踪 `main`。同步后从 Plugins 安装并在 Work 对话里选用 `icost-import`。更新可以等每日同步，也可以在后台点 **Sync now**。已有手动上传的插件如需保留原入口，按官方步骤使用同工作区的 `pluginId` 迁移。 [ChatGPT 工作区从 GitHub 导入与同步](https://learn.chatgpt.com/docs/enterprise/plugin-management)

## 本地试跑

脚本使用 Python 3.10 或更新版本的标准库。下载 [iCost 官方模板](https://file.icostapp.com/icost_template.xlsx)，将示例命令中的模板路径改成实际位置，并指定一个可写的新文件名。试跑使用随插件提供的虚构确认清单。

```powershell
python plugins/icost-import/skills/icost-import/scripts/export_icost.py `
  plugins/icost-import/skills/icost-import/references/confirmation-example.json `
  --template "C:/path/to/icost_template.xlsx" `
  --output "C:/path/to/icost-mock.xlsx"
```

脚本会在交付前重新打开成品并核对行值和模板结构。个人账单、规则摘要、真实确认清单及实际输出存放在自己的私有目录。
