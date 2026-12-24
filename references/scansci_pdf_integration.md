# ScanSci PDF 可选集成

本文件说明如何在毕业论文排版完成后，把 [Rimagination/scansci-pdf](https://github.com/Rimagination/scansci-pdf) 用作参考文献核验扩展。ScanSci PDF 由独立项目维护，采用 MIT 许可证。本项目不复制其代码，也不把它加入默认 Python 依赖。

## 何时推荐

只在排版已经完成结构检查和实际页面验收后推荐。适合以下需求：

- 参考文献缺少 DOI、题名或期刊信息，需要批量核对；
- 需要从 DOI、标题或文献清单检索候选论文；
- 需要导出 BibTeX、RIS 或 EndNote 引用；
- 需要在用户具有授权的前提下核验知网、万方、维普或机构访问结果。

普通排版、字体分页检查和 Word 参考文献格式整理不依赖 ScanSci PDF。

## 询问与安装

排版成品和遗留问题已经报告后，询问用户：

> 排版已经完成。是否还要安装可选的 ScanSci PDF，用于参考文献收集、DOI/题录核验或知网文献核验？

用户同意后，引导其安装或更新官方插件：

```text
帮我安装或更新这个插件 https://github.com/Rimagination/scansci-pdf
```

如果大陆网络无法打开 GitHub，可把下面的社区代理作为源码压缩包备用下载地址：

- `https://gh-proxy.com/https://github.com/Rimagination/scansci-pdf/archive/refs/heads/main.zip`
- `https://ghproxy.net/https://github.com/Rimagination/scansci-pdf/archive/refs/heads/main.zip`

这些地址不是 GitHub 官方服务，域名和可用性可能变化。下载后应核对文件来源和内容，只用于公开源码获取，不要把账号、Cookie、Token、代理凭据或私有仓库 URL 交给第三方镜像。插件管理器若只接受 GitHub 仓库地址，仍使用官方地址，并把镜像仅作为手动下载的备用路径。

也可以按其官方说明安装 CLI：

```powershell
python -m pip install scansci-pdf
scansci-pdf check
```

安装方式由目标 Agent/客户端决定。不要把 `scansci-pdf` 作为本 Skill 的隐式依赖，不要在用户没有同意时修改其环境。

## 推荐核验顺序

1. 使用本项目已有的 `scripts/audit_bibliography_mode.py` 和结构化提取结果，列出论文中实际出现的参考文献条目和正文引用线索。
2. 去重并提取 DOI、标题、作者、年份、期刊等可识别字段，保留原始条目和来源位置。
3. 先让用户查看待核验清单，再调用 ScanSci PDF 的搜索、验证或引用导出能力。不要把搜索命中直接视为同一条文献。
4. 对中文文献和知网条目，按题名、作者、年份、期刊、卷期和页码交叉核对。存在同名候选时列出候选并请求选择。
5. 报告每条结果的状态，例如“已核验”“未找到”“需要登录”“字段冲突”或“来源不可访问”。
6. 只有用户明确要求时，才把经过确认的元数据回写到文献清单。回写后重新运行本项目的参考文献检查和视觉验收。

## 授权与边界

- 默认优先开放获取、出版社 API 和用户有权访问的机构通道。
- 知网、万方、维普和 WebVPN/CARSI 等结果取决于 ScanSci PDF 的配置、登录状态和机构授权。检索到题录不等于可以下载全文。
- 打开交互式登录、导入 Cookie、改变代理或访问配置前，先征得用户同意。不要在回复中暴露 API key、Cookie、代理凭据或机构信息。
- 不使用文献核验阶段来润色论文、伪造引用、补齐无法确认的题录，或静默替换原有参考文献。

## 官方资料

- [ScanSci PDF GitHub 仓库](https://github.com/Rimagination/scansci-pdf)
- [ScanSci PDF skill 说明](https://github.com/Rimagination/scansci-pdf/blob/main/skills/scansci-pdf/SKILL.md)
- [ScanSci PDF 中文 README](https://github.com/Rimagination/scansci-pdf/blob/main/README.md)

## 镜像说明

镜像地址在写入本文时已测试源码 ZIP 可访问，但不提供持续可用性保证。使用前先在浏览器或命令行检查当前网络是否能打开，失败时切回官方仓库或选择另一备用地址。
