# ate_manual2program

基于 MinerU+大模型的芯片手册自动化 Data Agent，可从芯片 PDF/图片手册中自动提 取 DC Specs、Pinmap、Level 参数及 Test Instance 测试项，生成标准化汇总 Excel， 并保留 JSON 数据备份，全程自动化执行，适用于 Teradyne J750 ATE 测试程序准备 场景，高效替代人工解析芯片手册的繁琐流程。 

## 📋 项目概述 

## 项目背景 

芯片测试程序准备过程中，需人工从芯片手册（PDF/图片格式）中提取管脚定义、电 平参数、测试实例等关键信息，不仅效率低下，且易因人工操作出现数据错误，影响 后续 ATE 测试流程。 

## 核心目标 

- 自动化解析芯片手册（支持 PDF、JPG、PNG、BMP 格式），无需人工干预 

- 提取 4 类核心数据：DC Specs、Pinmap、Level、Test Instance 

- 生成标准化汇总 Excel（含 4 个专属 Sheet），适配 ATE 测试程序规范 

- 保留 JSON 数据备份，支持数据追溯与二次使用 

- 提供完整结构化日志，便于问题排查与流程追溯 

## 核心功能 

1. PDF/图片解析：基于 MinerU 工具，单次解析复用结果，支持表格与文本提取 

2. DC Specs 提取：提取芯片管脚电压条件 

3. Pinmap 提取：识别管脚定义表格，过滤无效管脚，对管脚类型进行标准化映射 

4. Level 参数生成：基于 Pinmap 数据，按管脚类型自动生成对应 Level sheet 

5. Test Instance 提取：提取芯片部分直流电气特性测试项，生成符合 IG-XL Template 规范的测试程序 

6. 数据输出：生成 4 合 1 汇总 Excel、JSON 备份文件、结构化运行日志 

## 🔧 环境要求 

## 基础环境 

- 操作系统：Windows 10+ 

- Python 版本：3.10-3.13 

- 存储空间：至少 100MB（用于存储依赖、日志、输出文件） 

## 依赖库清单 

所有依赖已整理至 requirements.txt，一键安装即可。 

## 📥 安装与部署 

## **1.** 克隆仓库 

bash 

# 克隆 GitHub 仓库（替换为你的仓库地址） git clone https://github.com/你的用户名/chip-manual-data-agent.git cd chip-manual-data-agent 

## **2.** 安装依赖 

bash 

# 使用 pip 安装所有依赖 pip install -r requirements.txt 

## **3.** 配置环境变量 

项目使用环境变量管理敏感信息（API 密钥等），步骤如下： 

1. 复制项目根目录下的 test.env 文件 

2. 编辑 test.env 文件，填入以下必填信息： 

env 

# .env 文件内容（必填项） 

MINERU_TOKEN=你的 MinerU API 密钥 LLM_API_KEY=你的大模型 API 密钥 LLM_BASE_URL=你的大模型 API 地址（如 https://api.deepseek.com） LLM_MODEL=使用的大模型名称（如 deepseek-v4-flash） 

## **4.** 准备待处理文件 

在项目根目录下，创建 datasheet 文件夹，将需要处理的芯片手册文件（PDF、 JPG、JPEG、PNG、BMP）放入该文件夹，支持多文件批量处理。 

## 🔧 运行步骤 

配置完成后，执行以下命令启动程序，全程自动化执行，无需人工干预： 

bash # 启动主程序 python chip_manual_data_agent.py 

## 运行流程说明 

1. 程序启动后，自动扫描 datasheet 文件夹中的所有支持格式文件 

2. 对每个文件，先通过 MinerU 解析，获取结构化文本与表格内容（仅解析 1 次，复 用结果） 

3. 依次执行：DC Specs 提取 → Pinmap 提取 → Level 生成 → Test Instance 提 

取 

4. 动保存 JSON 备份文件至 json_file/ 目录（按文件名分类） 

5. 生成汇总 Excel 文件，保存至 output/ 目录 

6. 生成结构化运行日志，保存至 logs/ 目录 

## 📊 输出说明 

程序运行后，会在项目根目录生成 3 个核心目录，所有输出文件按规范命名，便于管 理与追溯。 

## **1. json_file/** （ **JSON** 备份目录） 

按每个待处理文件创建子目录，保存 4 类数据的 JSON 备份： 

- DC_Specs.json：DC Specs 提取结果 

- Pinmap.json：Pinmap 提取结果 

- xxx_level.json：Level 参数生成结果（xxx 为文件名） 

- Test_Instance.json：Test Instance 提取结果 

## **2. output/** （ **Excel** 输出目录） 

保存汇总 Excel 文件，命名规则：文件名_时间戳.xlsx，Excel 包含 4 个 Sheet： 

- DC Specs：电源管脚电压及衍生电平参数 

- Pinmap：管脚名称、类型映射，过滤无效管脚 

- Level：基于 Pinmap 生成的 Level sheet 

- Test Instances：符合 IG-XL Template 规范的测试项实例 

## **3. logs/** （运行日志目录） 

保存结构化运行日志，命名规则：时间戳.log，日志包含： 

- 程序启动、结束时间，总耗时 

- 每个文件的处理步骤、耗时 

- 工具调用（MinerU、LLM）的执行状态 

- 数据提取条数、JSON 解析状态 

- 错误信息（若有），便于问题排查 

## 🔧 常见问题排查 

- 问题 **1** ：未找到任何支持的文件 → 检查 pdf_dir 路径是否正确，及 datasheet 

- 文件夹中有支持格式的文件（PDF/JPG/PNG/BMP）。 

- 问题 **2** ： **JSON** 解析失败 → 检查 LLM API 密钥、Base URL 是否正确，确认大模 

- 型正常响应；若仍失败，可适当调整 LLM 提示词（位于代码中全局常量部分）。 

- 问题 **3** ： **MinerU** 解析失败 → 检查 MinerU Token 是否有效，确保网络正常，可 

- 重启程序重试。 

- 问题 **4** ： **Excel** 生成失败 → 检查 openpyxl 库是否安装成功，确保输出目录 

- （output/）有写入权限。 

- 问题 **5** ：依赖安装失败 → 升级 pip 版本（pip install --upgrade pip），再重新 

- 安装依赖。 

## 🔧 注意事项 

1. 确保 MinerU Token 和 LLM API 密钥有效，避免因密钥过期导致程序异常。 

2. 待处理的芯片手册需清晰可辨，避免 OCR 识别错误。 

3. 批量处理时，建议单次处理不超过 10 个文件，避免因内存不足或 API 调用频率限 制导致失败。 

4. 日志文件和输出文件会自动按时间戳命名，不会覆盖历史数据，可放心多次运行。 

## 🔧 相关文件说明 

|相关文件说明||
|---|---|
|文件/目录|说明|
|chip_manual_data_agent.py|主程序入口，包含完整执行<br>流水线|
|requirements.txt|项目依赖清单，一键安装|
|test.env|环境变量模板|



## 🔧 联系与说明 

项目用于比赛提交，基于公开第三方库实现核心功能，无侵权行为。 

若有部署、运行相关问题，可参考常见问题排查，或补充日志信息进行问题定位。 |（注：文档部分内容可能由 AI 生成） 


