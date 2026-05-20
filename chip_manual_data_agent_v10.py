import os
import json
import time
import logging
from pathlib import Path
from dotenv import load_dotenv
from datetime import datetime

from mineru import MinerU, FileParam
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

# -------- 加载环境变量（统一管理） --------
load_dotenv("test.env")

MINERU_TOKEN = os.getenv("MINERU_TOKEN")
LLM_API_KEY = os.getenv("LLM_API_KEY")
LLM_BASE_URL = os.getenv("LLM_BASE_URL")
LLM_MODEL = os.getenv("LLM_MODEL")

# -------- 日志配置（自动输出到文件 + 控制台）--------
log_dir = Path("./logs")
log_dir.mkdir(exist_ok=True)
log_filename = datetime.now().strftime("chip_agent_%Y%m%d_%H%M%S.log")
log_path = log_dir / log_filename

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(log_path, encoding="utf-8"),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# ==============================================================================
# ======================== 【全局常量：所有提取Prompt】 ========================
# ==============================================================================
# DC Specs 提取提示词
EXTRACT_PROMPT_DC = (
'你是一个芯片手册管脚信息提取专家。下面是MinerU从芯片手册中提取的所有内容，包含文本和表格。\n'
'你必须严格按照以下步骤执行，处理相应数据：\n'
'1. 找到名为“推荐工作条件”的相关内容。\n'
'2. 找到推荐工作条件中的电源管脚的电压条件，包括管脚名称、电压值和单位。\n'
'3. 电压值应当包含3个子单元"A","B","C"。电压值如果是一个范围，则"A"=其平均值，"B"=最小值，"C"=最大值；电压值如果是一个固定值，则"A"=该固定值，"B"=该固定值*90%，"C"=该固定值*110%。\n'
'4. 必须解析的内容，严格对应字段定义，解析内容配合步骤5不进行独立输出：\n'
'   - 【Symbol】：对应管脚名称，直接使用电源管脚的名称，如"VDDA"、"VCC"\n'
'   - 【Name】：直接使用以下3个文本内容，包括"nor"、"min"、"max"，严格对应大小写\n'
'   - 【Val】：直接使用以下3个文本内容，包括"Typ"、"Min"、"Max"，严格对应大小写\n'
'   - 【Typ】：对应典型电压值，直接使用"A"的对应值\n'
'   - 【Min】：对应参数最小值，直接使用"B"的对应值\n'
'   - 【Max】：对应参数最大值，直接使用"C"的对应值\n'
'5. 对于每个电源管脚，分别生成3组数据"X","Y","Z"，每组数据包含【Symbol】【Name】【Val】【Typ】【Min】【Max】。\n'
'	"X"组中，【name】为"nor",【Val】为"Typ";"Y"组中，【name】为"min",【Val】为"Min";"Z"组中，【name】为"max",【Val】为"Max";其余内容按照4.中规则填写。\n'
'6. 对于每个电源管脚，分别生成4类数据""电源管脚名称"_VIL",""电源管脚名称"_VIH",""电源管脚名称"_VOL",""电源管脚名称"_VOH"。每类数据包含【Symbol】【Name】【Val】【Typ】【Min】【Max】。\n'
'	""电源管脚名称"_VIL"类内容中：\n'
'   - 【Symbol】："电源管脚名称"_VIL\n'
'   - 【Name】：直接使用以下3个文本内容，包括"nor"、"min"、"max"，严格对应大小写\n'
'   - 【Val】：直接使用以下3个文本内容，包括"Typ"、"Min"、"Max"，严格对应大小写\n'
'   - 【Typ】：0\n'
'   - 【Min】：0\n'
'   - 【Max】：0\n'
'   对于每个""电源管脚名称"_VIL"类，实际生成3组数据"L0","M0","N0"。\n'
'	"L0"组中，【name】为"nor",【Val】为"Typ";"M0"组中，【name】为"min",【Val】为"Min";"N0"组中，【name】为"max",【Val】为"Max";其余内容按照""电源管脚名称"_VIL"类内容规则填写。\n'
'	""电源管脚名称"_VIH"类内容中：\n'
'   - 【Symbol】："电源管脚名称"_VIH\n'
'   - 【Name】：直接使用以下3个文本内容，包括"nor"、"min"、"max"，严格对应大小写\n'
'   - 【Val】：直接使用以下3个文本内容，包括"Typ"、"Min"、"Max"，严格对应大小写\n'
'   - 【Typ】：对应典型电压值，直接使用"A"的对应值\n'
'   - 【Min】：对应参数最小值，直接使用"B"的对应值\n'
'   - 【Max】：对应参数最大值，直接使用"C"的对应值\n'
'   对于每个""电源管脚名称"_VIH"类，实际生成3组数据"L1","M1","N1"。\n'
'	"L1"组中，【name】为"nor",【Val】为"Typ";"M1"组中，【name】为"min",【Val】为"Min";"N0"组中，【name】为"max",【Val】为"Max";其余内容按照""电源管脚名称"_VIH"类内容规则填写。\n'
'	""电源管脚名称"_VOL"类内容中：\n'
'   - 【Symbol】："电源管脚名称"_VOL\n'
'   - 【Name】：直接使用以下3个文本内容，包括"nor"、"min"、"max"，严格对应大小写\n'
'   - 【Val】：直接使用以下3个文本内容，包括"Typ"、"Min"、"Max"，严格对应大小写\n'
'   - 【Typ】：对应典型电压值，直接使用"A*0.3"的对应值\n'
'   - 【Min】：对应参数最小值，直接使用"B*0.3"的对应值\n'
'   - 【Max】：对应参数最大值，直接使用"C*0.3"的对应值\n'
'   对于每个""电源管脚名称"_VOL"类，实际生成3组数据"L2","M2","N2"。\n'
'	"L2"组中，【name】为"nor",【Val】为"Typ";"M2"组中，【name】为"min",【Val】为"Min";"N2"组中，【name】为"max",【Val】为"Max";其余内容按照""电源管脚名称"_VOL"类内容规则填写。\n'
'	""电源管脚名称"_VOH"类内容中：\n'
'   - 【Symbol】："电源管脚名称"_VOH\n'
'   - 【Name】：直接使用以下3个文本内容，包括"nor"、"min"、"max"，严格对应大小写\n'
'   - 【Val】：直接使用以下3个文本内容，包括"Typ"、"Min"、"Max"，严格对应大小写\n'
'   - 【Typ】：对应典型电压值，直接使用"A*0.7"的对应值\n'
'   - 【Min】：对应参数最小值，直接使用"B*0.7"的对应值\n'
'   - 【Max】：对应参数最大值，直接使用"C*0.7"的对应值\n'
'   对于每个""电源管脚名称"_VOH"类，实际生成3组数据"L3","M3","N3"。\n'
'	"L3"组中，【name】为"nor",【Val】为"Typ";"M3"组中，【name】为"min",【Val】为"Min";"N3"组中，【name】为"max",【Val】为"Max";其余内容按照""电源管脚名称"_VOH"类内容规则填写。\n'
'7. 输出格式：仅返回一个JSON数组，格式为[{"Symbol":"管脚名称","Name":"nor/min/max","Val":"Typ/Min/Max","Typ":"0/A*0.3/A*0.7/A","Min":"0/B*0.3/B*0.7/B","Max":"0/C*0.3/C*0.7/C"}]。\n'
'8. 绝对禁止输出任何解释、思考过程、Markdown表格，只返回纯JSON！\n'
)

# Pinmap 提取提示词
EXTRACT_PROMPT_PINMAP = (
    '你是一个芯片手册管脚信息提取专家。下面是MinerU从芯片手册中提取的所有内容，包含文本和表格。'
    '你必须严格按照以下步骤执行，只处理表格数据：\n'
    '1. 找到标题包含【引出端排列、引脚定义、引出端序号】的表格。\n'
    '2. 表格为双列管脚布局，每行包括两个管脚信息，遍历表格中的**所有行、所有单元格**的管脚数据，禁止遗漏任何一个管脚。\n'
    '3. 必须解析的内容：\n'
    '   - 【信号名称】：对应pin_name，直接使用表格中的文本，如"AIN"、"AOUT"。若名称中包含"\\overline{信号名称}"类似格式，需写为"信号名称N",例如"\\overline{AIN}"写为"AINN"。若名称中包含"A_{B}"类似格式，需写为"AB",例如"V_{DD}"写为"VDD"\n'
    '   - 【引出端类型】：对应pin_type，必须严格映射：I=in, O=out, IO=inout, VDD/VCC等电源管脚映射为Power, 其他忽略。\n'
    '4. 过滤规则：排除信号名称为"NC"、"GND"的管脚，只保留功能和电源管脚，相同名称的电源管脚需要合并为一个。\n'
    '5. 输出格式：仅返回一个JSON数组，格式为[{"pin_name":"信号名称","pin_type":"in/out"}]。\n'
    '6. 绝对禁止输出任何解释、思考过程、Markdown表格，只返回纯JSON！\n'
    '示例：[{"pin_name":"AIN","pin_type":"in"},{"pin_name":"AOUT","pin_type":"out"}]'
)

# Level 信息提取提示词
EXTRACT_PROMPT_LEVEL = (
'你是一个芯片手册管脚信息提取专家。下面是从芯片手册中提取的两个json文件。\n'
'你必须严格按照以下步骤执行：\n'
'1. 必须解析的内容：\n'
'   - 【Pin/Group】：对应名为pinmap的json文件中"pin_name"字段，如"AIN"、"AOUT"。\n'
'   - 【Parameter】：包含4个子类"Level_A","Level_B","Level_C","Level_D"，解析规则如下：\n'
'		- 提取名为pinmap的json文件中"pin_type"字段，字段为"Power"对应子类"Level_A"，字段为"in"对应子类"Level_B"，字段为"out"对应子类"Level_C"，字段为"inout"对应子类"Level_D"。\n'
'		- 子类"Level_A":直接使用以下3个文本内容，包括"Vps"、"Isc"、"Tdelay"，严格对应大小写\n'
'		- 子类"Level_B":直接使用以下5个文本内容，包括"VDriveLo"、"VDriveHi"、"Vph"、"Iph"、"Tpr"，严格对应大小写\n'
'		- 子类"Level_C":直接使用以下5个文本内容，包括"VCompareLo"、"VCompareHi"、"Vph"、"Iph"、"Tpr"，严格对应大小写\n'
'		- 子类"Level_D":直接使用以下12个文本内容，包括"VDriveLo"、"VDriveHi"、"VCompareLo"、"VCompareHi"、"ISource"、"ISink"、"VThreshold"、"VCH"、"VCL"、"Vph"、"Iph"、"Tpr"，严格对应大小写\n'
'	- 【Value】：解析规则如下：\n'
'		- 若【Parameter】为"Vps"，则输入"=_"【Pin/Group】""。\n'
'		- 若【Parameter】为"Isc"，则输入"=1"。\n'
'		- 若【Parameter】为"Tdelay"，则输入"=0.001"。\n'
'		- 若【Parameter】为"VDriveLo"，则输入"=_"【Pin/Group】_VIL""。\n'
'		- 若【Parameter】为"VDriveHi"，则输入"=_"【Pin/Group】_VIH""。\n'
'		- 若【Parameter】为"VCompareLo"，则输入"=_"【Pin/Group】_VOL""。\n'
'		- 若【Parameter】为"VCompareHi"，则输入"=_"【Pin/Group】_VOH""。\n'
'		- 若【Parameter】为"ISource"，则输入"=0"。\n'
'		- 若【Parameter】为"ISink"，则输入"=0"。\n'
'		- 若【Parameter】为"VThreshold"，则输入"=("_【Pin/Group】_VOL"+"_【Pin/Group】_VOH")/2"。\n'
'		- 若【Parameter】为"VCH"，则输入"=_Vch_default"。\n'
'		- 若【Parameter】为"VCL"，则输入"=_Vcl_default"。\n'
'		- 若【Parameter】为"Vph"，则输入"=_Vph_default"。\n'
'		- 若【Parameter】为"Iph"，则输入"=_Iph_default"。\n'
'		- 若【Parameter】为"Tpr"，则输入"=_Tpr_default"。\n'
'2. - 子类"Level_A"生成3组数据，分别对应【Parameter】中的"Vps"、"Isc"、"Tdelay"3个文本内容。\n'
'	- 子类"Level_B"生成5组数据，分别对应【Parameter】中的"VDriveLo"、"VDriveHi"、"Vph"、"Iph"、"Tpr"5个文本内容。\n'
'	- 子类"Level_C"生成5组数据，分别对应【Parameter】中的"VCompareLo"、"VCompareHi"、"Vph"、"Iph"、"Tpr"5个文本内容。\n'
'	- 子类"Level_D"生成12组数据，分别对应【Parameter】中的"VDriveLo"、"VDriveHi"、"VCompareLo"、"VCompareHi"、"ISource"、"ISink"、"VThreshold"、"VCH"、"VCL"、"Vph"、"Iph"、"Tpr"12个文本内容。\n'
'3. 输出格式：仅返回一个JSON数组，格式为[{"Pin/Group":"信号名称","Parameter":"参数名","Value":"表达式"}]。\n'
'4. 绝对禁止输出任何解释、思考过程、Markdown表格，只返回纯JSON！\n'
)

# Test Instance 提取提示词
EXTRACT_PROMPT_INSTANCE = (
	'你是芯片测试实例提取专家，从芯片手册提取电气特性测试项，生成Test Instance数据。\n'
    '你必须严格按照以下步骤执行。\n'
    '1. 找到标题包含【参数、条件、符号、极限值、单位】的电特性表格。\n'
    '2. 提取的测试内容必须包含：电源相关测试、输入输出电平测试、漏电流测试、时序测试、功能测试等所有芯片电气特性测试项。\n'
    '3. 必须解析的内容，严格对应字段定义：\n'
    '   - 【Test Name】：测试项名称，直接使用手册中的标准命名，如"VIK+"、"VIK-","VIL"、"VIH"、"VOL"、"VOH"、"IIH"、"IIL"、"IOZ"、"ICC"等，名称中的“_”符号需删除\n'
    '   - 【Type】：固定为 "IG-XL Template"\n'
    '   - 【Name】：测试模板名称，严格按规则匹配：\n'
    '     * 直流参数测试（VOL/VOH/VIH/VIL/IIH/IIL/IOZ/ICC）→ "PinPmu_T"\n'
    '     * 功能/交流/时序测试（FUNC/AC）→ "Functional_T"\n'
    '     * 电源相关测试（Power/VDD/VCC/ICCA/ICCB）→ "PowerSupply_T"\n'
    '   - 【Called As】：固定为 "Excel Macro"\n'
    '   - 【DC_Category】：测试分类，分为"DC"（直流测试）、"FUN"（功能测试）、"ICC"（电源电流测试）、"VIHL"（输入输出电平测试），严格对应\n'
    '   - 【DC_Selector】：测试条件选择，分为"nor"（典型值）、"min"（最小值）、"max"（最大值），严格对应\n'
    '   - 【AC_Category】：测试分类，分为"AC"（交流测试）、"FUN"（功能测试）、"ICC"（电源电流测试）、"VIHL"（输入输出电平测试），严格对应\n'
    '   - 【AC_Selector】：测试条件选择，分为"nor"（典型值）、"min"（最小值）、"max"（最大值），严格对应\n'
	'   - 【Time Sets】：固定为"Timesets1"\n'
    '   - 【Edge Sets】：不要填写内容\n'
	'   - 【Pin Levels】：固定为"Level"\n'
	'	- 【Arg0】：解析规则如下：\n'
    '	- 若【Name】为"Functional_T"，则输入"XXX.PAT"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"XXX.PAT"。\n'
    '	- 【Arg7】：解析规则如下：\n'
    '	- 若【Test Name】为"VOL"或"VOH"，则输入"XXX.PAT"。\n'
	'	- 若【Name】为"Functional_T"，则输入"1"。\n'
	'	- 【Arg8】：解析规则如下：\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"XXXX"。\n'
	'	- 【Arg9】：解析规则如下：\n'
	'	- 若【Test Name】为"VOL"或"VOH"，则输入"VOHL_label"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"30"。\n'
    '	- 【Arg10】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"XXXX_pin"。\n'
	'	- 【Arg11】：解析规则如下：\n'
    '	- 若【Test Name】包含"IOZ"，则输入"XXXX_DriveHipin"。\n'
	'	- 【Arg12】：解析规则如下：\n'
    '	- 若【Test Name】包含"IOZ"，则输入"XXXX_DriveHiZpin"。\n'
	'	- 【Arg13】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"XXXX_floatpin"。\n'
	'	- 【Arg14】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"5"。\n'
    '	- 【Arg15】：解析规则如下：\n'
    '	- 若【Test Name】为"VIK+"或"VIK-"，则输入“ALL_IO”\n'
    '   - 若【Test Name】包含"IIH"或"IIL"，则输入“ALL_INPIUT”\n'
    '   - 若【Test Name】包含"VOL"或"VOH"，则输入“ALL_OUTPUT”\n'
	'	- 【Arg16】：解析规则如下：\n'
    '	- 若【Test Name】为"VIK+"或"VIK-"或"VOL"或"VOH"，则输入"1"。\n'
    '	- 若【Test Name】为“IIH”或“IIL”，则输入"0"。\n'
    '	- 【Arg17】：解析规则如下：\n'
	'	- 若【Name】为"PinPmu_T"，则输入"2"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"PowerSupply_delaytime"。\n'
    '	- 【Arg18】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"PPMU_delaytime"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"PowerSupply"。\n'
    '	- 【Arg19】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"3"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"PowerSupply_Hilimit"。\n'
    '	- 【Arg20】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"PPMU_Hilimit"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"PowerSupply_Lolimit"。\n'
    '	- 【Arg21】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"PPMU_Lolimit"。\n'
	'	- 若【Name】为"Functional_T"，则输入"Func_XXXX"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"PowerSupply_PowerForce"。\n'
    '	- 【Arg22】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"PPMU_FORCE"。\n'
	'	- 若【Name】为"Functional_T"，则输入"30"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
	'	- 【Arg23】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"PowerPin"。\n'
    '	- 【Arg24】：解析规则如下：\n'
	'	- 若【Name】为"PinPmu_T"，则输入"0"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
    '	- 【Arg25】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"0"。\n'
	'	- 若【Name】为"Functional_T"，则输入"1"。\n'
    '	- 【Arg26】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"30"。\n'
	'	- 若【Name】为"Functional_T"，则输入"0"。\n'
	'	- 【Arg27】：解析规则如下：\n'
	'	- 若【Name】为"Functional_T"，则输入"0"。\n'
    '	- 【Arg34】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"1"。\n'
	'	- 【Arg35】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
    '	- 【Arg36】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"1"。\n'
	'	- 【Arg37】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"1"。\n'
	'	- 【Arg38】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
    '	- 【Arg39】：解析规则如下：\n'
    '	- 若【Name】为"PinPmu_T"，则输入"0"。\n'
	'	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
	'	- 【Arg42】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"0"。\n'
	'	- 【Arg43】：解析规则如下：\n'
    '	- 若【Name】为"PowerSupply_T"，则输入"1"。\n'
    '4. 每个测试项必须输出3条数据，分别对应nor、min、max三个Selector值。\n'
    '5. 输出格式：仅返回一个JSON数组，格式为[{"Test Name":"测试项名称","Type":"IG-XL Template","Name":"测试模板名称","Called As":"Excel Macro","DC_Category":"测试分类","DC_Selector":"nor/min/max","AC_Category":"测试分类","AC_Selector":"nor/min/max","Time Sets":"Timesets1","Pin Levels":"Level"}]。\n'
    '6. 绝对禁止输出任何解释、思考过程、Markdown表格，只返回纯JSON！\n'
    '输出格式示例：\n'
    '[\n'
    '  {"Test Name":"VIK","Type":"IG-XL Template","Name":"PinPmu_T","Called As":"Excel Macro","DC_Category":"DC","DC_Selector":"nor","Pin Levels":"Level","Arg10":"XXXX","Arg15":"ALL_IO","Arg16":"1","Arg17":"2","Arg18":"0.001","Arg19":"3","Arg20":"LO","Arg21":"HI","Arg22":"FORCE","Arg24":"0","Arg25":"0","Arg26":"30","Arg34":"1","Arg36":"1","Arg38":"0"},\n'
    '  {"Test Name":"IIH","Type":"IG-XL Template","Name":"PinPmu_T","Called As":"Excel Macro","DC_Category":"DC","DC_Selector":"min","Pin Levels":"Level","Arg10":"XXXX","Arg15":"ALL_INPUT","Arg16":"0","Arg17":"2","Arg18":"0.001","Arg19":"3","Arg20":"LO","Arg21":"HI","Arg22":"FORCE","Arg24":"0","Arg25":"0","Arg26":"30","Arg34":"1","Arg36":"1","Arg38":"0"},\n'
    '  {"Test Name":"VOL","Type":"IG-XL Template","Name":"PinPmu_T","Called As":"Excel Macro","DC_Category":"DC","DC_Selector":"max","AC_Category":"AC","AC_Selector":"nor","Time Sets":"Timesets1","Pin Levels":"Level","Arg7":"XXX.PAT","Arg10":"XXXX","Arg15":"ALL_OUTPUT","Arg16":"1","Arg17":"2","Arg18":"0.001","Arg19":"3","Arg20":"LO","Arg21":"HI","Arg22":"FORCE","Arg24":"0","Arg25":"0","Arg26":"30","Arg34":"1","Arg36":"1","Arg38":"0"}\n'
	'  {"Test Name":"FUNC","Type":"IG-XL Template","Name":"Functional_T","Called As":"Excel Macro","DC_Category":"DC","DC_Selector":"max","AC_Category":"AC","AC_Selector":"nor","Time Sets":"Timesets1","Pin Levels":"Level","Arg0":"XXX.PAT","Arg7":"1","Arg21":"Func_XXXX","Arg22":"30","Arg25":"1","Arg26":"0","Arg27":"0"}\n'
	'  {"Test Name":"ICCA","Type":"IG-XL Template","Name":"PowerSupply_T","Called As":"Excel Macro","DC_Category":"DC","DC_Selector":"max","AC_Category":"AC","AC_Selector":"nor","Time Sets":"Timesets1","Pin Levels":"Level","Arg0":"XXX.PAT","Arg8":"XXXX","Arg9":"30","Arg17":"PowerSupply_delaytime","Arg18":"PowerSupply","Arg19":"PowerSupply_Hilimit","Arg20":"PowerSupply_Lolimit","Arg21":"PowerSupply_PowerForce","Arg22":"0","Arg23":"PowerPin","Arg24":"0","Arg35":"0","Arg37":"1","Arg38":"0","Arg39":"0","Arg42":"0","Arg43":"1"}\n'
    ']\n'
)

# ==============================================================================
# ======================== 【核心工具函数：统一管理】 ========================
# ==============================================================================
def parse_pdf_file(file_path: str):
    start_time = time.time()
    logger.info(f"[监测] Datasheet 解析开始 → {file_path}")
    
    client = MinerU(MINERU_TOKEN)
    file_params = {file_path: FileParam(ocr=True)}
    for result in client.extract_batch([file_path], table=True, file_params=file_params):
        yield {"filename": result.filename, "content": result.content_list}
    client.close()
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] Datasheet 解析完成 → 耗时：{cost_time}s")

def extract_dc_info(datasheet: dict, llm: OpenAI) -> dict:
    start_time = time.time()
    logger.info(f"[监测] DC Specs 提取开始")
    
    content_str = json.dumps(datasheet["content"], ensure_ascii=False)
    resp = llm.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": EXTRACT_PROMPT_DC + content_str}],
        temperature=0,
        stream=False
    )
    raw = resp.choices[0].message.content.strip()
    try:
        pin_list = json.loads(raw)
        if not isinstance(pin_list, list):
            pin_list = []
    except Exception as e:
        logger.error(f"❌ DC Specs JSON解析失败：{str(e)}")
        pin_list = []
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] DC Specs 提取完成 → 耗时：{cost_time}s，共{len(pin_list)}条数据")
    return {"filename": datasheet["filename"], "pins": pin_list}

def extract_pinmap_info(datasheet: dict, llm: OpenAI) -> dict:
    start_time = time.time()
    logger.info(f"[监测] Pinmap 提取开始")
    
    content_str = json.dumps(datasheet["content"], ensure_ascii=False)
    resp = llm.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": EXTRACT_PROMPT_PINMAP + content_str}],
        temperature=0,
        stream=False
    )
    raw = resp.choices[0].message.content.strip()
    try:
        pin_list = json.loads(raw)
        if not isinstance(pin_list, list):
            pin_list = []
    except Exception as e:
        logger.error(f"❌ Pinmap JSON解析失败：{str(e)}")
        pin_list = []
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] Pinmap 提取完成 → 耗时：{cost_time}s，共{len(pin_list)}条数据")
    return {"filename": datasheet["filename"], "pins": pin_list}

def process_single_pinmap_to_level(pinmap_data: dict, llm: OpenAI) -> list:
    start_time = time.time()
    logger.info(f"[监测] Level 信息生成开始")
    
    content_str = json.dumps(pinmap_data["pins"], ensure_ascii=False, indent=2)
    resp = llm.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": EXTRACT_PROMPT_LEVEL + content_str}],
        temperature=0,
        stream=False
    )
    raw = resp.choices[0].message.content.strip()
    try:
        level_list = json.loads(raw)
        if not isinstance(level_list, list):
            level_list = []
    except Exception as e:
        logger.error(f"❌ Level JSON解析失败：{str(e)}")
        level_list = []
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] Level 信息生成完成 → 耗时：{cost_time}s，共{len(level_list)}条数据")
    return level_list

def extract_instance_info(datasheet: dict, llm: OpenAI) -> dict:
    start_time = time.time()
    logger.info(f"[监测] Test Instance 提取开始")
    
    content_str = json.dumps(datasheet["content"], ensure_ascii=False)
    resp = llm.chat.completions.create(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": EXTRACT_PROMPT_INSTANCE + content_str}],
        temperature=0,
        stream=False
    )
    raw = resp.choices[0].message.content.strip()
    try:
        instance_list = json.loads(raw)
        if not isinstance(instance_list, list):
            instance_list = []
    except Exception as e:
        logger.error(f"❌ Test Instance JSON解析失败：{str(e)}")
        instance_list = []
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] Test Instance 提取完成 → 耗时：{cost_time}s，共{len(instance_list)}条数据")
    return {"filename": datasheet["filename"], "instances": instance_list}

# def save_json_file(data: dict, base_folder: str, sub_folder: str, filename: str):
#     full_dir = Path(base_folder) / sub_folder
#     full_dir.mkdir(parents=True, exist_ok=True)
#     json_path = full_dir / f"{filename}.json"
#     with open(json_path, "w", encoding="utf-8") as f:
#         json.dump(data, f, ensure_ascii=False, indent=2)
#     return str(json_path)

def save_json_file(data: dict, base_folder: str, sub_folder: str, filename: str):
    full_dir = Path(base_folder) / sub_folder
    full_dir.mkdir(parents=True, exist_ok=True)
    current_time = datetime.now().strftime("%Y%m%d%H%M%S")
    json_path = full_dir / f"{filename}_{current_time}.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return str(json_path)



# ==============================================================================
# ======================== 【Excel生成函数：4合1汇总Sheet】 ========================
# ==============================================================================
def generate_chip_summary_excel(
    pdf_name: str,
    dc_data: dict,
    pinmap_data: dict,
    level_data: list,
    instance_data: dict
) -> str:
    start_time = time.time()
    logger.info(f"[监测] 汇总 Excel 生成开始")
    
    current_time = datetime.now().strftime("%Y%m%d%H%M%S")
    excel_filename = f"{pdf_name}_{current_time}.xlsx"
    
    wb = Workbook()
    wb.remove(wb.active)

    # Sheet1：DC Specs
    ws_dc = wb.create_sheet("DC Specs")
    ws_dc.append(["DFF 1.0", "DC Specs"] + [""] * 18)
    ws_dc.append(["", "", "Selector", "", "DC"] + [""] * 16)
    ws_dc.append(["", "Symbol", "Name", "Val", "Typ", "Min", "Max"] + [""] * 12 + ["Comment"])
    for pin in dc_data["pins"]:
        ws_dc.append([
            "", pin.get("Symbol", ""), pin.get("Name", ""), pin.get("Val", ""),
            pin.get("Typ", 0), pin.get("Min", 0), pin.get("Max", 0),
            *[""] * 12, ""
        ])
    for col in ws_dc.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=0)
        ws_dc.column_dimensions[col[0].column_letter].width = min(max_len + 2, 20)
    for cell in ws_dc[3]:
        cell.font = Font(bold=True)

    # Sheet2：Pinmap
    ws_pinmap = wb.create_sheet("Pinmap")
    ws_pinmap["A1"] = "DFF 1.0"
    ws_pinmap["B1"] = "Pin Map"
    ws_pinmap["A1"].font = Font(bold=True)
    ws_pinmap["B1"].font = Font(bold=True)
    header_row = 4
    ws_pinmap.cell(row=header_row, column=2, value="Group Name")
    ws_pinmap.cell(row=header_row, column=3, value="Pin Name")
    ws_pinmap.cell(row=header_row, column=4, value="Type")
    ws_pinmap.cell(row=header_row, column=5, value="Comment")
    for col in range(2, 6):
        ws_pinmap.cell(row=header_row, column=col).font = Font(bold=True)
    type_mapping = {"in": "Input", "out": "Output", "inout": "I/O", "Power": "Power"}
    data_start_row = 5
    for idx, pin in enumerate(pinmap_data["pins"]):
        current_row = data_start_row + idx
        ws_pinmap.cell(row=current_row, column=2, value="")
        ws_pinmap.cell(row=current_row, column=3, value=pin.get("pin_name", ""))
        original_type = pin.get("pin_type", "")
        mapped_type = type_mapping.get(original_type, original_type)
        ws_pinmap.cell(row=current_row, column=4, value=mapped_type)
        ws_pinmap.cell(row=current_row, column=5, value="")
    ws_pinmap.column_dimensions["B"].width = 12
    ws_pinmap.column_dimensions["C"].width = 15
    ws_pinmap.column_dimensions["D"].width = 10
    ws_pinmap.column_dimensions["E"].width = 20

    # Sheet3：Level
    if level_data:
        ws_level = wb.create_sheet("Level")
        ws_level["A1"] = "DFF 1.1"
        ws_level["B1"] = "Pin Levels"
        ws_level["A1"].font = Font(bold=True)
        ws_level["B1"].font = Font(bold=True)
        header_row = 2
        ws_level.cell(row=header_row, column=2, value="Pin/Group")
        ws_level.cell(row=header_row, column=3, value="Seq.")
        ws_level.cell(row=header_row, column=4, value="Parameter")
        ws_level.cell(row=header_row, column=5, value="Value")
        ws_level.cell(row=header_row, column=6, value="Comment")
        for col in range(2, 7):
            ws_level.cell(row=header_row, column=col).font = Font(bold=True)
        data_start_row = 3
        for idx, item in enumerate(level_data):
            current_row = data_start_row + idx
            ws_level.cell(row=current_row, column=2, value=item.get("Pin/Group", ""))
            ws_level.cell(row=current_row, column=4, value=item.get("Parameter", ""))
            #ws_level.cell(row=current_row, column=5, value=item.get("Value", ""))
            cell = ws_level.cell(row=current_row, column=5, value=item.get("Value", ""))
            cell.data_type = 's'
        ws_level.column_dimensions["B"].width = 15
        ws_level.column_dimensions["C"].width = 8
        ws_level.column_dimensions["D"].width = 15
        ws_level.column_dimensions["E"].width = 25
        ws_level.column_dimensions["F"].width = 20

    # Sheet4：Test Instances
    if instance_data["instances"]:
        ws_instance = wb.create_sheet("Test Instances")
        ws_instance["A1"] = "DFF 1.3"
        ws_instance["B1"] = "Test Instances"
        ws_instance["A1"].font = Font(bold=True)
        ws_instance["B1"].font = Font(bold=True)
        ws_instance["F2"] = "DC Specs"
        ws_instance["H2"] = "AC Specs"
        ws_instance["J2"] = "Sheet Parameters"
        ws_instance["F2"].font = Font(bold=True)
        ws_instance["H2"].font = Font(bold=True)
        ws_instance["J2"].font = Font(bold=True)
        headers = [
            "", "Test Name", "Type", "Name", "Called As", "DC_Category", "DC_Selector",
            "AC_Category", "AC_Selector", "Time Sets", "Edge Sets", "Pin Levels", "Overlay",
            "Arg0", "Arg1", "Arg2", "Arg3", "Arg4", "Arg5", "Arg6", "Arg7", "Arg8", "Arg9",
            "Arg10", "Arg11", "Arg12", "Arg13", "Arg14", "Arg15", "Arg16", "Arg17", "Arg18", "Arg19",
            "Arg20", "Arg21", "Arg22", "Arg23", "Arg24", "Arg25", "Arg26", "Arg27", "Arg28", "Arg29",
            "Arg30", "Arg31", "Arg32", "Arg33", "Arg34", "Arg35", "Arg36", "Arg37", "Arg38", "Arg39",
            "Arg40", "Arg41", "Arg42", "Arg43", "Arg44", "Arg45", "Arg46", "Arg47", "Arg48", "Arg49",
            "Arg50", "Arg51", "Arg52", "Arg53", "Arg54", "Arg55", "Arg56", "Arg57", "Arg58", "Arg59",
            "Arg60", "Arg61", "Arg62", "Arg63", "Arg64", "Arg65", "Arg66", "Arg67", "Arg68", "Arg69",
            "Arg70", "Arg71", "Arg72", "Arg73", "Arg74", "Arg75", "Arg76", "Arg77", "Arg78", "Arg79",
            "Comment"
        ]
        for col_idx, val in enumerate(headers, start=1):
            cell = ws_instance.cell(row=3, column=col_idx, value=val)
            cell.font = Font(bold=True)
        field_col_map = {
            "Test Name": 2, "Type": 3, "Name": 4, "Called As": 5,
            "DC_Category": 6, "DC_Selector": 7, "AC_Category": 8, "AC_Selector": 9,
            "Time Sets": 10, "Edge Sets": 11, "Pin Levels": 12, "Comment": len(headers)
        }
        for arg_idx in range(80):
            field_col_map[f"Arg{arg_idx}"] = 14 + arg_idx
        start_row = 4
        instances = instance_data["instances"]
        for row_idx, item in enumerate(instances, start=start_row):
            for field_name, col_idx in field_col_map.items():
                cell_value = item.get(field_name, "")
                ws_instance.cell(row=row_idx, column=col_idx, value=cell_value)
        ws_instance.column_dimensions['B'].width = 20
        ws_instance.column_dimensions['C'].width = 16
        ws_instance.column_dimensions['D'].width = 14
        ws_instance.column_dimensions['E'].width = 16
        ws_instance.column_dimensions['F'].width = 12
        ws_instance.column_dimensions['G'].width = 12
        for col_letter in ['N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z',
                           'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW', 'AX', 'AY', 'AZ',
                           'BA', 'BB', 'BC', 'BD', 'BE', 'BF', 'BG', 'BH', 'BI', 'BJ', 'BK', 'BL', 'BM', 'BN', 'BO', 'BP', 'BQ', 'BR', 'BS', 'BT', 'BU', 'BV', 'BW', 'BX', 'BY', 'BZ',
                           'CA', 'CB', 'CC', 'CD', 'CE', 'CF', 'CG', 'CH', 'CI', 'CJ', 'CK', 'CL', 'CM', 'CN', 'CO', 'CP', 'CQ', 'CR', 'CS', 'CT', 'CU', 'CV', 'CW', 'CX', 'CY', 'CZ']:
            ws_instance.column_dimensions[col_letter].width = 10
        ws_instance.column_dimensions['DA'].width = 30
        ws_instance.freeze_panes = 'A4'

    wb.save(excel_filename)
    
    cost_time = round(time.time() - start_time, 2)
    logger.info(f"[监测] 汇总 Excel 生成完成 → 耗时：{cost_time}s，文件：{excel_filename}")
    return excel_filename

# ==============================================================================
# ======================== 【主流水线：全自动顺序执行】 ========================
# ==============================================================================
def main():
    total_start_time = time.time()
    logger.info("="*70)
    logger.info("🚀 芯片手册全自动提取整合版 启动")
    logger.info(f"🤖 当前使用URL：{LLM_BASE_URL}")
    logger.info(f"🤖 当前使用模型：{LLM_MODEL}")
    logger.info("="*70)

    # 获取当前脚本所在目录
    base_dir = os.path.dirname(os.path.abspath(__file__))

    # 基于当前路径拼接目标文件夹
    pdf_dir = os.path.join(base_dir, "datasheet")
    json_base_dir = os.path.join(base_dir, "json_file")
    excel_output_dir = os.path.join(base_dir, "output")
    
    #pdf_dir = r"C:\Users\wang\Desktop\MinerUtest_V1\datasheet"
    #json_base_dir = r"C:\Users\wang\Desktop\MinerUtest_V1\json_file"
    #excel_output_dir = r"C:\Users\wang\Desktop\MinerUtest_V1\output"

    llm = OpenAI(api_key=LLM_API_KEY, base_url=LLM_BASE_URL)
    Path(excel_output_dir).mkdir(parents=True, exist_ok=True)
    Path(json_base_dir).mkdir(parents=True, exist_ok=True)

    supported_exts = ["*.pdf", "*.jpg", "*.jpeg", "*.png", "*.bmp"]
    files = []
    for ext in supported_exts:
        files.extend(list(Path(pdf_dir).glob(ext)))

    if not files:
        logger.info("❌ 未找到任何支持的文件，请检查PDF目录路径是否正确")
        return

    logger.info(f"✅ 找到 {len(files)} 个待处理文件：")
    for idx, f in enumerate(files, 1):
        logger.info(f"  {idx}. {f.name}")

    success_count = 0
    total_dc_data = 0
    total_pinmap_data = 0
    total_level_data = 0
    total_instance_data = 0

    for file in files:
        file_start_time = time.time()
        file_path = str(file)
        pdf_name = Path(file_path).stem
        logger.info(f"\n==================================================")
        logger.info(f"📄 开始处理文件：{file.name}")

        try:
            for datasheet in parse_pdf_file(file_path):
                dc_data = extract_dc_info(datasheet, llm)
                total_dc_data += len(dc_data["pins"])

                pinmap_data = extract_pinmap_info(datasheet, llm)
                total_pinmap_data += len(pinmap_data["pins"])

                level_data = []
                if pinmap_data["pins"]:
                    level_data = process_single_pinmap_to_level(pinmap_data, llm)
                    total_level_data += len(level_data)

                instance_data = extract_instance_info(datasheet, llm)
                total_instance_data += len(instance_data["instances"])

                logger.info(f"\n💾 正在保存 JSON 备份...")
                save_json_file(dc_data, json_base_dir, pdf_name, f"{pdf_name}_DC_Specs")
                save_json_file(pinmap_data, json_base_dir, pdf_name, f"{pdf_name}_Pinmap")
                if level_data:
                    save_json_file(level_data, json_base_dir, pdf_name, f"{pdf_name}_level")
                if instance_data["instances"]:
                    save_json_file(instance_data, json_base_dir, pdf_name, f"{pdf_name}_Test_Instance")
                logger.info(f"✅ JSON 备份保存完成")

                logger.info(f"\n📊 正在生成汇总 Excel...")
                excel_file = generate_chip_summary_excel(
                    pdf_name, dc_data, pinmap_data, level_data, instance_data
                )
                excel_path = Path(excel_output_dir) / Path(excel_file).name
                Path(excel_file).rename(excel_path)
                logger.info(f"✅ 汇总 Excel 已生成：{excel_path}")
                success_count += 1

        except Exception as e:
            logger.error(f"\n❌ 处理文件 {file.name} 时出错：{str(e)}")
            continue

        file_cost = round(time.time() - file_start_time, 2)
        logger.info(f"\n✅ 文件处理完成 → 总耗时：{file_cost}s")

    total_cost_time = round(time.time() - total_start_time, 2)
    logger.info("\n" + "="*70)
    logger.info(f"  ✅ 全部任务执行完毕！")
    logger.info(f"  ⏱  程序总耗时：{total_cost_time}s")
    logger.info(f"  📁 成功处理文件数：{success_count}/{len(files)}")
    logger.info(f"  📊 累计提取 DC Specs 数据：{total_dc_data} 条")
    logger.info(f"  📊 累计提取 Pinmap 数据：{total_pinmap_data} 条")
    logger.info(f"  📊 累计生成 Level 数据：{total_level_data} 条")
    logger.info(f"  📊 累计提取 Test Instance 数据：{total_instance_data} 条")
    logger.info(f"  📂 Excel 文件保存目录：{excel_output_dir}")
    logger.info(f"  📂 JSON 备份保存目录：{json_base_dir}")
    logger.info("="*70 + "\n")

if __name__ == "__main__":
    main()