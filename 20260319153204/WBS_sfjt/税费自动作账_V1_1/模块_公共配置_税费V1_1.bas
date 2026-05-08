'Attribute VB_Name = "模块_公共配置_税费V1_1"
Option Explicit

'=======================
' 税费自动作账 V1.1 - 公共配置
' 说明：本套代码独立存放，不依赖既有模块
'=======================

Public Const SFJT_PERSONAL_WB As String = "PERSONAL.XLSB"

'==== 源文件路径 ====
Public Const SFJT_PATH_TAX_CURR As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司税费计算表当月.xlsx"
Public Const SFJT_PATH_TAX_PREV As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司税费计算表上月.xlsx"
Public Const SFJT_PATH_SOCIAL As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司社保医疗缴费统计表.xlsx"
Public Const SFJT_PATH_SAFETY As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司每月安全生产经费计算表.xlsx"
Public Const SFJT_PATH_TEMPLATE As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\基础材料\数据模板_凭证引入引出模板.xlsx"
Public Const SFJT_PATH_TAX_HEADER As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司税费表头.xlsx"
Public Const SFJT_PATH_HOUSING As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司税费公积金.xlsx"
Public Const SFJT_PATH_PREV_VOUCHER As String = "D:\3.代理业务\1.贺州市望宝山石材有限公司\17.凭证自动化数据\税费数据\贺州市望宝山石材有限公司上月税费计提凭证.xlsx"

'==== 当前工作簿工作表名 ====
Public Const SFJT_SHT_TEMPLATE As String = "标准凭证模板"
Public Const SFJT_SHT_TAX_HEADER As String = "税费表头"
Public Const SFJT_SHT_SOCIAL As String = "社保"
Public Const SFJT_SHT_SAFETY As String = "安全生产经费"
Public Const SFJT_SHT_HOUSING As String = "公积金"

'==== 源工作表名 ====
Public Const SFJT_SRC_SHT_TEMPLATE As String = "sheet1（名称勿改）"
Public Const SFJT_SRC_SHT_TAX As String = "税费计算表"
Public Const SFJT_SRC_SHT_SOCIAL As String = "社保数据"
Public Const SFJT_SRC_SHT_SAFETY As String = "安全生产经费"
Public Const SFJT_SRC_SHT_TAX_HEADER As String = "sheet1"

'==== 统一行号定义 ====
Public Const SFJT_TEMPLATE_HEADER_ROW As Long = 3
Public Const SFJT_TEMPLATE_FIRST_DATA_ROW As Long = 4
Public Const SFJT_TAX_SOURCE_HEADER_ROW As Long = 3
Public Const SFJT_TAX_SOURCE_FIRST_DATA_ROW As Long = 4
Public Const SFJT_TAX_HEADER_FIRST_DATA_COL As Long = 2
Public Const SFJT_TAX_HEADER_FIRST_NAME_ROW As Long = 7
Public Const SFJT_SOCIAL_FIRST_DATA_ROW As Long = 5
Public Const SFJT_SAFETY_FIRST_DATA_ROW As Long = 6
Public Const SFJT_HOUSING_FIRST_DATA_ROW As Long = 1

Public Const SFJT_CURR_TAX_NAMES As String = "当月出卡收入|当月出卡销项税|销项税额|进项税额|城市维护建设税|教育费附加|地方教育费附加|资源税|水土保持补偿费|印花税|企业所得税|每月价款|洗车费|个人所得税|车辆购置税|耕地占用税"
Public Const SFJT_PREV_TAX_NAMES As String = "增值税|城市维护建设税|教育费附加|地方教育费附加|资源税|水土保持补偿费|印花税|企业所得税|个人所得税|车辆购置税|耕地占用税"

Public Const SFJT_DELETE_SUBJECTS As String = "6403|22210101|22210102|660223|680101"
