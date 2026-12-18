# -*- coding: utf-8 -*-
"""LLM record construction, hard validation, independent review and repair for templates.

The LLM only produces JSON records. Template rendering stays deterministic (docx/xlsx ops).
Accepted records are frozen in ``<template>/records.json`` so repeated builds are byte-identical
and do not call the model again; use ``generate.py --refresh-llm`` to regenerate.
"""
from __future__ import annotations

import copy
import hashlib
import json
import os
import re
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
os.environ.setdefault("ATF_PROMPT_LOG", "0")
import llm_client as atf_llm  # noqa: E402
import constraint_engine
import domain_adapter

PROMPT_VERSION = "atf.template-data/v3"
RECORDS_SCHEMA = "atf.template-records/v1"
MIN_DATE = date(2026, 11, 1)
MAX_DATE = date(2026, 12, 17)
DEFAULT_DOMAIN = "通用业务"
DEFAULT_REVIEW_FOCUS = "领域常识、跨字段/跨记录一致性、场景之间是否矛盾"
VISION_MIN, VISION_MAX = 4.4, 5.3

FIELD_HINTS = {
    "seq": "整数序号，从 1 开始按记录顺序递增",
    "name": "中文虚构姓名（2-4 个汉字），同一模板内不重复",
    "gender": "只能是 男 或 女",
    "age": "整数周岁年龄（具体范围见模板规则）",
    "birth_date": "出生日期，格式 YYYY-MM-DD",
    "id_number": "18 位中国居民身份证号；必须校验位合法、第 17 位奇偶与性别一致、第 7-14 位生日与 birth_date 一致，且为虚构号码",
    "phone": "11 位虚构手机号，1[3-9] 开头，同一模板内不重复",
    "marital": "婚否，只能是 未婚 或 已婚",
    "ethnicity": "民族，如 汉族",
    "native_place": "籍贯，省份+城市，如 江苏南京",
    "birth_place": "出生地，省份或省市，如 四川成都",
    "employer": "中文虚构公司/单位名称",
    "address": "中文完整住址（市/区/路/号）",
    "exam_date": "体检日期，格式 YYYY-MM-DD，取值 2026-11-01 至 2026-12-17",
    "hospital": "中文虚构医院或体检机构名称",
    "doctor": "中文虚构医生姓名",
    "height": "身高数值（整数，单位 cm）",
    "weight": "体重数值（整数，单位 kg）",
    "chest": "胸围数值（整数，单位 cm）",
    "vision_left": "左眼裸眼视力，一位小数字符串，取值 4.4~5.3（如 5.0、4.9）",
    "vision_right": "右眼裸眼视力，一位小数字符串，取值 4.4~5.3",
    "corrected_left": "左眼矫正视力，一位小数字符串；必须 >= vision_left",
    "corrected_right": "右眼矫正视力，一位小数字符串；必须 >= vision_right",
    "degree_left": "左眼矫正度数，非负整数；矫正视力==裸眼视力时必须为 0，否则必须 >0（如 100、300）",
    "degree_right": "右眼矫正度数，非负整数；规则同 degree_left",
    "color_vision": "辨色力，通常为 正常（也允许 色弱/色盲，需与结论一致）",
    "eye_disease": "眼病，健康记录填 无",
    "hearing_left": "左耳听力结果（具体格式见模板规则）",
    "hearing_right": "右耳听力结果（具体格式见模板规则）",
    "ear_disease": "耳疾，健康记录填 无",
    "smell": "嗅觉，正常 或 异常",
    "nose": "鼻及鼻窦检查结果，中文（正常如 正常）",
    "nose_disease": "鼻疾，中文（正常如 无）",
    "face": "面部检查结果，中文（正常如 正常）",
    "throat": "咽喉检查结果，中文（正常如 正常）",
    "mouth": "口腔唇腭检查结果，中文（正常如 正常）",
    "teeth": "牙齿检查结果，中文（正常如 无龋齿、脱落）",
    "stutter": "是否口吃，只能是 否 或 是",
    "hoarse": "发音是否嘶哑，只能是 否 或 是",
    "lymph": "淋巴结检查结果，中文（正常如 未触及肿大）",
    "spine": "脊柱检查结果，中文（正常如 正常）",
    "limbs": "四肢检查结果，中文（正常如 正常）",
    "joints": "关节检查结果，中文（正常如 正常）",
    "skin": "皮肤检查结果，中文（正常如 正常）",
    "neck": "颈部检查结果，中文（正常如 正常）",
    "anus": "肛门检查结果，中文（正常如 正常）",
    "urogenital": "泌尿生殖器检查结果，中文（正常如 正常）",
    "thyroid": "甲状腺检查结果，中文（正常如 未触及肿大）",
    "other_surgery": "外科其他，无 或 中文描述",
    "other_ent": "五官科其他，无 或 中文描述",
    "other_internal": "内科其他，无 或 中文描述",
    "other": "其他检查结果，无 或 中文描述",
    "past_history": "既往病史，无 或 既往疾病名称",
    "nutrition": "营养状况，中文（正常如 良好）",
    "blood_pressure": "血压，格式 收缩压/舒张压（如 118/76），收缩压 90~160、舒张压 55~100、收缩压>舒张压",
    "heart_vessel": "心脏及血管检查结果，中文医学描述（正常如 心律齐，未闻及杂音）",
    "lungs": "呼吸系统检查结果，中文医学描述（正常如 呼吸音清，未闻及干湿啰音）",
    "abdomen": "腹部检查结果，中文医学描述（正常如 腹软，无压痛）",
    "nervous": "神经及精神检查结果，中文（正常如 正常）",
    "other_lab": "其他化验，未见异常 或 中文描述",
    "alt": "丙氨酸氨基转移酶 ALT，数值（U/L），常见 10~40，可轻度偏高（45~70）",
    "ecg": "心电图结果，中文医学描述（正常如 窦性心律，正常心电图）",
    "chest_xray": "胸部透视/胸片结果，中文医学描述（正常如 未见异常 / 心膈肺未见异常）",
    "conclusion": "体检结论，按模板规则取允许值",
    "opinion": "体检意见，中文结论与建议，与 conclusion 一致",
    "diabetes": "糖尿病，只能是 无 或 有",
    "hypertension": "高血压，只能是 无 或 有",
    "blood_lipid": "血脂，只能是 无、偏高 或 偏低",
    "liver": "肝功，只能是 无、偏高 或 偏低",
    "liver_gall": "肝（胆）脏检查结果，中文医学描述（正常如 未触及）",
    "spleen": "脾脏检查结果，中文医学描述（正常如 未触及）",
    "glucose": "血糖，只能是 无、偏高 或 偏低",
    "urine": "尿常规，只能是 无 或 异常",
    "b_ultrasound": "B超，无 或 具体发现（如 脂肪肝、肝囊肿）",
    "blood_routine": "血常规，只能是 无 或 异常",
    "hemoglobin": "血红蛋白（g/L），数字，或 偏低 / 偏高；正常参考：男 130~175，女 115~150",
    "remark_checkbox": "只能是 □正常 □不正常 或 □正常 ■不正常，必须与是否有异常一致",
    "company": "中文虚构公司名称",
    "year": "整数年份，填 2026",
    "dept": "中文部门或科室名称",
    "doctor_eye": "中文虚构体检医生姓名",
    "vision": "视力，一位小数字符串，取值 4.4~5.3（如 5.0、4.9）",
    "parent_name": "中文虚构家长姓名（2-4 个汉字）",
    "child_name": "中文虚构儿童姓名（2-4 个汉字），同一模板内不重复",
    "kindergarten": "中文幼儿园名称",
    "hearing_tick": "听力通过标记：通过填 √，未通过填 空字符串 \"\"",
    "hearing_fail": "听力未通过标记：未通过填 √，通过填 空字符串 \"\"",
    "vision_tick": "视力通过标记：通过填 √，未通过填 空字符串 \"\"",
    "vision_fail": "视力未通过标记：未通过填 √，通过填 空字符串 \"\"",
    "hb": "Hb 结果，只能是 正常 或 偏低",
    "illness": "患病情况，填 无 或 常见轻症（如 感冒）",
    "development": "发育评价/发育及营养状况，中文短语（如 健康、一般、良好）",
    "class_name": "班级名称，如 小一班",
    "teacher_name": "中文虚构老师姓名",
    "remark": "备注；视力异常写 视力筛查异常，建议复查；视力正常写 正常",
    "patient_type": "病人类型，只能是 门诊 或 体检",
    "test_time": "检验时间，格式 YYYY-MM-DD HH:MM，日期在 2026-11-01 至 2026-12-17 内",
    "outpatient_no": "门诊号，如 MZ2026001，同一模板内不重复",
    "bed_no": "床号，门诊或体检统一填 —",
    "hospital_title": "中文虚构医院名称",
    "remark_lab": "检验备注，固定填 合成测试数据",
    "r_tbil": "总胆红素数值（umol/L，参考 5.0~20.1）",
    "r_dbil": "直接胆红素数值（umol/L，参考 0.3~6.8）",
    "r_idbil": "间接胆红素数值（umol/L，参考 1.1~17.0）",
    "r_ast": "谷草转氨酶数值（U/L，参考 0~37）",
    "r_alt": "谷丙转氨酶数值（U/L，参考 0~42）",
    "r_stal": "谷草/谷丙比值（参考 0.5~1.5），必须等于 r_ast / r_alt",
    "r_alp": "碱性磷酸酯数值（U/L，参考 34~140）",
    "r_ggt": "谷氨酰转移酶数值（U/L，参考 0~40）",
    "r_tp": "总蛋白数值（g/L，参考 60.0~80.0），必须等于白蛋白+球蛋白",
    "r_alb": "白蛋白数值（g/L，参考 38.0~54.0）",
    "r_glo": "球蛋白数值（g/L，参考 20.0~45.0）",
    "r_ag": "白球比，参考 1.5~2.5，必须等于白蛋白/球蛋白",
    "r_bun": "尿素数值（umol/L，参考 2.5~6.3）",
    "r_crea": "肌酐数值（umol/L，参考 31.8~93.7）",
    "r_ua": "尿酸数值（umol/L，参考 200~400）",
    "pulse": "脉搏（次/分），整数 55~100",
    "respiration": "呼吸（次/分），整数 12~22",
    "heart_lung": "心肺功能，中文医学描述（正常如 未闻及明显异常）",
    "liver_spleen": "肝、脾、双肾检查结果，中文（正常如 肋下未触及）",
    "liver_kidney": "肝肾功能，中文检验结果（正常如 未见异常）",
    "hepb": "乙肝两对半，阴性 或 阳性",
    "blood_type": "ABO 血型，A型 / B型 / O型 / AB型",
    "city": "中国城市名，如 北京市",
    "lab_result": "检验结果，中文描述（正常如 血常规、尿常规未见异常）",
    "gyne_check": "滴虫检查：男性填 不适用；女性填 正常 或 异常",
    "gyne_candida": "念珠菌检查：男性填 不适用；女性填 阴性 或 阳性",
    "gonorrhea": "淋球菌，阴性 或 阳性",
    "syphilis": "梅毒螺旋体，阴性 或 阳性",
}

SLUG_RULES = {
    "入职体检登记表": {
        "field_overrides": {
            "age": "整数，22~35 岁",
            "hearing_left": "只填数字 5（不要带“米”）",
            "hearing_right": "只填数字 5（不要带“米”）",
            "conclusion": "只能是 合格 或 不合格",
        },
        "scenario": "生成 3 条：2 条各项正常，1 条轻度转氨酶偏高（alt 45~70），其 opinion 中写明复查建议，conclusion 仍为“合格”；男女混合。",
        "rules": "- 矫正视力 >= 同眼裸眼视力；矫正视力 == 裸眼视力时 degree 填 0，否则 degree 填 50~600 的整数。\n"
                 "- 身高：男 160~195、女 150~180（cm）；体重：男 50~110、女 40~90（kg）。\n"
                 "- 血压格式 收缩压/舒张压（如 118/76）。\n"
                 "- hearing_left/hearing_right 只填 5。\n"
                 "- alt 为数字（U/L）；若 alt>40，opinion 必须包含“复查”或“转氨酶”。",
    },
    "体检登记表": {
        "field_overrides": {
            "age": "整数，19~60 岁",
            "ecg": "只能是 无 或 异常（不要填“窦性心律”等心电图描述）",
            "remark_checkbox": "只能是 □正常 □不正常 或 □正常 ■不正常（必须与异常字段一致）",
        },
        "scenario": "生成 15 条：至少 5 条所有指标完全正常，至少 3 条存在异常；男女混合；姓名与手机号不重复。",
        "rules": "- 序号 seq 1~15。异常字段定义：diabetes/hypertension 为“有”，ecg/urine/blood_routine 为“异常”，blood_lipid/liver/glucose 为“偏高/偏低”，b_ultrasound 不是“无”，hemoglobin 为“偏低/偏高”或数字超出性别参考范围（男 130~175，女 115~150）。\n"
                 "- remark_checkbox：有任一异常字段必须为“□正常 ■不正常”，否则必须为“□正常 □不正常”。\n"
                 "- hemoglobin 填数字（g/L）或 偏低/偏高。",
    },
    "企业员工体检视力统计表": {
        "field_overrides": {"age": "整数，20~60 岁"},
        "scenario": "生成 20 条：性别混合；视力 >=5.0 至少 10 条，4.8~4.9 至少 3 条，<=4.7 至少 2 条；同模板姓名不重复。",
        "rules": "- company 使用中文虚构公司名（如 星桥科技有限公司）；year 填 2026；exam_date 统一 2026-12-10；dept 用中文部门名（如 研发部、生产部、行政部、财务部、质检部、市场部、客服部）。\n"
                 "- vision 只能是 4.4~5.3 的一位小数字符串（如 \"5.0\"）。\n"
                 "- 不要输出 seq 和 tick 勾选字段，程序会按 vision 自动生成勾选列；doctor_eye 填中文医生姓名。",
    },
    "幼儿园体检登记表": {
        "field_overrides": {},
        "scenario": "生成 12 条：seq 1~12；exam_date 统一 2026-11-20；儿童姓名不重复、家长手机号不重复；至少 1 人听力未通过、至少 1 人视力未通过、至少 1 人 hb=偏低。",
        "rules": "- birth_date 必须使 2026-11-20 当天满 3~6 周岁；weight 12~35（kg），height 85~130（cm）。\n"
                 "- hearing_tick/hearing_fail 二选一填 √，另一个填空字符串 \"\"；vision_tick/vision_fail 规则相同。\n"
                 "- hb 为 正常 或 偏低；illness 为 无 或常见轻症（如 感冒）；development 为 健康 或 一般。\n"
                 "- address 为完整中文住址；kindergarten 为中文幼儿园名。",
    },
    "检验报告单": {
        "field_overrides": {
            "age": "整数，20~75 岁",
        },
        "scenario": "生成 3 条：001 与 003 所有检验值都在参考范围内；002 为轻度肝功能异常：r_alt 55~90、r_ast 38~55、r_ggt 45~70，其余指标在参考范围内；三条都必须满足等式关系。",
        "rules": "- seq 1~3；patient_type 为 门诊 或 体检；bed_no 统一填 “—”；test_time 格式 YYYY-MM-DD HH:MM 且在 2026-11-01 至 2026-12-17 内；outpatient_no 三条不重复；remark_lab 填 合成测试数据。\n"
                 "- 检验数值必须同时满足（保留 1 位小数，允许 ±0.2/±0.15 的舍入误差）：\n"
                 "  TBIL = DBIL + IDBIL；TP = ALB + GLO；A/G = ALB / GLO；ST/AL = AST / ALT。\n"
                 "- 参考范围：TBIL 5.0~20.1；DBIL 0.3~6.8；IDBIL 1.1~17.0；AST 0~37；ALT 0~42；ST/AL 0.5~1.5；ALP 34~140；GGT 0~40；TP 60.0~80.0；ALB 38.0~54.0；GLO 20.0~45.0；A/G 1.5~2.5；BUN 2.5~6.3；CREA 31.8~93.7；UA 200~400。\n"
                 "- 所有 r_* 字段填数字，不要带单位；请自己先计算再输出，确保等式成立。",
    },
    "员工入职健康体检表": {
        "field_overrides": {
            "hearing_left": "填 5米",
            "hearing_right": "填 5米",
            "conclusion": "填 健康或正常",
        },
        "scenario": "生成 3 条健康入职体检记录：男女混合；年龄按 birth_date 推算 20~50 岁；全部结论为“健康或正常”。",
        "rules": "- id_number 校验位合法，第 7-14 位生日必须与 birth_date 一致，第 17 位奇偶与 gender 一致（男奇女偶）。\n"
                 "- 矫正视力 >= 同眼裸眼视力；无 degree 字段。\n"
                 "- hearing_left/hearing_right 填 5米；pulse 55~100；respiration 12~22；blood_pressure 格式 收缩压/舒张压。\n"
                 "- blood_type 为 A型/B型/O型/AB型；eye_disease/ear_disease 填 无；color_vision 填 正常；hepb 填 阴性；conclusion 填 健康或正常。",
    },
    "幼儿园儿童体检表": {
        "field_overrides": {},
        "scenario": "生成 8 条：seq 1~8；class_name 统一 小一班；teacher_name 统一同一中文姓名；exam_date 统一 2026-11-25；姓名不重复，男女混合；1~3 名儿童视力异常（任一视力 <5.0）。",
        "rules": "- age 为 3~6 周岁整数；height 85~125（cm）；weight 12~32（kg）；vision_left/vision_right 取值 4.4~5.3。\n"
                 "- 若任一视力 <5.0，remark 必须包含“视力筛查异常，建议复查”；若两眼视力都 >=5.0，remark 必须正好是“正常”。",
    },
    "体格检查表": {
        "field_overrides": {
            "hearing_left": "填 5米",
            "hearing_right": "填 5米",
            "conclusion": "填 体检合格",
        },
        "scenario": "生成 3 条健康体检记录：seq 1~3；男女混合；年龄 18~60，birth_date 与 exam_date 计算周岁一致；结论全部为“体检合格”。",
        "rules": "- city 用中国城市名（如 北京市）；height 男 155~195、女 145~180（cm）；weight 男 45~110、女 35~95（kg）；chest 70~115（cm）。\n"
                 "- blood_pressure 格式正确；vision_left/vision_right 取值 4.4~5.3；hearing_left/hearing_right 填 5米；color_vision 正常。\n"
                 "- 各项检查描述使用自然中文医学表述，与“体检合格”一致；past_history 填 无 或既往病名。",
    },
    "教师资格申请人员体检表": {
        "field_overrides": {
            "age": "整数，22~35 岁",
            "hearing_left": "只填数字 5（不要带“米”）",
            "hearing_right": "只填数字 5（不要带“米”）",
            "conclusion": "只能是 合格 或 不合格",
        },
        "scenario": "生成 3 条：性别至少 1 男 1 女（建议 女、男、女）；年龄 22~35；姓名/id_number/phone 不重复；结论全部为“合格”。",
        "rules": "- id_number 校验位合法，第 17 位奇偶与 gender 一致；由 id_number 推出的出生日期在 exam_date 时周岁应等于 age。\n"
                 "- city 用 北京市；身高：男 160~195、女 150~180（cm）；体重 35~110（kg）；vision 矫正 >= 裸眼；矫正 != 裸眼时 degree 填 50~600 的正整数，否则 degree 填 0；hearing_left/hearing_right 只填 5。\n"
                 "- gyne_check/gyne_candida：gender=男 时两者都填“不适用”；gender=女 时 gyne_check 填 正常（或 异常）、gyne_candida 填 阴性（或 阳性）。\n"
                 "- gonorrhea 与 syphilis 填 阴性；alt 为数字（U/L）；blood_routine/urine/ecg/chest_xray 正常表述；conclusion 填 合格。",
    },
}

# ---------------------------------------------------------------------------
# Validation helpers
# ---------------------------------------------------------------------------

def _is_numeric(value) -> bool:
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    return isinstance(value, str) and re.fullmatch(r"-?\d+(?:\.\d+)?", value.strip()) is not None


def _num(value) -> float:
    if not _is_numeric(value):
        raise ValueError(f"应为数字，实际 {value!r}")
    return float(value)


def _int(value) -> int:
    f = _num(value)
    if abs(f - round(f)) > 1e-9:
        raise ValueError(f"应为整数，实际 {value!r}")
    return int(round(f))


def _parse_date(value, label="日期") -> date:
    if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        raise ValueError(f"{label}必须为 YYYY-MM-DD，实际 {value!r}")
    return datetime.strptime(value, "%Y-%m-%d").date()


def _parse_datetime(value) -> datetime:
    if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}", value):
        raise ValueError(f"检验时间必须为 YYYY-MM-DD HH:MM，实际 {value!r}")
    return datetime.strptime(value, "%Y-%m-%d %H:%M")


def _parse_vision(value) -> float:
    if isinstance(value, bool):
        raise ValueError(f"视力应为 4.4~5.3 的数字，实际 {value!r}")
    if isinstance(value, (int, float)):
        f = float(value)
        text = str(value)
    else:
        text = str(value).strip()
        if not re.fullmatch(r"\d(?:\.\d+)?", text):
            raise ValueError(f"视力应为 4.4~5.3 的数字，实际 {value!r}")
        f = float(text)
    if not (VISION_MIN <= f <= VISION_MAX) or abs(f * 10 - round(f * 10)) > 1e-9:
        raise ValueError(f"视力应在 4.4~5.3 且最多 1 位小数，实际 {value!r}")
    return f


def _parse_bp(value) -> tuple[int, int]:
    if not isinstance(value, str) or not re.fullmatch(r"\d{2,3}\s*/\s*\d{2,3}", value.strip()):
        raise ValueError(f"血压格式应为 收缩压/舒张压，实际 {value!r}")
    sys_v, dia_v = (int(x) for x in re.split(r"\s*/\s*", value.strip()))
    if not (90 <= sys_v <= 160 and 55 <= dia_v <= 100 and sys_v > dia_v):
        raise ValueError(f"血压数值应在 90~160 / 55~100 且收缩压大于舒张压，实际 {value!r}")
    return sys_v, dia_v


def _id_checksum(area: str, birth: str, seq: str) -> str:
    base = area + birth + seq
    weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    return "10X98765432"[sum(int(d) * w for d, w in zip(base, weights)) % 11]


def _check_id_number(value, gender: str, birth_date: str | None = None) -> date:
    if not isinstance(value, str) or not re.fullmatch(r"\d{17}[\dX]", value):
        raise ValueError(f"身份证号必须为 18 位（末位可为 X），实际 {value!r}")
    area, birth_s, seq, check = value[:6], value[6:14], value[14:17], value[17]
    if area == "000000":
        raise ValueError("身份证地区码不能为全 0")
    birth = datetime.strptime(birth_s, "%Y%m%d").date()
    if check.upper() != _id_checksum(area, birth_s, seq):
        raise ValueError(f"身份证校验位错误（应为 {_id_checksum(area, birth_s, seq)}）")
    expected_parity = 1 if gender == "男" else 0
    if int(seq[-1]) % 2 != expected_parity:
        raise ValueError(f"身份证第 17 位奇偶（{seq[-1]}）与性别 {gender} 不一致")
    if birth_date and birth_s != birth_date.replace("-", ""):
        raise ValueError(f"身份证出生日期 {birth_s} 与 birth_date {birth_date} 不一致")
    return birth


def _age_on(birth: date, day: date) -> int:
    return day.year - birth.year - (1 if (day.month, day.day) < (birth.month, birth.day) else 0)


def _check_name(value, field: str):
    if not isinstance(value, str) or not re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", value.strip()):
        raise ValueError(f"{field} 应为 2~4 个汉字的虚构中文姓名，实际 {value!r}")


def _check_date(value, label="日期", require_range: bool = False) -> date:
    d = _parse_date(value, label)
    if require_range and not (MIN_DATE <= d <= MAX_DATE):
        raise ValueError(f"{label} 应在 {MIN_DATE} 至 {MAX_DATE} 之间，实际 {value}")
    return d


def _check_unique(records, fields, errors):
    for field in fields:
        values = [r.get(field) for r in records if isinstance(r, dict)]
        if field in ("name", "child_name", "id_number", "phone", "outpatient_no"):
            cleaned = [str(v).strip() for v in values if v not in (None, "")]
            dup = sorted({v for v in cleaned if cleaned.count(v) > 1})
            if dup:
                errors.append(f"字段 {field} 在同一模板内重复：{dup[:5]}")


def _field_present_ok(value, allow_blank: bool) -> bool:
    if value is None:
        return allow_blank
    if isinstance(value, str):
        return allow_blank or value.strip() != ""
    return True


def validate_records(spec: dict, fields: list[str], records) -> list[str]:
    slug = spec["slug"]
    expected = spec["record_count"]
    errors: list[str] = []
    if not isinstance(records, list):
        return ["records 必须是数组"]
    if len(records) != expected:
        errors.append(f"记录数量必须为 {expected}，实际 {len(records)}")
    derived = set(spec.get("derived_fields", []))
    allowed = set(fields) | derived
    blank_ok = set(spec.get("blank_fields", [])) | {
        "hearing_tick", "hearing_fail", "vision_tick", "vision_fail"}
    # Templates driven by an LLM-generated domain profile use generic presence checks plus
    # profile constraints instead of medical/Chinese-specific legacy field rules.
    universal = bool(spec.get("_domain_profile"))
    for idx, rec in enumerate(records):
        if not isinstance(rec, dict):
            errors.append(f"记录{idx+1}: 必须是 JSON 对象")
            continue
        for field in fields:
            if field not in rec:
                errors.append(f"记录{idx+1}: 缺少字段 {field}")
            elif not _field_present_ok(rec[field], field in blank_ok):
                errors.append(f"记录{idx+1}: 字段 {field} 不能为空")
        extra = sorted(set(rec) - allowed)
        if extra:
            errors.append(f"记录{idx+1}: 出现未定义字段 {extra}")
        if "seq" in fields:
            try:
                if _int(rec.get("seq")) != idx + 1:
                    errors.append(f"记录{idx+1}: seq 应为 {idx + 1}")
            except ValueError as exc:
                errors.append(f"记录{idx+1}: seq 错误：{exc}")
        if universal:
            continue
        for f in ("name", "child_name", "parent_name", "teacher_name"):
            if f in fields and rec.get(f) is not None:
                try:
                    _check_name(rec.get(f), f)
                except ValueError as exc:
                    errors.append(f"记录{idx+1}: {exc}")
        if "gender" in fields and rec.get("gender") not in ("男", "女"):
            errors.append(f"记录{idx+1}: gender 只能是 男/女，实际 {rec.get('gender')!r}")
        if "phone" in fields:
            if not isinstance(rec.get("phone"), str) or not re.fullmatch(r"1[3-9]\d{9}", rec["phone"].strip()):
                errors.append(f"记录{idx+1}: phone 必须为 11 位手机号，实际 {rec.get('phone')!r}")
        if "age" in fields and "age" in rec:
            try:
                age = _int(rec["age"])
                if not (3 <= age <= 100):
                    errors.append(f"记录{idx+1}: age 超出合理范围 3~100")
            except ValueError as exc:
                errors.append(f"记录{idx+1}: age 错误：{exc}")
        if "exam_date" in fields:
            try:
                _check_date(rec.get("exam_date"), "exam_date", require_range=True)
            except ValueError as exc:
                errors.append(f"记录{idx+1}: {exc}")
        if "birth_date" in fields:
            try:
                b = _check_date(rec.get("birth_date"), "birth_date")
                if "exam_date" in rec:
                    e = _parse_date(rec.get("exam_date"), "exam_date")
                    if b > e:
                        errors.append(f"记录{idx+1}: birth_date 晚于 exam_date")
            except ValueError as exc:
                errors.append(f"记录{idx+1}: {exc}")
        if "blood_pressure" in fields:
            try:
                _parse_bp(rec.get("blood_pressure"))
            except ValueError as exc:
                errors.append(f"记录{idx+1}: {exc}")
        for f in ("height", "weight", "chest", "alt", "pulse", "respiration", "year"):
            if f in fields and f in rec:
                try:
                    _num(rec[f])
                except ValueError as exc:
                    errors.append(f"记录{idx+1}: {f} {exc}")
        for f in ("vision_left", "vision_right"):
            if f in fields:
                try:
                    _parse_vision(rec.get(f))
                except ValueError as exc:
                    errors.append(f"记录{idx+1}: {f} {exc}")
        for f in ("corrected_left", "corrected_right"):
            if f in fields:
                try:
                    _parse_vision(rec.get(f))
                except ValueError as exc:
                    errors.append(f"记录{idx+1}: {f} {exc}")
    if not universal:
        _check_unique(records, fields, errors)

    # Machine-checkable constraints from the domain profile.
    errors.extend(constraint_engine.validate_constraints(spec.get("constraints") or [], records))

    # Template-specific semantic checks.
    validator = spec.get("validator") or _VALIDATORS.get(slug)
    if validator:
        try:
            validator(spec, records, fields, errors)
        except Exception as exc:  # noqa: BLE001 - 校验器异常本身应阻断
            errors.append(f"校验器异常（{slug}）：{type(exc).__name__}: {exc}")
    return errors


def _check_vision_fields(rec, idx, errors, prefix_pairs):
    for naked_key, corrected_key, degree_key in prefix_pairs:
        try:
            naked = _parse_vision(rec.get(naked_key))
            corrected = _parse_vision(rec.get(corrected_key))
        except ValueError as exc:
            errors.append(f"记录{idx+1}: {exc}")
            continue
        if corrected < naked:
            errors.append(f"记录{idx+1}: {corrected_key} ({corrected}) 小于 {naked_key} ({naked})")
        if degree_key:
            try:
                degree = _num(rec.get(degree_key))
            except ValueError as exc:
                errors.append(f"记录{idx+1}: {degree_key} {exc}")
                continue
            if degree < 0 or abs(degree - round(degree)) > 1e-9 or degree > 1200:
                errors.append(f"记录{idx+1}: {degree_key} 应为非负整数，实际 {rec.get(degree_key)!r}")
                continue
            if corrected == naked and degree != 0:
                errors.append(f"记录{idx+1}: 矫正视力等于裸眼视力时 {degree_key} 必须为 0")
            if corrected > naked and degree < 50:
                errors.append(f"记录{idx+1}: 矫正视力高于裸眼视力时 {degree_key} 应 >=50")


def _validate_onboarding(spec, records, fields, errors):
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            if not 22 <= _int(rec["age"]) <= 35:
                errors.append(f"记录{i+1}: age 应在 22~35")
        except (ValueError, KeyError):
            pass
        hw = rec.get("height"), rec.get("weight")
        try:
            h, w = _num(hw[0]), _num(hw[1])
            if rec.get("gender") == "男" and not (160 <= h <= 195):
                errors.append(f"记录{i+1}: 男性身高 {h} 应在 160~195cm")
            if rec.get("gender") == "女" and not (150 <= h <= 180):
                errors.append(f"记录{i+1}: 女性身高 {h} 应在 150~180cm")
            if rec.get("gender") == "男" and not (50 <= w <= 110):
                errors.append(f"记录{i+1}: 男性体重 {w} 应在 50~110kg")
            if rec.get("gender") == "女" and not (40 <= w <= 90):
                errors.append(f"记录{i+1}: 女性体重 {w} 应在 40~90kg")
        except (ValueError, TypeError):
            pass
        _check_vision_fields(rec, i, errors, [
            ("vision_left", "corrected_left", "degree_left"),
            ("vision_right", "corrected_right", "degree_right"),
        ])
        try:
            a = _num(rec.get("alt"))
            if not 0 <= a <= 150:
                errors.append(f"记录{i+1}: alt 超出合理范围 0~150")
            if a > 40 and rec.get("conclusion") == "合格":
                opinion = str(rec.get("opinion", ""))
                if "复查" not in opinion and "转氨酶" not in opinion:
                    errors.append(f"记录{i+1}: alt 偏高但 opinion 未给出复查/转氨酶建议")
        except ValueError:
            pass
        if rec.get("conclusion") not in ("合格", "不合格"):
            errors.append(f"记录{i+1}: conclusion 只能是 合格/不合格")
        for f in ("hearing_left", "hearing_right"):
            try:
                if _num(rec.get(f)) not in (4, 5, 6):
                    errors.append(f"记录{i+1}: {f} 只填 5（整数）")
            except ValueError as exc:
                errors.append(f"记录{i+1}: {f} {exc}")
        for f in ("stutter", "hoarse"):
            if rec.get(f) not in ("否", "是"):
                errors.append(f"记录{i+1}: {f} 只能是 否/是")
        if rec.get("color_vision") not in ("正常", "色弱", "色盲"):
            errors.append(f"记录{i+1}: color_vision 只能是 正常/色弱/色盲")


def _validate_registration(spec, records, fields, errors):
    abnormal_total = 0
    normal_total = 0
    allowed = {
        "diabetes": {"无", "有"}, "hypertension": {"无", "有"},
        "ecg": {"无", "异常"}, "blood_lipid": {"无", "偏高", "偏低"},
        "liver": {"无", "偏高", "偏低"}, "glucose": {"无", "偏高", "偏低"},
        "urine": {"无", "异常"}, "blood_routine": {"无", "异常"},
    }
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            if not 19 <= _int(rec["age"]) <= 60:
                errors.append(f"记录{i+1}: age 应在 19~60")
        except (ValueError, KeyError):
            pass
        for f, vals in allowed.items():
            if rec.get(f) not in vals:
                errors.append(f"记录{i+1}: {f} 只能是 {'/'.join(sorted(vals))}，实际 {rec.get(f)!r}")
        if rec.get("b_ultrasound") in (None, ""):
            errors.append(f"记录{i+1}: b_ultrasound 不能为空")
        abnormal = any([
            rec.get("diabetes") == "有", rec.get("hypertension") == "有",
            rec.get("ecg") == "异常", rec.get("blood_lipid") in ("偏高", "偏低"),
            rec.get("liver") in ("偏高", "偏低"), rec.get("glucose") in ("偏高", "偏低"),
            rec.get("urine") == "异常", rec.get("blood_routine") == "异常",
            rec.get("b_ultrasound") not in (None, "", "无"),
            rec.get("hemoglobin") in ("偏低", "偏高"),
        ])
        hb = rec.get("hemoglobin")
        if _is_numeric(hb):
            try:
                hv = _num(hb)
                if not (90 <= hv <= 190):
                    errors.append(f"记录{i+1}: hemoglobin {hv} 超出合理范围 90~190 g/L")
                normal_range = (130, 175) if rec.get("gender") == "男" else (115, 150)
                if not (normal_range[0] <= hv <= normal_range[1]):
                    abnormal = True
            except ValueError:
                pass
        elif hb not in ("偏低", "偏高"):
            errors.append(f"记录{i+1}: hemoglobin 应为数字或 偏低/偏高，实际 {hb!r}")
        checkbox = re.sub(r"\s+", "", str(rec.get("remark_checkbox", "")))
        if checkbox not in ("□正常□不正常", "□正常■不正常"):
            errors.append(f"记录{i+1}: remark_checkbox 必须是 □正常 □不正常 或 □正常 ■不正常，实际 {rec.get('remark_checkbox')!r}")
        elif ("■" in checkbox) != abnormal:
            errors.append(f"记录{i+1}: remark_checkbox 与异常字段不一致（当前{'有' if abnormal else '无'}异常）")
        if abnormal:
            abnormal_total += 1
        else:
            normal_total += 1
    if abnormal_total < 3:
        errors.append(f"体检登记表至少 3 条异常记录，实际 {abnormal_total}")
    if normal_total < 5:
        errors.append(f"体检登记表至少 5 条完全正常记录，实际 {normal_total}")


def _validate_vision_stats(spec, records, fields, errors):
    normal = mild = low = 0
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            if not 20 <= _int(rec["age"]) <= 60:
                errors.append(f"记录{i+1}: age 应在 20~60")
        except (ValueError, KeyError):
            pass
        if not str(rec.get("company", "")).strip():
            errors.append(f"记录{i+1}: company 不能为空")
        try:
            if _int(rec.get("year")) != 2026:
                errors.append(f"记录{i+1}: year 应为 2026")
        except ValueError as exc:
            errors.append(f"记录{i+1}: year {exc}")
        try:
            v = _parse_vision(rec.get("vision"))
            if v >= 5.0:
                normal += 1
            elif v >= 4.8:
                mild += 1
            else:
                low += 1
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        for f in ("dept", "doctor_eye"):
            if not str(rec.get(f, "")).strip():
                errors.append(f"记录{i+1}: {f} 不能为空")
    if normal < 10:
        errors.append(f"企业员工体检视力统计表至少 10 条视力正常（>=5.0），实际 {normal}")
    if mild < 3:
        errors.append(f"企业员工体检视力统计表至少 3 条 4.8~4.9，实际 {mild}")
    if low < 2:
        errors.append(f"企业员工体检视力统计表至少 2 条 <=4.7，实际 {low}")


def _validate_kindergarten_reg(spec, records, fields, errors):
    hearing_fail = vision_fail = hb_low = 0
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            exam = _check_date(rec.get("exam_date"), "exam_date", require_range=True)
            birth = _parse_date(rec.get("birth_date"), "birth_date")
            age = _age_on(birth, exam)
            if not 3 <= age <= 6:
                errors.append(f"记录{i+1}: 体检日 2026-11-20 时周岁应为 3~6，实际 {age}")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            h, w = _num(rec.get("height")), _num(rec.get("weight"))
            if not 85 <= h <= 130:
                errors.append(f"记录{i+1}: 儿童身高 {h} 应在 85~130cm")
            if not 12 <= w <= 35:
                errors.append(f"记录{i+1}: 儿童体重 {w} 应在 12~35kg")
        except ValueError:
            pass
        for pair in (("hearing_tick", "hearing_fail"), ("vision_tick", "vision_fail")):
            a, b = str(rec.get(pair[0]) or "").strip(), str(rec.get(pair[1]) or "").strip()
            if not ((a == "√" and b == "") or (a == "" and b == "√")):
                errors.append(f"记录{i+1}: {pair[0]}/{pair[1]} 必须且只能一个为 √，另一个为空字符串")
            if b == "√":
                if pair[0] == "hearing_tick":
                    hearing_fail += 1
                else:
                    vision_fail += 1
        if rec.get("hb") not in ("正常", "偏低"):
            errors.append(f"记录{i+1}: hb 只能是 正常/偏低")
        elif rec["hb"] == "偏低":
            hb_low += 1
        if rec.get("development") not in ("健康", "一般"):
            errors.append(f"记录{i+1}: development 只能是 健康/一般")
        if not str(rec.get("address", "")).strip() or len(str(rec.get("address"))) < 5:
            errors.append(f"记录{i+1}: address 应为完整中文住址")
        if not str(rec.get("kindergarten", "")).strip():
            errors.append(f"记录{i+1}: kindergarten 不能为空")
    if hearing_fail < 1:
        errors.append("幼儿园体检登记表至少 1 人听力未通过")
    if vision_fail < 1:
        errors.append("幼儿园体检登记表至少 1 人视力未通过")
    if hb_low < 1:
        errors.append("幼儿园体检登记表至少 1 人 hb=偏低")


LAB_REFS = {
    "r_tbil": (5.0, 20.1), "r_dbil": (0.3, 6.8), "r_idbil": (1.1, 17.0),
    "r_ast": (0.0, 37.0), "r_alt": (0.0, 42.0), "r_stal": (0.5, 1.5),
    "r_alp": (34.0, 140.0), "r_ggt": (0.0, 40.0), "r_tp": (60.0, 80.0),
    "r_alb": (38.0, 54.0), "r_glo": (20.0, 45.0), "r_ag": (1.5, 2.5),
    "r_bun": (2.5, 6.3), "r_crea": (31.8, 93.7), "r_ua": (200.0, 400.0),
}


def _lab_in_range(rec) -> bool:
    for key, (lo, hi) in LAB_REFS.items():
        try:
            v = _num(rec.get(key))
        except ValueError:
            return False
        if not (lo <= v <= hi):
            return False
    return True


def _validate_lab_report(spec, records, fields, errors):
    normal_count = abnormal_alt = 0
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            if not 20 <= _int(rec["age"]) <= 75:
                errors.append(f"记录{i+1}: age 应在 20~75")
        except (ValueError, KeyError):
            pass
        if rec.get("patient_type") not in ("门诊", "体检"):
            errors.append(f"记录{i+1}: patient_type 只能是 门诊/体检")
        try:
            dt = _parse_datetime(rec.get("test_time"))
            if not (MIN_DATE <= dt.date() <= MAX_DATE):
                errors.append(f"记录{i+1}: test_time 日期应在 2026-11-01 至 2026-12-17")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if str(rec.get("bed_no", "")).strip() not in ("—", "-", ""):
            errors.append(f"记录{i+1}: 门诊/体检的 bed_no 应填 “—”")
        if str(rec.get("remark_lab", "")).strip() != "合成测试数据":
            errors.append(f"记录{i+1}: remark_lab 应填 合成测试数据")
        for f in ("hospital_title", "outpatient_no", "dept", "doctor"):
            if not str(rec.get(f, "")).strip():
                errors.append(f"记录{i+1}: {f} 不能为空")
        vals = {}
        for key in LAB_REFS:
            try:
                vals[key] = _num(rec.get(key))
            except ValueError as exc:
                errors.append(f"记录{i+1}: {key} {exc}")
        if len(vals) == len(LAB_REFS):
            checks = [
                ("TBIL = DBIL + IDBIL", vals["r_tbil"], vals["r_dbil"] + vals["r_idbil"], 0.25),
                ("TP = ALB + GLO", vals["r_tp"], vals["r_alb"] + vals["r_glo"], 0.25),
                ("A/G = ALB / GLO", vals["r_ag"], vals["r_alb"] / vals["r_glo"], 0.15),
                ("ST/AL = AST / ALT", vals["r_stal"], vals["r_ast"] / vals["r_alt"], 0.15),
            ]
            for label, got, expected, tol in checks:
                if abs(got - expected) > tol:
                    errors.append(
                        f"记录{i+1}: {label} 不成立（实际 {got:g}，按公式应为 {expected:.2f}）")
            plausible = {
                "r_tbil": (2, 40), "r_dbil": (0.1, 15), "r_idbil": (0.5, 30),
                "r_ast": (5, 200), "r_alt": (5, 300), "r_stal": (0.2, 3),
                "r_alp": (20, 400), "r_ggt": (5, 300), "r_tp": (45, 95),
                "r_alb": (25, 60), "r_glo": (10, 55), "r_ag": (0.5, 4),
                "r_bun": (1, 15), "r_crea": (20, 300), "r_ua": (100, 800),
            }
            for key, (lo, hi) in plausible.items():
                if not (lo <= vals[key] <= hi):
                    errors.append(f"记录{i+1}: {key}={vals[key]} 超出合理范围 {lo}~{hi}")
        if _lab_in_range(rec):
            normal_count += 1
        else:
            try:
                if _num(rec.get("r_alt")) > 42:
                    abnormal_alt += 1
            except ValueError:
                pass
    if normal_count < 2:
        errors.append(f"检验报告单至少 2 条所有指标均在参考范围内，实际 {normal_count}")
    if abnormal_alt < 1:
        errors.append("检验报告单至少 1 条 r_alt>42 的轻度肝功能异常记录")


def _validate_employee_health(spec, records, fields, errors):
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            birth = _check_date(rec.get("birth_date"), "birth_date")
            exam = _check_date(rec.get("exam_date"), "exam_date", require_range=True)
            age = _age_on(birth, exam)
            if not 20 <= age <= 50:
                errors.append(f"记录{i+1}: 20~50 岁，实际 {age}")
            _check_id_number(rec.get("id_number"), rec.get("gender"), rec.get("birth_date"))
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        _check_vision_fields(rec, i, errors, [
            ("vision_left", "corrected_left", None),
            ("vision_right", "corrected_right", None),
        ])
        for f in ("hearing_left", "hearing_right"):
            if not re.fullmatch(r"5\s*米", str(rec.get(f, "")).strip()):
                errors.append(f"记录{i+1}: {f} 应填 5米，实际 {rec.get(f)!r}")
        try:
            if not 55 <= _int(rec.get("pulse")) <= 100:
                errors.append(f"记录{i+1}: pulse 应在 55~100")
            if not 12 <= _int(rec.get("respiration")) <= 22:
                errors.append(f"记录{i+1}: respiration 应在 12~22")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        if rec.get("blood_type") not in ("A型", "B型", "O型", "AB型"):
            errors.append(f"记录{i+1}: blood_type 应为 A型/B型/O型/AB型，实际 {rec.get('blood_type')!r}")
        if rec.get("conclusion") not in ("健康或正常", "一般或较弱", "有慢性病"):
            errors.append(f"记录{i+1}: conclusion 只能是 健康或正常/一般或较弱/有慢性病")
        if rec.get("eye_disease") not in (None, "无"):
            errors.append(f"记录{i+1}: eye_disease 健康记录应为 无")
        if rec.get("ear_disease") not in (None, "无"):
            errors.append(f"记录{i+1}: ear_disease 健康记录应为 无")


def _validate_kindergarten_form(spec, records, fields, errors):
    classes, teachers, dates = set(), set(), set()
    abnormal = 0
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        classes.add(rec.get("class_name"))
        teachers.add(rec.get("teacher_name"))
        dates.add(rec.get("exam_date"))
        try:
            if not 3 <= _int(rec.get("age")) <= 6:
                errors.append(f"记录{i+1}: age 应在 3~6")
            h, w = _num(rec.get("height")), _num(rec.get("weight"))
            if not 85 <= h <= 125:
                errors.append(f"记录{i+1}: 身高 {h} 应在 85~125cm")
            if not 12 <= w <= 32:
                errors.append(f"记录{i+1}: 体重 {w} 应在 12~32kg")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            vl = _parse_vision(rec.get("vision_left"))
            vr = _parse_vision(rec.get("vision_right"))
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
            continue
        is_abnormal = vl < 5.0 or vr < 5.0
        remark = str(rec.get("remark", "")).strip()
        if is_abnormal:
            abnormal += 1
            if "异常" not in remark and "复查" not in remark:
                errors.append(f"记录{i+1}: 视力异常时 remark 应写 视力筛查异常，建议复查")
        else:
            if remark != "正常":
                errors.append(f"记录{i+1}: 两眼视力正常时 remark 必须为 正常")
    if len(classes) > 1:
        errors.append(f"幼儿园儿童体检表 class_name 应统一，实际 {sorted(classes)}")
    if len(teachers) > 1:
        errors.append(f"幼儿园儿童体检表 teacher_name 应统一，实际 {sorted(teachers)}")
    if len(dates) > 1:
        errors.append(f"幼儿园儿童体检表 exam_date 应统一，实际 {sorted(dates)}")
    if not 1 <= abnormal <= 3:
        errors.append(f"幼儿园儿童体检表应有 1~3 名视力异常儿童，实际 {abnormal}")


def _validate_physical(spec, records, fields, errors):
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        try:
            birth = _check_date(rec.get("birth_date"), "birth_date")
            exam = _check_date(rec.get("exam_date"), "exam_date", require_range=True)
            age = _age_on(birth, exam)
            if not (18 <= age <= 60 and age == _int(rec.get("age"))):
                errors.append(f"记录{i+1}: age={rec.get('age')} 与出生日期计算的周岁 {age} 不一致或不在 18~60")
            h, w, c = _num(rec.get("height")), _num(rec.get("weight")), _num(rec.get("chest"))
            if rec.get("gender") == "男" and not 155 <= h <= 195:
                errors.append(f"记录{i+1}: 男性身高 {h} 应在 155~195cm")
            if rec.get("gender") == "女" and not 145 <= h <= 180:
                errors.append(f"记录{i+1}: 女性身高 {h} 应在 145~180cm")
            if not 35 <= w <= 110:
                errors.append(f"记录{i+1}: 体重 {w} 应在 35~110kg")
            if not 70 <= c <= 115:
                errors.append(f"记录{i+1}: 胸围 {c} 应在 70~115cm")
        except (ValueError, KeyError) as exc:
            errors.append(f"记录{i+1}: {exc}")
        try:
            _parse_vision(rec.get("vision_left"))
            _parse_vision(rec.get("vision_right"))
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        for f in ("hearing_left", "hearing_right"):
            if not re.fullmatch(r"5\s*米", str(rec.get(f, "")).strip()):
                errors.append(f"记录{i+1}: {f} 应填 5米，实际 {rec.get(f)!r}")
        if rec.get("conclusion") not in ("体检合格", "体检不合格"):
            errors.append(f"记录{i+1}: conclusion 只能是 体检合格/体检不合格")
        if not str(rec.get("city", "")).strip():
            errors.append(f"记录{i+1}: city 不能为空")


def _validate_teacher(spec, records, fields, errors):
    genders = set()
    for i, rec in enumerate(records):
        if not isinstance(rec, dict):
            continue
        genders.add(rec.get("gender"))
        try:
            age = _int(rec.get("age"))
            if not 22 <= age <= 35:
                errors.append(f"记录{i+1}: age 应在 22~35")
            birth = _check_id_number(rec.get("id_number"), rec.get("gender"))
            exam = _check_date(rec.get("exam_date"), "exam_date", require_range=True)
            if _age_on(birth, exam) != age:
                errors.append(f"记录{i+1}: id_number 出生日期推算周岁 {_age_on(birth, exam)} 与 age {age} 不一致")
        except ValueError as exc:
            errors.append(f"记录{i+1}: {exc}")
        _check_vision_fields(rec, i, errors, [
            ("vision_left", "corrected_left", "degree_left"),
            ("vision_right", "corrected_right", "degree_right"),
        ])
        try:
            h, w = _num(rec.get("height")), _num(rec.get("weight"))
            if rec.get("gender") == "男" and not 160 <= h <= 195:
                errors.append(f"记录{i+1}: 男性身高 {h} 应在 160~195cm")
            if rec.get("gender") == "女" and not 150 <= h <= 180:
                errors.append(f"记录{i+1}: 女性身高 {h} 应在 150~180cm")
            if not 35 <= w <= 110:
                errors.append(f"记录{i+1}: 体重 {w} 应在 35~110kg")
            alt = _num(rec.get("alt"))
            if not 0 <= alt <= 150:
                errors.append(f"记录{i+1}: alt 应在 0~150")
        except (ValueError, KeyError) as exc:
            errors.append(f"记录{i+1}: {exc}")
        for f in ("hearing_left", "hearing_right"):
            try:
                if _num(rec.get(f)) not in (4, 5, 6):
                    errors.append(f"记录{i+1}: {f} 只填 5")
            except ValueError as exc:
                errors.append(f"记录{i+1}: {f} {exc}")
        if rec.get("gender") == "男":
            if rec.get("gyne_check") != "不适用" or rec.get("gyne_candida") != "不适用":
                errors.append(f"记录{i+1}: 男性 gyne_check/gyne_candida 都应填 不适用")
        else:
            if rec.get("gyne_check") not in ("正常", "异常"):
                errors.append(f"记录{i+1}: 女性 gyne_check 应为 正常/异常")
            if rec.get("gyne_candida") not in ("阴性", "阳性"):
                errors.append(f"记录{i+1}: 女性 gyne_candida 应为 阴性/阳性")
        for f in ("gonorrhea", "syphilis"):
            if rec.get(f) not in ("阴性", "阳性"):
                errors.append(f"记录{i+1}: {f} 应为 阴性/阳性")
        if rec.get("conclusion") not in ("合格", "不合格"):
            errors.append(f"记录{i+1}: conclusion 只能是 合格/不合格")
        if rec.get("color_vision") not in ("正常", "色弱", "色盲"):
            errors.append(f"记录{i+1}: color_vision 只能是 正常/色弱/色盲")
    if "男" not in genders or "女" not in genders:
        errors.append("教师资格申请人员体检表应至少包含 1 名男性和 1 名女性")


_VALIDATORS = {
    "入职体检登记表": _validate_onboarding,
    "体检登记表": _validate_registration,
    "企业员工体检视力统计表": _validate_vision_stats,
    "幼儿园体检登记表": _validate_kindergarten_reg,
    "检验报告单": _validate_lab_report,
    "员工入职健康体检表": _validate_employee_health,
    "幼儿园儿童体检表": _validate_kindergarten_form,
    "体格检查表": _validate_physical,
    "教师资格申请人员体检表": _validate_teacher,
}


# ---------------------------------------------------------------------------
# Prompting, generation, review, repair
# ---------------------------------------------------------------------------

def _rules_for(spec: dict) -> dict:
    """Per-template prompt rules: generated profile rules win over built-in rules."""
    if spec.get("_domain_profile") and spec.get("data_rules"):
        return spec["data_rules"]
    rules = SLUG_RULES.get(spec["slug"]) or spec.get("data_rules")
    if not rules:
        raise KeyError(
            f"{spec['slug']}: 缺少业务规则配置（SLUG_RULES 或 templates.py 的 data_rules）")
    return rules


def _profile(spec: dict, rules: dict) -> tuple[str, str]:
    """Return (domain, review_focus) for generic non-domain-specific prompts."""
    domain = spec.get("domain") or rules.get("domain") or DEFAULT_DOMAIN
    review_focus = (spec.get("review_focus") or rules.get("review_focus")
                    or DEFAULT_REVIEW_FOCUS)
    return domain, review_focus


def _constraints_block(spec: dict) -> str:
    constraints = spec.get("constraints") or []
    if not constraints:
        return ""
    lines = "\n".join(f"- {json.dumps(item, ensure_ascii=False)}" for item in constraints)
    return f"\n程序硬约束（逐条校验，必须完全满足）：\n{lines}\n"


def _field_lines(spec: dict, fields: list[str], labels: dict[str, str]) -> str:
    rules = _rules_for(spec)
    overrides = rules.get("field_overrides", {})
    extra_hints = rules.get("field_hints", {})
    use_global = not (spec.get("auto_domain") or spec.get("_domain_profile"))
    lines = []
    for key in fields:
        hint = overrides.get(key) or extra_hints.get(key)
        if not hint and use_global:
            hint = FIELD_HINTS.get(key)
        if not hint:
            label = labels.get(key, key)
            hint = f"{label}，按字段实际含义填写合理值"
        label = labels.get(key, key)
        lines.append(f"- {key}（{label}）：{hint}")
    return "\n".join(lines)


def _generation_prompt(spec: dict, fields: list[str], labels: dict[str, str]) -> str:
    rules = _rules_for(spec)
    domain, _review_focus = _profile(spec, rules)
    count = spec["record_count"]
    return (
        f"你是{domain}领域的数据构造器。请为中文模板生成合理、自然、字段自洽的合成数据。\n"
        "你只返回 JSON，不要输出 markdown、解释或注释。输出必须是如下形状的对象：\n"
        '{"records": [ { ... }, ... ]}\n'
        f"records 必须正好有 {count} 条记录。\n\n"
        f"模板：{spec['title']}（{spec['slug']}）\n"
        "每条记录必须包含以下字段（键名完全一致）：\n"
        f"{_field_lines(spec, fields, labels)}\n\n"
        "场景与业务规则：\n"
        f"{rules['scenario']}\n"
        f"{rules['rules']}\n"
        f"{_constraints_block(spec)}\n"
        "通用要求：\n"
        "- 所有人物、机构、号码等实体信息均虚构，不得使用真实可查的个人信息。\n"
        "- 同一模板内姓名、证件号、手机号等标识字段不得重复。\n"
        "- 严格遵循字段定义与业务规则中的枚举、格式、范围和场景覆盖要求。\n"
        "- 数值字段用数字，日期用指定格式；字符串取规则允许的枚举值；除规则允许的空字符串外不得为空。\n"
        "- 各字段之间必须语义一致，不要出现逻辑矛盾。\n"
        "请直接输出完整 JSON。"
    )


def _repair_prompt(spec: dict, fields: list[str], labels: dict[str, str],
                   previous: dict, errors: list[str], attempt: int) -> str:
    rules = _rules_for(spec)
    err_text = "\n".join(f"- {e}" for e in errors[:40])
    return (
        f"你是数据修复器。上次为模板《{spec['title']}》生成的记录未通过校验，请修复后重新输出完整 JSON。\n"
        f"只返回 JSON 对象 {{\"records\": [...]}}，records 必须正好 {spec['record_count']} 条，不要 markdown 或其他文字。\n\n"
        "字段定义（键名必须完全一致）：\n"
        f"{_field_lines(spec, fields, labels)}\n\n"
        "场景与业务规则：\n"
        f"{rules['scenario']}\n"
        f"{rules['rules']}\n"
        f"{_constraints_block(spec)}\n"
        f"校验失败原因（第 {attempt} 次修复）：\n{err_text}\n\n"
        "上一次的完整记录：\n"
        f"```json\n{json.dumps(previous, ensure_ascii=False)}\n```\n\n"
        "请逐条修复上述错误，保持未出错字段的合理取值，输出完整的新 JSON。"
    )


def _review_prompt(spec: dict, records: list) -> str:
    rules = _rules_for(spec)
    domain, review_focus = _profile(spec, rules)
    return (
        f"你是独立的{domain}数据质量审查员。这组记录已经通过程序化硬校验（字段/公式/格式）。\n"
        "请只审查程序难以覆盖的语义合理性与真实性风险，重点关注：\n"
        f"- {review_focus}；\n"
        "- 是否自然、是否像占位符或真实可查个人信息；\n"
        "- 是否满足场景覆盖要求。\n"
        "只依据下面的字段、场景与业务规则审查；不要要求模板中不存在的字段，也不要质疑业务规则明确允许的表示法。\n"
        f"模板：{spec['title']}（{spec['slug']}）\n"
        f"场景要求：{rules['scenario']}\n"
        f"业务规则：\n{rules['rules']}\n"
        f"\n记录：\n```json\n{json.dumps(records, ensure_ascii=False)}\n```\n\n"
        "只返回 JSON：\n"
        '{"verdict": "pass" 或 "issues", "issues": [{"record": 1, "field": "字段名或空", "issue": "问题"}]}\n'
        "只有确实存在明显不合理的问题时才给 verdict=issues；没有问题返回 verdict=pass 和空数组。"
    )


def _call_llm(prompt: str, cfg: dict, temperature: float, kind: str, calls: list) -> str:
    local = copy.deepcopy(cfg)
    local.setdefault("llm", {})["temperature"] = temperature
    result = atf_llm.chat(prompt, local, return_metadata=True)
    text = result.text
    calls.append({
        "kind": kind, "prompt_chars": len(prompt), "response_chars": len(text or ""),
        "finish_reason": getattr(result, "finish_reason", ""),
        "usage": getattr(result, "usage", None),
    })
    return text


def _parse_json_records(text: str) -> tuple[dict | None, str]:
    parsed = atf_llm.robust_json_parse(text)
    if not isinstance(parsed, dict) or not isinstance(parsed.get("records"), list):
        return None, "模型输出必须是包含 records 数组的 JSON 对象"
    return parsed, ""


def _derive_records(spec: dict, records: list[dict]) -> list[dict]:
    slug = spec["slug"]
    derived = []
    for rec in records:
        item = dict(rec)
        if slug == "企业员工体检视力统计表":
            try:
                v = _parse_vision(item.get("vision"))
            except ValueError:
                v = 5.0
            tick = {
                "tick_le45": "√" if v < 4.7 else "",
                "tick_47": "√" if abs(v - 4.7) < 1e-9 else "",
                "tick_48": "√" if abs(v - 4.8) < 1e-9 else "",
                "tick_49": "√" if abs(v - 4.9) < 1e-9 else "",
                "tick_5": "√" if abs(v - 5.0) < 1e-9 else "",
                "tick_51": "√" if abs(v - 5.1) < 1e-9 else "",
                "tick_52": "√" if abs(v - 5.2) < 1e-9 else "",
                "tick_53": "√" if abs(v - 5.3) < 1e-9 else "",
            }
            item.update(tick)
        derived.append(item)
    return derived


def generate_records(spec: dict, fields: list[str], labels: dict[str, str],
                     out_dir: Path, *, refresh: bool = False, auto_domain: bool = False,
                     template_context: dict | None = None) -> tuple[list[dict], dict]:
    """Return validated records for one template; reuse frozen cache unless refresh."""
    cache_path = out_dir / "records.json"
    slug = spec["slug"]
    if cache_path.exists() and not refresh:
        cached = json.loads(cache_path.read_text(encoding="utf-8"))
        if cached.get("schema") != RECORDS_SCHEMA or cached.get("slug") != slug:
            raise RuntimeError(f"{cache_path} 格式不匹配，请使用 --refresh-llm 重新生成")
        cached_profile = cached.get("domain_profile")
        if not (auto_domain and not isinstance(cached_profile, dict)):
            if isinstance(cached_profile, dict):
                domain_adapter.merge_profile(spec, cached_profile)
            records = cached.get("records")
            errors = validate_records(spec, fields, records)
            if errors:
                raise RuntimeError(f"{cache_path} 未通过校验，请使用 --refresh-llm 重新生成：\n" + "\n".join(errors[:10]))
            return records, cached

    cfg = atf_llm.load_config()
    llm_cfg = cfg.get("llm") or {}
    if not llm_cfg.get("configured"):
        raise RuntimeError("LLM 未配置（缺 base_url/model），无法生成数据")
    model = llm_cfg.get("model") or ""
    profile = None
    existing_rules = SLUG_RULES.get(slug) or spec.get("data_rules")
    if auto_domain or not existing_rules:
        ctx = template_context if template_context is not None else spec.get("template_context")
        profile = domain_adapter.analyze_template(
            spec, fields, labels, out_dir, refresh=refresh,
            template_context=ctx, cfg=cfg)
        domain_adapter.merge_profile(spec, profile)
    calls: list[dict] = []
    errors: list[str] = []
    records: list[dict] | None = None
    review: dict = {"verdict": "pass", "issues": []}
    attempts_used = 0
    initial_prompt = _generation_prompt(spec, fields, labels)
    prompt_hash = hashlib.sha256(initial_prompt.encode("utf-8")).hexdigest()

    for attempt in range(1, 4):
        attempts_used = attempt
        if attempt == 1:
            prompt = initial_prompt
            kind = "generate"
            temperature = 0.7
        else:
            prompt = _repair_prompt(spec, fields, labels, {"records": records}, errors, attempt - 1)
            kind = "repair"
            temperature = 0.4
        text = _call_llm(prompt, cfg, temperature, kind, calls)
        parsed, parse_error = _parse_json_records(text)
        if parsed is None:
            errors = [parse_error]
            continue
        records = parsed["records"]
        errors = validate_records(spec, fields, records)
        if errors:
            continue

        assert isinstance(records, list)
        review_text = _call_llm(_review_prompt(spec, records), cfg, 0.2, "review", calls)
        review_parsed = atf_llm.robust_json_parse(review_text)
        if isinstance(review_parsed, dict):
            verdict = str(review_parsed.get("verdict") or "").strip().lower()
            issues = review_parsed.get("issues") if isinstance(review_parsed.get("issues"), list) else []
            review = {"verdict": "issues" if verdict == "issues" or issues else "pass", "issues": issues}
            if review["issues"]:
                review["verdict"] = "issues"
        else:
            review = {"verdict": "pass", "issues": [], "note": "reviewer output unparsable; hard gates passed"}
        if review.get("verdict") == "pass":
            break
        review_errors = [
            f"审查问题（记录{item.get('record', '?')}，{item.get('field') or '整体'}）：{item.get('issue', '')}"
            for item in review.get("issues", []) if isinstance(item, dict)
        ] or ["独立审查发现语义问题"]
        errors = review_errors
        records = None  # force repair using previous? keep current records available
        # Restore current records for the repair prompt payload.
        records = parsed["records"]
    else:
        raise RuntimeError(
            f"{slug}: LLM 生成在 3 次尝试后仍未通过校验；最后一次错误：\n" + "\n".join(errors[:40]))

    if records is None:
        raise RuntimeError(f"{slug}: 未生成记录")
    assert isinstance(records, list)
    records = _derive_records(spec, records)
    final_errors = validate_records(spec, fields, records)
    if final_errors:
        raise RuntimeError(f"{slug}: 派生字段后校验失败：\n" + "\n".join(final_errors[:20]))
    payload = {
        "schema": RECORDS_SCHEMA,
        "prompt_version": PROMPT_VERSION,
        "slug": slug,
        "model": model,
        "base_url": llm_cfg.get("base_url", ""),
        "prompt_hash": prompt_hash,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "attempts": attempts_used,
        "calls": calls,
        "validation": {"hard": "pass", "review": review},
        "domain": spec.get("domain", ""),
        "records": records,
    }
    if profile is not None:
        payload["domain_profile"] = profile
    tmp = cache_path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(cache_path)
    return records, payload


def public_meta(payload: dict) -> dict:
    """LLM metadata for report.json (without full records)."""
    return {
        "schema": payload.get("schema"),
        "prompt_version": payload.get("prompt_version"),
        "model": payload.get("model"),
        "prompt_hash": payload.get("prompt_hash"),
        "generated_at": payload.get("generated_at"),
        "attempts": payload.get("attempts"),
        "calls": payload.get("calls"),
        "validation": payload.get("validation"),
        "domain": payload.get("domain", ""),
        "domain_profile": domain_adapter.public_profile_meta(payload.get("domain_profile")),
        "records_file": "records.json",
    }
