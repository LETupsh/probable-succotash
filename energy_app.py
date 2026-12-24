import streamlit as st

# ===================== 0.1 兼容性补丁 (修复 Python 3.14/Streamlit 报错) =====================
# 解决 streamlit-cookies-manager 内部调用已弃用/移除的 st.cache 问题
if not hasattr(st, "cache"):
    st.cache = st.cache_data

import csv
import datetime
import hashlib
import io
import math
import altair as alt
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font
import pandas as pd
from streamlit_cookies_manager import EncryptedCookieManager

HOURS_PER_YEAR = 8760
SOURCE_COLUMNS = ("PV_Unit_Output(kWh)", "Wind_Unit_Output(kWh)", "Load(kWh)")

# ===================== 用户数据库（已迁移到 Streamlit secrets，请勿在代码中硬编码密码）=====================
# 配置方法见 .streamlit/secrets.toml.example（本地）
# 或 Streamlit Cloud -> App -> Settings -> Secrets（线上）
try:
    USER_CREDENTIALS = dict(st.secrets["users"])
except Exception:
    # secrets 未配置 [users] 段时安全兜底：所有账号都无法登录（fail-closed）
    USER_CREDENTIALS = {}

# ===================== 0. 登录与 Cookie =====================
try:
    _cookie_password = st.secrets["cookie_password"]
except Exception as e:
    raise RuntimeError(
        "缺少登录配置：请在 .streamlit/secrets.toml（参考 .streamlit/secrets.toml.example）"
        "或 Streamlit Cloud 的 App -> Settings -> Secrets 中配置 cookie_password 和 [users]"
    ) from e

cookies = EncryptedCookieManager(
    prefix="energy-app/",
    password=_cookie_password
)
if not cookies.ready():
    st.stop()

def check_login():
    if cookies.get("auth_status") == "logged_in":
        return True
    st.title("新能源项目源荷储匹配分析平台 - 身份验证")
    with st.form("login_form"):
        user_input = st.text_input("账号")
        pw_input = st.text_input("密码", type="password")
        submit = st.form_submit_button("登录")
        if submit:
            if user_input in USER_CREDENTIALS and USER_CREDENTIALS[user_input] == pw_input:
                cookies["auth_status"] = "logged_in"
                cookies["current_user"] = user_input
                cookies.save()
                st.success(f"欢迎回来，{user_input}！正在进入系统...")
                st.rerun()
                return True
            else:
                st.error("账号或密码不正确，请重试")
    return False

def logout():
    current_user = cookies.get("current_user", "未知用户")
    st.sidebar.write(f"当前用户: **{current_user}**")
    if st.sidebar.button("退出登录"):
        for name in ('analysis_result', 'duration_case', 'duration_table', 'last_params', 'batch_results', 'last_source_digest'):
            st.session_state.pop(name, None)
        cookies["auth_status"] = "logged_out"
        cookies["current_user"] = ""
        cookies.save()
        st.rerun()
    # ===== 数据模板下载 =====
    st.sidebar.markdown("---")
    st.sidebar.markdown("**数据模板下载**")
    template_csv = ",".join(SOURCE_COLUMNS) + "\n"
    st.sidebar.download_button(
        label="下载逐时数据模板 (CSV)",
        data=template_csv,
        file_name="8760_数据模板.csv",
        mime="text/csv",
        width="stretch",
    )
    st.sidebar.caption("上传前请确保文件包含 8760 行逐时数据。")
    
# ===================== 1. 工具函数 =====================
def read_hourly_csv(contents, *, required_columns=()):
    with io.TextIOWrapper(io.BytesIO(contents), encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        try:
            header = next(reader, [])
            if not header or any(not name.strip() for name in header):
                raise ValueError("CSV 必须包含表头，且列名不能为空。")
            if len(header) != len(set(header)):
                raise ValueError("CSV 表头包含重复列名。")
            missing = [name for name in required_columns if name not in header]
            if missing:
                raise ValueError(f"缺少必需列：{'、'.join(missing)}。请核对模板表头和英文逗号。")
            if len(header) < 2:
                raise ValueError("请使用英文逗号分列，并提供至少两列电价。")

            rows = []
            for row in reader:
                if len(row) != len(header):
                    raise ValueError(f"CSV 第 {reader.line_num} 行有 {len(row)} 列，表头有 {len(header)} 列。")
                if len(rows) == HOURS_PER_YEAR:
                    raise ValueError(f"CSV 数据超过 {HOURS_PER_YEAR} 行（不含表头）。")
                rows.append(row)
        except UnicodeDecodeError as error:
            raise ValueError("无法读取文件编码，请另存为 UTF-8 CSV。") from error
        except csv.Error as error:
            raise ValueError(f"CSV 第 {reader.line_num} 行附近的引号或字段格式有误。") from error

    if len(rows) != HOURS_PER_YEAR:
        raise ValueError(f"CSV 必须包含 {HOURS_PER_YEAR} 行数据（不含表头），当前为 {len(rows)} 行。")
    return pd.DataFrame(rows, columns=header)


def read_hourly_numbers(frame, columns):
    arrays = []
    negative_entries = []
    for name in columns:
        values = pd.to_numeric(frame[name], errors="coerce").to_numpy(dtype=float)
        invalid = np.flatnonzero(~np.isfinite(values))
        if invalid.size:
            raise ValueError(f"第 {invalid[0] + 1} 条数据的「{name}」必须是有限数字，不能为空（不含表头）。")
        negative_rows = np.flatnonzero(values < 0)
        if negative_rows.size:
            negative_entries.append(f"「{name}」有 {negative_rows.size} 条，首条为第 {negative_rows[0] + 1} 条数据")
        arrays.append(values)
    return tuple(arrays), negative_entries


def generate_8760_month_array():
    days_in_month = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    hours_in_month = [d * 24 for d in days_in_month]
    month_array = np.zeros(8760, dtype=int)
    current_hour_index = 0
    for month in range(1, 13):
        num_hours = hours_in_month[month - 1]
        if current_hour_index + num_hours > 8760:
            num_hours = 8760 - current_hour_index
        month_array[current_hour_index:current_hour_index + num_hours] = month
        current_hour_index += num_hours
    return month_array

# ===================== 2. 核心计算 =====================
def calculate_single_case(
    pv_unit_data, wind_unit_data, load_data,
    pv_capacity_1mw, wind_capacity_1mw,
    storage_power_mw, storage_duration_h,
    storage_efficiency_p3, discharge_depth_p2,
    peak_valley_map, prices, month_8760_array,
    discharge_allowed, return_hourly=False,
    hourly_self_prices=None, hourly_on_grid_prices=None, pv_ac_mw=None
):
    # 光伏单位曲线按 1 MWp 归一化。仅在启用容配比换算时对逐小时输出作交流侧限幅。
    pv_generation = pv_unit_data * pv_capacity_1mw
    if pv_ac_mw is not None:
        pv_generation = np.minimum(pv_generation, pv_ac_mw * 1000.0)
    wind_generation = wind_unit_data * wind_capacity_1mw
    generation_data = pv_generation + wind_generation

    storage_capacity_max_kwh = storage_power_mw * storage_duration_h * 1000
    max_charge_power_kwh = storage_power_mw * 1000
    max_discharge_power_kwh = storage_power_mw * 1000
    storage_efficiency_single = math.sqrt(storage_efficiency_p3)
    storage_capacity_arr = np.zeros(8760)

    total_consumption_sum = 0.0
    total_on_grid_sum = 0.0
    total_charge_loss = 0.0
    total_discharge_loss = 0.0
    total_discharge_energy = 0.0

    time_period_stats = {
        '尖峰': {'consumption': 0.0, 'on_grid': 0.0, 'consumption_cost_sum': 0.0, 'on_grid_cost_sum': 0.0},
        '峰':   {'consumption': 0.0, 'on_grid': 0.0, 'consumption_cost_sum': 0.0, 'on_grid_cost_sum': 0.0},
        '平':   {'consumption': 0.0, 'on_grid': 0.0, 'consumption_cost_sum': 0.0, 'on_grid_cost_sum': 0.0},
        '谷':   {'consumption': 0.0, 'on_grid': 0.0, 'consumption_cost_sum': 0.0, 'on_grid_cost_sum': 0.0},
        '深谷': {'consumption': 0.0, 'on_grid': 0.0, 'consumption_cost_sum': 0.0, 'on_grid_cost_sum': 0.0}
    }

    if return_hourly:
        hourly_pv_gen = np.zeros(8760)
        hourly_wind_gen = np.zeros(8760)
        hourly_generation = np.zeros(8760)
        hourly_load = np.zeros(8760)
        hourly_charge_in = np.zeros(8760)
        hourly_charge_source = np.zeros(8760)
        hourly_discharge_req = np.zeros(8760)
        hourly_discharge_out = np.zeros(8760)
        hourly_soc = np.zeros(8760)
        hourly_consumption = np.zeros(8760)
        hourly_on_grid = np.zeros(8760)
        hourly_period = ['平'] * 8760
        hourly_charge_loss = np.zeros(8760)
        hourly_discharge_loss = np.zeros(8760)

    max_export = 0.0
    use_hourly_prices = (hourly_self_prices is not None) and (hourly_on_grid_prices is not None)

    for i in range(8760):
        current_generation = generation_data[i]
        current_load = load_data[i]
        previous_storage_capacity = storage_capacity_arr[i - 1] if i > 0 else 0.0
        hour_of_day = i % 24
        month = month_8760_array[i]
        current_period_type = peak_valley_map.get(f"{hour_of_day}_{month}", '平')

        # 充电
        storage_charge_in_i = 0.0
        storage_charge_source = 0.0
        on_grid_i = 0.0
        if current_generation > current_load:
            available_from_generation = current_generation - current_load
            remaining_storage_capacity = storage_capacity_max_kwh - previous_storage_capacity
            charge_effective = available_from_generation * storage_efficiency_single
            max_storage_charge = max_charge_power_kwh * storage_efficiency_single
            storage_charge_in_i = min(charge_effective, remaining_storage_capacity,
                                      max_storage_charge / storage_efficiency_single)
            storage_charge_in_i = max(0, storage_charge_in_i)
            storage_charge_source = storage_charge_in_i / storage_efficiency_single
            total_charge_loss += (storage_charge_source - storage_charge_in_i)
            on_grid_i = max(0, available_from_generation - storage_charge_source)

        # 放电（自动检测小时制/时段制）
        storage_required_discharge_i = 0.0
        storage_discharge_out_i = 0.0
        _first_dk = next(iter(discharge_allowed), None) if discharge_allowed else None
        _is_hourly = isinstance(_first_dk, int) if _first_dk is not None else False
        allow_discharge = discharge_allowed.get(hour_of_day, False) if _is_hourly else discharge_allowed.get(current_period_type, False)
        if current_load > current_generation and allow_discharge:
            load_gap = current_load - current_generation
            min_storage_capacity = storage_capacity_max_kwh * (1 - discharge_depth_p2)
            max_discharge_from_current_storage = max(0, previous_storage_capacity - min_storage_capacity)
            required_discharge_for_load = load_gap / storage_efficiency_single
            storage_required_discharge_i = min(max_discharge_from_current_storage,
                                               required_discharge_for_load,
                                               max_discharge_power_kwh)
            storage_required_discharge_i = max(0, storage_required_discharge_i)
            storage_discharge_out_i = storage_required_discharge_i * storage_efficiency_single
            total_discharge_loss += (storage_required_discharge_i - storage_discharge_out_i)
            total_discharge_energy += storage_required_discharge_i

        storage_capacity_i = previous_storage_capacity + storage_charge_in_i - storage_required_discharge_i
        storage_capacity_arr[i] = max(0, min(storage_capacity_i, storage_capacity_max_kwh))

        total_available = current_generation + storage_discharge_out_i
        consumption_i = min(total_available, current_load)
        total_consumption_sum += consumption_i

        if current_generation <= current_load and total_available > current_load:
            on_grid_i += (total_available - current_load)
        total_on_grid_sum += on_grid_i
        max_export = max(max_export, on_grid_i)

        if return_hourly:
            hourly_pv_gen[i] = pv_generation[i]
            hourly_wind_gen[i] = wind_generation[i]
            hourly_generation[i] = current_generation
            hourly_load[i] = current_load
            hourly_charge_in[i] = storage_charge_in_i
            hourly_charge_source[i] = storage_charge_source
            hourly_discharge_req[i] = storage_required_discharge_i
            hourly_discharge_out[i] = storage_discharge_out_i
            hourly_soc[i] = storage_capacity_arr[i]
            hourly_consumption[i] = consumption_i
            hourly_on_grid[i] = on_grid_i
            hourly_period[i] = current_period_type
            hourly_charge_loss[i] = storage_charge_source - storage_charge_in_i
            hourly_discharge_loss[i] = storage_required_discharge_i - storage_discharge_out_i

        if use_hourly_prices:
            self_price_i = float(hourly_self_prices[i])
            on_grid_price_i = float(hourly_on_grid_prices[i])
        else:
            self_price_i = prices[current_period_type]['self']
            on_grid_price_i = prices[current_period_type]['on_grid']

        if current_period_type in time_period_stats:
            s = time_period_stats[current_period_type]
            s['consumption'] += consumption_i
            s['on_grid'] += on_grid_i
            s['consumption_cost_sum'] += consumption_i * self_price_i
            s['on_grid_cost_sum'] += on_grid_i * on_grid_price_i

    total_pv_gen = np.sum(pv_generation)
    total_wind_gen = np.sum(wind_generation)
    total_curtailment_sum = total_charge_loss + total_discharge_loss + storage_capacity_arr[-1]
    total_generation_sum = total_pv_gen + total_wind_gen
    total_consumption_cost = sum(s['consumption_cost_sum'] for s in time_period_stats.values())
    total_on_grid_cost = sum(s['on_grid_cost_sum'] for s in time_period_stats.values())
    weighted_self_price = total_consumption_cost / total_consumption_sum if total_consumption_sum > 0 else 0.0
    weighted_on_grid_price = total_on_grid_cost / total_on_grid_sum if total_on_grid_sum > 0 else 0.0
    total_revenue = total_consumption_cost + total_on_grid_cost + (total_curtailment_sum * prices['Curtailment'])
    integrated_price = total_revenue / total_generation_sum if total_generation_sum > 0 else 0.0
    equivalent_cycles = total_discharge_energy / storage_capacity_max_kwh if storage_capacity_max_kwh > 0 else 0.0
    pv_hours = total_pv_gen / (pv_capacity_1mw * 1000) if pv_capacity_1mw > 0 else 0.0
    wind_hours = total_wind_gen / (wind_capacity_1mw * 1000) if wind_capacity_1mw > 0 else 0.0

    result = {
        "max_export": max_export, "loss": total_charge_loss + total_discharge_loss,
        "final_soc": storage_capacity_arr[-1],
        "total_generation_sum": total_generation_sum,
        "total_pv_generation": total_pv_gen,
        "total_wind_generation": total_wind_gen,
        "pv_hours": pv_hours,
        "wind_hours": wind_hours,
        "total_consumption_sum": total_consumption_sum,
        "total_on_grid_sum": total_on_grid_sum,
        "total_curtailment_sum": total_curtailment_sum,
        "weighted_self_price": weighted_self_price,
        "weighted_on_grid_price": weighted_on_grid_price,
        "integrated_price": integrated_price,
        "storage_equivalent_cycles": equivalent_cycles,
        "time_period_stats": time_period_stats
    }
    if return_hourly:
        result["hourly_data"] = {
            "hour": np.arange(8760),
            "month": month_8760_array,
            "hour_of_day": np.arange(8760) % 24,
            "period_type": hourly_period,
            "pv_generation_kwh": hourly_pv_gen,
            "wind_generation_kwh": hourly_wind_gen,
            "total_generation_kwh": hourly_generation,
            "load_kwh": hourly_load,
            "charge_source_kwh": hourly_charge_source,
            "charge_into_storage_kwh": hourly_charge_in,
            "charge_loss_kwh": hourly_charge_loss,
            "discharge_required_kwh": hourly_discharge_req,
            "discharge_out_kwh": hourly_discharge_out,
            "discharge_loss_kwh": hourly_discharge_loss,
            "storage_soc_kwh": hourly_soc,
            "consumption_kwh": hourly_consumption,
            "on_grid_kwh": hourly_on_grid,
        }
    return result

def perform_batch_calculation(pv_unit_data, wind_unit_data, load_data, params, month_8760_array):
    batch_results = []
    total_load_sum = np.sum(load_data)
    ratio = params.get("pv_ratio", 1.0)
    if not math.isfinite(ratio) or ratio <= 0:
        raise ValueError("光伏容配比须为正数")
    for index, (current_pv, current_wind, current_power, current_duration) in enumerate(params["cases"], 1):
        res = calculate_single_case(
            pv_unit_data, wind_unit_data, load_data,
            current_pv * ratio, current_wind, current_power, current_duration,
            params['efficiency'], params['depth'],
            params['peak_valley_map'], params['prices'],
            month_8760_array, params['discharge_allowed'],
            hourly_self_prices=params.get('hourly_self_prices'),
            hourly_on_grid_prices=params.get('hourly_on_grid_prices'),
            pv_ac_mw=current_pv if ratio != 1 else None
        )
        batch_results.append({
            "光伏交流侧容量 (MW)": current_pv,
            "风电容量 (MW)": current_wind,
            "光伏直流侧利用小时数 (h)": res["pv_hours"],
            "风电利用小时数 (h)": res["wind_hours"],
            "储能功率 (MW)": current_power,
            "储能时长 (h)": current_duration,
            "储能容量 (MWh)": current_power * current_duration,
            "加权自用电价": res["weighted_self_price"],
            "加权上网电价": res["weighted_on_grid_price"],
            "综合电价": res["integrated_price"],
            "总发电量 (kWh)": res["total_generation_sum"],
            "总消纳电量 (kWh)": res["total_consumption_sum"],
            "总上网电量 (kWh)": res["total_on_grid_sum"],
            "总折损电量 (kWh)": res["total_curtailment_sum"],
            "自用比例 (%)": (res["total_consumption_sum"] / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "绿电占用电比例 (%)": (res["total_consumption_sum"] / total_load_sum * 100) if total_load_sum > 0 else 0.0,
            "尖峰消纳 (%)": (res["time_period_stats"]["尖峰"]["consumption"] / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "峰消纳 (%)":   (res["time_period_stats"]["峰"]["consumption"]   / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "平消纳 (%)":   (res["time_period_stats"]["平"]["consumption"]   / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "谷消纳 (%)":   (res["time_period_stats"]["谷"]["consumption"]   / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "深谷消纳 (%)": (res["time_period_stats"]["深谷"]["consumption"] / res["total_generation_sum"] * 100) if res["total_generation_sum"] > 0 else 0.0,
            "储能等效循环次数": res["storage_equivalent_cycles"]
        })
        total = current_pv + current_wind
        bases = {"按新能源总装机比例": total, "按光伏装机比例": current_pv, "按风电装机比例": current_wind}
        basis = bases.get(params["mode"], total)
        batch_results[-1].update({
            "方案编号": index,
            "光伏容配比": ratio,
            "光伏直流侧容量 (MWp)": current_pv * ratio,
            "新能源交流侧总装机 (MW)": total,
            "光伏交流侧利用小时数 (h)": res["total_pv_generation"] / (current_pv * 1000) if current_pv else 0.,
            "交流侧配储比例 (%)": round(100*current_power/total,8) if total else None,
            "设定配储比例 (%)": round(100*current_power/basis,8) if basis else (0. if current_power == 0 else None),
            "年购电量 (万 kWh)": (total_load_sum-res["total_consumption_sum"])/10000,
            "年上网电量 (万 kWh)": res["total_on_grid_sum"]/10000,
            "最大小时平均上网功率 (MW)": res["max_export"]/1000,
            "充放电损耗 (kWh)": res["loss"], "期末储能电量 (kWh)": res["final_soc"]
        })
        if index % 10 == 0 and params.get("progress"):
            params["progress"].progress(index/len(params["cases"]), text=f"已计算 {index} / {len(params['cases'])} 个方案")
    return batch_results

# ===================== 3. Excel 导出 =====================
def write_batch_results_to_excel(results, params):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "批量计算汇总"
    headers = [
        "序号", "光伏交流侧容量 (MW)", "风电容量 (MW)", "光伏直流侧利用小时数 (h)", "风电利用小时数 (h)",
        "储能功率 (MW)", "储能时长 (h)", "储能容量 (MWh)",
        "加权自用电价", "加权上网电价", "综合电价",
        "总发电量 (kWh)", "消纳总电量 (kWh)", "上网总电量 (kWh)", "折损总电量 (kWh)",
        "自用比例 (%)", "绿电占用电比例 (%)",
        "储能等效循环次数"
    ]
    extra = ["交流侧配储比例 (%)","设定配储比例 (%)","年购电量 (万 kWh)","年上网电量 (万 kWh)",
             "最大小时平均上网功率 (MW)","充放电损耗 (kWh)","期末储能电量 (kWh)","配置方式",
             "光伏容配比","光伏直流侧容量 (MWp)","新能源交流侧总装机 (MW)","光伏交流侧利用小时数 (h)"]
    headers[14] = "充放电损耗与期末储能电量合计 (kWh)"
    headers.extend(extra)
    sheet.freeze_panes = "B2"
    sheet.append(headers)
    for col_idx, header in enumerate(headers, 1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(18, len(header)*2+2)
    for row_idx, result in enumerate(results, 2):
        sheet.cell(row=row_idx, column=1, value=row_idx - 1)
        sheet.cell(row=row_idx, column=2, value=result['光伏交流侧容量 (MW)'])
        sheet.cell(row=row_idx, column=3, value=result['风电容量 (MW)'])
        sheet.cell(row=row_idx, column=4, value=round(result['光伏直流侧利用小时数 (h)'], 3))
        sheet.cell(row=row_idx, column=5, value=round(result['风电利用小时数 (h)'], 3))
        sheet.cell(row=row_idx, column=6, value=result['储能功率 (MW)'])
        sheet.cell(row=row_idx, column=7, value=result['储能时长 (h)'])
        sheet.cell(row=row_idx, column=8, value=result['储能容量 (MWh)'])
        sheet.cell(row=row_idx, column=9, value=round(result['加权自用电价'], 4))
        sheet.cell(row=row_idx, column=10, value=round(result['加权上网电价'], 4))
        sheet.cell(row=row_idx, column=11, value=round(result['综合电价'], 4))
        sheet.cell(row=row_idx, column=12, value=round(result['总发电量 (kWh)'], 6))
        sheet.cell(row=row_idx, column=13, value=round(result['总消纳电量 (kWh)'], 6))
        sheet.cell(row=row_idx, column=14, value=round(result['总上网电量 (kWh)'], 6))
        sheet.cell(row=row_idx, column=15, value=round(result['总折损电量 (kWh)'], 6))
        sheet.cell(row=row_idx, column=16, value=round(result['自用比例 (%)'], 2))
        sheet.cell(row=row_idx, column=17, value=round(result['绿电占用电比例 (%)'], 2))
        sheet.cell(row=row_idx, column=18, value=round(result['储能等效循环次数'], 2))
        for col, name in enumerate(extra,19):
            sheet.cell(row_idx,col,params["mode"] if name=="配置方式" else result[name])
    excel_stream = io.BytesIO()
    workbook.save(excel_stream)
    excel_stream.seek(0)
    return excel_stream

def write_hourly_data_to_excel(hourly_data, scheme_info):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "8760逐时过程量"
    summary_headers = [
        "光伏交流侧容量 (MW)", "风电容量 (MW)", "储能功率 (MW)", "储能时长 (h)",
        "储能容量 (MWh)", "综合电价", "总发电量 (kWh)", "总消纳电量 (kWh)",
        "总上网电量 (kWh)", "充放电损耗与期末储能电量合计 (kWh)", "自用比例 (%)", "绿电占用电比例 (%)"
    ]
    pv_fields = ["光伏容配比","光伏直流侧容量 (MWp)","新能源交流侧总装机 (MW)"]
    summary_headers.extend(pv_fields)
    for col_idx, header in enumerate(summary_headers, 1):
        cell = sheet.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True, size=10)
        cell.alignment = Alignment(horizontal="center")
    summary_values = [
        scheme_info.get('光伏交流侧容量 (MW)', ''), scheme_info.get('风电容量 (MW)', ''),
        scheme_info.get('储能功率 (MW)', ''), scheme_info.get('储能时长 (h)', ''),
        scheme_info.get('储能容量 (MWh)', ''), round(scheme_info.get('综合电价', 0), 4),
        round(scheme_info.get('总发电量 (kWh)', 0), 2), round(scheme_info.get('总消纳电量 (kWh)', 0), 2),
        round(scheme_info.get('总上网电量 (kWh)', 0), 2), round(scheme_info.get('总折损电量 (kWh)', 0), 2),
        round(scheme_info.get('自用比例 (%)', 0), 2), round(scheme_info.get('绿电占用电比例 (%)', 0), 2),
    ]
    summary_values.extend(scheme_info[k] for k in pv_fields)
    for col_idx, val in enumerate(summary_values, 1):
        cell = sheet.cell(row=2, column=col_idx, value=val)
        cell.alignment = Alignment(horizontal="center")
    start_row = 4
    hourly_headers = [
        "小时序号", "月份", "日内小时", "时段类型",
        "光伏发电量 (kWh)", "风电发电量 (kWh)", "总发电量 (kWh)", "用电量 (kWh)",
        "充电输入电量 (kWh)", "实际充入电量 (kWh)", "充电损耗 (kWh)",
        "电池侧放电量 (kWh)", "负荷侧放电量 (kWh)", "放电损耗 (kWh)",
        "小时末储能电量 (kWh)", "消纳量 (kWh)", "上网电量 (kWh)"
    ]
    for col_idx, header in enumerate(hourly_headers, 1):
        cell = sheet.cell(row=start_row, column=col_idx, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(22, len(header)*2+2, len(summary_headers[col_idx-1])*2+2 if col_idx<=len(summary_headers) else 0)
    n = len(hourly_data["hour"])
    for i in range(n):
        row = start_row + 1 + i
        sheet.cell(row=row, column=1, value=i + 1)
        sheet.cell(row=row, column=2, value=int(hourly_data["month"][i]))
        sheet.cell(row=row, column=3, value=int(hourly_data["hour_of_day"][i]))
        sheet.cell(row=row, column=4, value=str(hourly_data["period_type"][i]))
        sheet.cell(row=row, column=5, value=round(float(hourly_data["pv_generation_kwh"][i]), 4))
        sheet.cell(row=row, column=6, value=round(float(hourly_data["wind_generation_kwh"][i]), 4))
        sheet.cell(row=row, column=7, value=round(float(hourly_data["total_generation_kwh"][i]), 4))
        sheet.cell(row=row, column=8, value=round(float(hourly_data["load_kwh"][i]), 4))
        sheet.cell(row=row, column=9, value=round(float(hourly_data["charge_source_kwh"][i]), 4))
        sheet.cell(row=row, column=10, value=round(float(hourly_data["charge_into_storage_kwh"][i]), 4))
        sheet.cell(row=row, column=11, value=round(float(hourly_data["charge_loss_kwh"][i]), 4))
        sheet.cell(row=row, column=12, value=round(float(hourly_data["discharge_required_kwh"][i]), 4))
        sheet.cell(row=row, column=13, value=round(float(hourly_data["discharge_out_kwh"][i]), 4))
        sheet.cell(row=row, column=14, value=round(float(hourly_data["discharge_loss_kwh"][i]), 4))
        sheet.cell(row=row, column=15, value=round(float(hourly_data["storage_soc_kwh"][i]), 4))
        sheet.cell(row=row, column=16, value=round(float(hourly_data["consumption_kwh"][i]), 4))
        sheet.cell(row=row, column=17, value=round(float(hourly_data["on_grid_kwh"][i]), 4))
    sheet.freeze_panes = f"A{start_row + 1}"
    excel_stream = io.BytesIO()
    workbook.save(excel_stream)
    excel_stream.seek(0)
    return excel_stream

# ===================== 4. 辅助函数与 UI 组件 =====================
def init_session_state():
    if 'monthly_config_data' not in st.session_state:
        st.session_state.monthly_config_data = {
            m: {'尖峰': '19-21', '峰': '12-14, 17-18, 22-23', '平': '7-11, 15-16', '谷': '0-5', '深谷': '6-6'}
            for m in range(1, 13)
        }
    if 'batch_results' not in st.session_state:
        st.session_state.batch_results = []
    if 'discharge_allowed' not in st.session_state:
        st.session_state.discharge_allowed = {'尖峰': True, '峰': True, '平': True, '谷': True, '深谷': True}
    if 'csv_discharge_str' not in st.session_state:
        st.session_state.csv_discharge_str = '0-23'

def parse_time_slot_input(s):
    try:
        slots = []
        for part in s.replace(' ', '').split(','):
            if not part: continue
            start, end = map(int, part.split('-'))
            slots.append((start, end))
        return slots
    except:
        return None

def parse_batch_input(raw):
    """单值或起点、终点、步长。生成数组前校验规模，避免误输入导致内存耗尽。"""
    values = [float(s.strip()) for s in raw.replace("，", ",").split(",")]
    if not all(math.isfinite(v) and 0 <= v <= 1e9 for v in values):
        raise ValueError("参数应为有限的非负数")
    if len(values) == 1:
        return values
    if len(values) != 3:
        raise ValueError("请输入单值，或起点,终点,步长")
    lo, hi, step = values
    if hi < lo or step <= 0 or (hi-lo)/step > 10000:
        raise ValueError("请检查起止顺序及步长，每个范围最多 10001 个值")
    return [round(lo+i*step, 9) for i in range(math.floor((hi-lo)/step + 1e-9)+1)]


def make_cases(linked, mode, x, y, z, d, baseline):
    if linked and max(y) > 100:
        raise ValueError("风电占比不能超过 100%")
    if mode == "固定储能容量" and min(d) <= 0:
        raise ValueError("固定容量时，储能时长需大于零。无储能请勾选基准方案。")
    if len(x)*len(y)*len(z)*len(d) > 100000:
        raise ValueError("组合过多，请分批计算或增加步长。")
    cases = {}
    for a in x:
        for b in y:
            wind = a*b/100 if linked else b
            pv = a-wind if linked else a
            bases = {"按新能源总装机比例": pv+wind, "按光伏装机比例": pv, "按风电装机比例": wind}
            for value in z:
                for hours in d:
                    if mode == "不配置储能":
                        power = 0.
                    elif mode == "固定储能容量":
                        power = value/hours
                    elif mode == "固定功率":
                        power = value
                    else:
                        power = bases[mode]*value/100
                    config = (pv, wind, power, hours) if power*hours > 0 else (pv, wind, 0., 0.)
                    cases[tuple(round(n, 10) for n in config)] = None
            if baseline:
                cases[(round(pv, 10), round(wind, 10), 0., 0.)] = None
    return list(cases)


def scenario_inputs():
    st.caption("可输入单个数值，也可按“起始值,结束值,步长”设置范围。例如 10,30,5 对应 10、15、20、25、30。")
    a, b = st.columns(2)
    linked = a.selectbox("风光配置方式", ["风光独立设置", "固定总装机，调整风光比例"]) != "风光独立设置"
    mode = b.selectbox("储能配置方式", ["固定功率", "按新能源总装机比例", "按光伏装机比例",
                                     "按风电装机比例", "固定储能容量", "不配置储能"])
    a,b,r,c,d = st.columns([1.35,1.05,1.05,1.1,1.05])
    ratio = r.number_input("光伏容配比", min_value=0.001, value=1.0, step=0.05, format="%.3f",
                           help="光伏组件直流侧容量（MWp）与光伏交流侧容量（MW）之比。按交流侧每 MW 归一化的出力曲线如已含容配比影响，请保持 1.000。")
    fields = {}
    if linked:
        fields["新能源交流侧总装机 (MW)"] = a.text_input("新能源交流侧总装机 (MW)", "15")
        fields["风电占比 (%)"] = b.text_input("风电占比 (%)", "0,50,25")
    else:
        fields["光伏交流侧容量 (MW)"] = a.text_input("光伏交流侧容量 (MW)", "5")
        fields["风电容量 (MW)"] = b.text_input("风电容量 (MW)", "2")
    none = mode == "不配置储能"
    name, default = {"固定功率": ("储能功率 (MW)", "2,4,1"),
                     "固定储能容量": ("储能容量 (MWh)", "6"),
                     "不配置储能": ("储能功率 (MW)", "0")}.get(mode, ("配储比例 (%)", "10,30,5"))
    fields[name] = c.text_input(name, default, disabled=none, key="size_"+mode)
    fields["储能时长 (h)"] = d.text_input("储能时长 (h)", "0" if none else "1,4,1", disabled=none)
    st.caption("风光装机及配储比例均按交流侧计算。光伏直流侧容量（MWp）＝光伏交流侧容量（MW）× 容配比。")
    if ratio != 1:
        st.caption("光伏出力按每 MWp 的逐时电量折算，每小时发电量受交流侧容量限制。若输入曲线已按每 MW 交流容量折算，请勿重复换算。")
    baseline = st.checkbox("同时计算无储能基准方案", value=True, disabled=none)
    args = []
    for label, raw in fields.items():
        try:
            args.append(parse_batch_input(raw))
        except ValueError as exc:
            st.error(f"{label} 输入有误，请检查数值、起止顺序和步长。" if "float" in str(exc) else f"{label}：{exc}")
            return [], mode, ratio
    try:
        cases = make_cases(linked, mode, *args, baseline)
    except ValueError as exc:
        st.error(str(exc))
        return [], mode, ratio
    pv, wind, power, hours = cases[0]
    count = len({case[:2] for case in cases})
    st.caption(f"{count} 组风光装机组合，合并重复配置后共 {len(cases)} 个方案。首个方案为光伏交流侧 {pv:g} MW、直流侧 {pv*ratio:g} MWp，风电 {wind:g} MW，"
               f"储能 {power:g} MW × {hours:g} h = {power*hours:g} MWh。")
    return cases, mode, ratio


def get_final_map():
    final_map = {}
    for month in range(1, 13):
        h_map = {h: '平' for h in range(24)}
        for period in ['深谷', '谷', '平', '峰', '尖峰']:
            slots = parse_time_slot_input(st.session_state.monthly_config_data[month][period])
            if slots:
                for s, e in slots:
                    hrs = range(s, e+1) if s <= e else list(range(s, 24)) + list(range(0, e+1))
                    for h in hrs:
                        h_map[h] = period
        for h, p in h_map.items():
            final_map[f"{h}_{month}"] = p
    return final_map

def color_time_periods(val):
    color_map = {
        '尖峰': 'background-color: #ff6347; color: white',
        '峰':   'background-color: #ffd700; color: black',
        '平':   'background-color: #90ee90; color: black',
        '谷':   'background-color: #add8e6; color: black',
        '深谷': 'background-color: #4682b4; color: white',
    }
    return color_map.get(val, '')

# ===================== 5. 主 UI =====================
# ===================== 典型日分析与方案对比 =====================
def hourly_case(inputs, scheme, params, duration):
    return calculate_single_case(
        *inputs, scheme["光伏直流侧容量 (MWp)"], scheme["风电容量 (MW)"],
        scheme["储能功率 (MW)"], duration,
        params["efficiency"], params["depth"], params["peak_valley_map"],
        params["prices"], generate_8760_month_array(), params["discharge_allowed"],
        return_hourly=True, hourly_self_prices=params.get("hourly_self_prices"),
        hourly_on_grid_prices=params.get("hourly_on_grid_prices"),
        pv_ac_mw=scheme["光伏交流侧容量 (MW)"] if scheme["光伏容配比"] != 1 else None
    )["hourly_data"]


def trend_groups(frame, axis, mode):
    """把未参与横轴变化的配置固定下来，同一条线中每个横坐标只对应一个方案。"""
    pv, wind = "光伏交流侧容量 (MW)", "风电容量 (MW)"
    power, duration = "储能功率 (MW)", "储能时长 (h)"
    total = "新能源交流侧总装机 (MW)"
    source = frame.copy()
    source[total] = source[total].round(8)
    storage = "设定配储比例 (%)" if mode in ("按光伏装机比例","按风电装机比例") else power
    if axis == "风光装机组合":
        fixed = [total, storage, duration]
        order = pv
    elif axis == duration:
        fixed = [pv, wind, power]
        order = axis
    elif axis in (power, "交流侧配储比例 (%)", "储能容量 (MWh)"):
        fixed = [pv, wind, duration]
        order = axis
    else:
        fixed = [wind if axis == pv else pv, storage, duration]
        order = axis
    source = source.dropna(subset=[order]+fixed)
    groups = source.groupby(fixed, sort=False).groups
    return source, fixed, order, groups


@st.fragment
def comparison_trend(frame, mode, eligible):
    st.subheader("方案指标变化趋势")
    pv, wind = "光伏交流侧容量 (MW)", "风电容量 (MW)"
    power, hours = "储能功率 (MW)", "储能时长 (h)"
    capacity, share = "储能容量 (MWh)", "交流侧配储比例 (%)"
    total = "新能源交流侧总装机 (MW)"
    axes = ["风光装机组合", pv, wind, share, power, hours, capacity]
    # 优先展示可形成连续比较的参数，只有一组风光配置时优先展示储能变化。
    if frame[[pv,wind]].drop_duplicates().shape[0] == 1:
        default = share if frame[power].nunique()>2 else hours
    elif frame[total].round(8).nunique() == len(frame[[pv,wind]].drop_duplicates()):
        default = pv if frame[pv].nunique()>1 else wind
    else:
        default = axes[0]
    metrics = ["自用比例 (%)","绿电占用电比例 (%)","年购电量 (万 kWh)","年上网电量 (万 kWh)",
               "最大小时平均上网功率 (MW)","总发电量 (kWh)","总消纳电量 (kWh)",
               "储能等效循环次数","综合电价"]
    a,b,c = st.columns([1.15,1.2,2.15])
    axis = a.selectbox("横轴参数",axes,index=axes.index(default),key="trend_axis")
    metric = b.selectbox("纵轴指标",metrics,key="trend_metric")
    source, fixed, order, groups = trend_groups(frame,axis,mode)
    if not groups:
        st.info("该参数缺少有效取值，请选择其他横轴参数。")
        return
    names = {pv:"光伏",wind:"风电",total:"交流侧总装机",power:"储能功率",hours:"时长"}
    names["设定配储比例 (%)"] = "光伏配储" if mode=="按光伏装机比例" else "风电配储"
    def label(key):
        units = {hours:"h","设定配储比例 (%)":"%"}
        return " · ".join(f"{names[k]} {v:g} {units.get(k,'MW')}" for k,v in zip(fixed,key))
    options = sorted(groups,key=lambda k: -len(groups[k]))
    fixed_key = c.selectbox("固定参数",options,format_func=label,key="trend_fixed_"+axis)
    line = source.loc[groups[fixed_key]].sort_values(order).copy()
    if line[order].duplicated().any():
        st.warning("同一横轴取值对应多个方案，请更换横轴参数。")
        return
    a,b,c,d = st.columns([1.15,1.2,1,1.15],vertical_alignment="bottom")
    scope = a.selectbox("显示范围",["全部可比方案","仅符合筛选条件的方案"],key="trend_scope")
    low = metric in ("年购电量 (万 kWh)","年上网电量 (万 kWh)","最大小时平均上网功率 (MW)")
    direction = b.selectbox("目标条件",["不低于","不高于","不设目标"],index=int(low),key="trend_dir_"+metric)
    unit = "%" if metric.endswith("(%)") else ("元/kWh" if metric=="综合电价" else
             "次" if metric=="储能等效循环次数" else metric.split("(")[-1].rstrip(")"))
    enabled = direction != "不设目标"
    precision = 4 if metric=="综合电价" else 2
    target = c.number_input("目标值",value=30. if unit=="%" else float(round(line[metric].median(),precision)),
                            step=1. if unit=="%" else 10.**-precision,format=f"%.{precision}f",
                            disabled=not enabled,key="trend_target_"+metric)
    zoom = d.selectbox("纵轴范围",["自动适应","包含零点"],key="trend_scale")
    if scope != "全部可比方案":
        line = line.loc[line.index.isin(eligible)].copy()
    if line.empty:
        st.info("固定参数下没有符合筛选条件的方案。可切换为“全部可比方案”或调整筛选条件。")
        return
    if len(line)>5000:
        st.info("单条曲线超过 5000 个方案，请使用筛选条件缩小范围。")
        return
    combo = axis=="风光装机组合"
    if combo:
        line["组合"] = [f"光{p:.10g}，风{w:.10g}" for p,w in zip(line[pv],line[wind])]
        seq = line["组合"].tolist()
        x = alt.X("组合:N",sort=seq,title="光伏交流侧容量、风电容量 (MW)",
                  axis=alt.Axis(labelAngle=-45,labelLimit=170,labelOverlap=len(seq)>18,
                                values=seq[::max(1,math.ceil(len(seq)/24))]))
    else:
        x = alt.X(field=axis,type="quantitative",scale=alt.Scale(zero=False),axis=alt.Axis(tickCount=min(len(line),12)))
    title = "综合电价 (元/kWh)" if metric=="综合电价" else metric
    scale = alt.Scale(zero=zoom=="包含零点",nice=True)
    y = alt.Y(field=metric,type="quantitative",title=title,scale=scale)
    if enabled:
        line["目标判定"] = np.where(line[metric]>=target if direction=="不低于" else line[metric]<=target,"达标","未达标")
    line["表格筛选"] = np.where(line.index.isin(eligible),"符合","未满足")
    keys = list(dict.fromkeys(["方案编号",pv,"光伏直流侧容量 (MWp)",wind,power,hours,share,metric]))
    tips = [alt.Tooltip(field=k,type="quantitative",format="d" if k=="方案编号" else
                        (f",.{precision}f" if k==metric else ",.3~f")) for k in keys]
    tips += ["表格筛选:N"] + (["目标判定:N"] if enabled else [])
    base = alt.Chart(line).encode(x=x,y=y)
    curve = base.mark_line(color="#2878cc",strokeWidth=2.6).encode(
        order=alt.Order(field=order,type="quantitative",sort="ascending"))
    points = base.mark_circle(size=58 if len(line)<60 else 20,color="#2878cc",opacity=1).encode(tooltip=tips)
    chart = curve + points
    if enabled:
        rule = alt.Chart(pd.DataFrame({"目标值":[target]})).mark_rule(
            color="#df4545",strokeDash=[9,6],strokeWidth=2).encode(
            y=alt.Y("目标值:Q",title=title,scale=scale),tooltip=["目标值:Q"])
        chart = rule + chart
    st.altair_chart(chart.properties(height=365).configure_axis(labelFontSize=12,titleFontSize=13),width="stretch")
    best = line.loc[line[metric].idxmin() if low else line[metric].idxmax()]
    best_name = "最低值" if low else "最高值"
    best_at = (f"光伏 {best[pv]:g} MW、风电 {best[wind]:g} MW" if combo
               else f"{axis.split(' (')[0]} {best[axis]:g} {axis.split('(')[-1][:-1]}")
    info = f"共 {len(line)} 个方案。"
    if enabled:
        info += f"红色虚线为目标值（{direction} {target:,.{precision}f} {unit}），共 **{int((line['目标判定']=='达标').sum())} 个方案达标**。"
    info += f"{title.split(' (')[0]}{best_name}为 **{best[metric]:,.{precision}f} {unit}**（方案 {int(best['方案编号'])}，{best_at}）。"
    st.markdown(info)
    if len(line)==1:
        st.caption("当前只有一个可比方案。可切换横轴参数，或在批量计算时为相应参数设置取值范围。")
    st.caption("横轴按参数值递增排列。目标线仅用于图中比较，不改变上方筛选条件。")
    out = line[keys+["表格筛选"]].copy()
    if enabled:
        out["目标条件"],out["目标值"],out["目标判定"] = direction,target,line["目标判定"]
    st.download_button("下载趋势图数据 (CSV)",out.to_csv(index=False).encode("utf-8-sig"),"方案指标变化趋势.csv","text/csv",key="trend_csv")



def compare_grid(frame, mode, eligible):
    st.subheader("二维方案比选")
    metrics = ["自用比例 (%)", "绿电占用电比例 (%)", "年购电量 (万 kWh)", "年上网电量 (万 kWh)", "储能等效循环次数", "综合电价"]
    a,b,c = st.columns([1.2,1.3,1.6])
    axis = a.selectbox("比选参数", ["配储比例 × 时长", "储能功率 × 时长", "光伏 × 风电"])
    metric = b.selectbox("评价指标", metrics)
    if axis == "光伏 × 风电":
        x,y = "光伏交流侧容量 (MW)", "风电容量 (MW)"
        storage = "设定配储比例 (%)" if "比例" in mode else ("储能容量 (MWh)" if mode == "固定储能容量" else "储能功率 (MW)")
        group = [storage, "储能时长 (h)"]
    else:
        x = "储能功率 (MW)" if axis.startswith("储能") else "交流侧配储比例 (%)"
        y = "储能时长 (h)"
        group = ["光伏交流侧容量 (MW)", "风电容量 (MW)"]
    sub = frame.dropna(subset=group+[x,y]).copy()
    if axis != "光伏 × 风电":
        sub = sub[sub[y] > 0]
    if sub.empty:
        st.info("当前参数组合无可用数据。请选择“光伏 × 风电”查看无储能方案。")
        return
    options = list(sub.groupby(group, sort=False).groups)
    fixed = c.selectbox("固定条件", options, format_func=lambda o: " · ".join(
        f"{n.split(' ')[0]} {v:g}" for n,v in zip(group,o)))
    sub = sub[(sub[group[0]]==fixed[0]) & (sub[group[1]]==fixed[1])].copy()
    if sub.duplicated([x,y]).any():
        st.warning("同一组参数对应多个方案，请更换比选参数或缩小计算范围。")
        return
    if sub[metric].isna().all():
        st.info("当前条件下无法计算该比例，请选择其他评价指标。")
        return
    if sub[x].nunique()>32 or sub[y].nunique()>32:
        st.info("横轴或纵轴的取值超过 32 个，请缩小计算范围或在结果表中筛选。")
        return
    sub["显示值"] = sub[metric].map(lambda v: f"{v:,.4f}" if metric=="综合电价" else f"{v:,.2f}")
    limited = len(eligible) < len(frame)
    if limited:
        chosen = sub.index.isin(eligible)
        sub.loc[chosen,"显示值"] = "✓ " + sub.loc[chosen,"显示值"]
    sub["色阶"] = (sub[metric]-sub[metric].min()) / (sub[metric].max()-sub[metric].min() or 1)
    cells = alt.Chart(sub).encode(
        x=alt.X(field=x,type="ordinal",sort="ascending",axis=alt.Axis(labelAngle=0)),
        y=alt.Y(field=y,type="ordinal",sort="descending"),
        tooltip=[alt.Tooltip(field=n,type="quantitative") for n in ["方案编号",x,y,metric]])
    rect = cells.mark_rect(stroke="white",strokeWidth=2).encode(
        color=alt.Color(field="色阶",type="quantitative",scale=alt.Scale(domain=[0,1],range=["#e8f3fc","#145d97"]),legend=None))
    text = cells.mark_text(fontSize=14,fontWeight="bold").encode(text="显示值:N",
        color=alt.condition("datum['色阶'] > 0.57",alt.value("white"),alt.value("#12334a")))
    chart = rect+text if sub[x].nunique()<=14 else rect
    st.altair_chart(chart.properties(height=max(170,sub[y].nunique()*43)),width="stretch")
    if limited:
        marker = "✓ 表示符合全部筛选条件。" if sub[x].nunique()<=14 else "请在筛选结果表查看具体方案。"
        st.caption(f"图中 {int(chosen.sum())} 个方案符合筛选条件。{marker}")
    st.caption("图中保留本批次的全部可比方案。颜色越深，指标值越大。空白表示未计算该组合。配储比例按风光交流侧总装机容量折算。")


def results_panel(frame, mode):
    st.subheader("方案筛选与排序")
    st.caption("仅显示符合条件的方案，未填写的指标不参与筛选。配储比例按储能功率占风光交流侧总装机容量的比例计算。")
    rules = [("自用比例下限 (%)","自用比例 (%)",True),("绿电占比下限 (%)","绿电占用电比例 (%)",True),
             ("配储比例上限 (%)","交流侧配储比例 (%)",False),("年上网电量上限 (万 kWh)","年上网电量 (万 kWh)",False),
             ("小时平均上网功率上限 (MW)","最大小时平均上网功率 (MW)",False)]
    filtered = frame
    for col,(label,key,minimum) in zip(st.columns(5),rules):
        val = col.number_input(label,min_value=0.,value=None,placeholder="不限",key="filter_"+key)
        if val is not None:
            filtered = filtered[filtered[key]>=val if minimum else filtered[key]<=val]
    order = {"按方案编号": ("方案编号",True), "储能容量最小": ("储能容量 (MWh)",True),
             "自用比例最高": ("自用比例 (%)",False), "绿电占比最高": ("绿电占用电比例 (%)",False),
             "年购电量最低": ("年购电量 (万 kWh)",True), "综合电价最高": ("综合电价",False)}
    a,b = st.columns([1,2],vertical_alignment="center")
    name = a.selectbox("排序依据", list(order))
    key,ascending = order[name]
    filtered = filtered.sort_values(key,ascending=ascending,kind="stable")
    b.markdown(f"共 **{len(frame)}** 个方案，符合条件 **{len(filtered)}** 个。可按单项指标排序。")
    if filtered.empty:
        st.warning("未找到满足全部条件的方案，请调整筛选条件。")
    else:
        first = ["方案编号","光伏交流侧容量 (MW)","光伏容配比","光伏直流侧容量 (MWp)","风电容量 (MW)","交流侧配储比例 (%)","储能功率 (MW)","储能时长 (h)",
                 "储能容量 (MWh)","自用比例 (%)","绿电占用电比例 (%)","年购电量 (万 kWh)","年上网电量 (万 kWh)"]
        show = filtered[first+[k for k in frame if k not in first and "消纳 (%)" not in k]]
        show = show.rename(columns={"总折损电量 (kWh)": "充放电损耗与期末储能电量合计 (kWh)"})
        st.dataframe(show,hide_index=True,width="stretch",height=min(354,len(show)*35+40),
                     column_config={k:st.column_config.NumberColumn(format="%.4f" if "电价" in k else ("%.3f" if k=="光伏容配比" else "%.2f"))
                                    for k in show if k!="方案编号"})
        st.download_button("下载筛选结果 (CSV)",show.to_csv(index=False).encode("utf-8-sig"),
                           "方案筛选.csv","text/csv",key="filtered_csv")
    comparison_trend(frame,mode,filtered.index)
    compare_grid(frame,mode,filtered.index)
    return list(filtered.index)


def period_frame(data, monthly):
    # 所有量按流向记录；不把昨日存入而今天释放的电量归为今天发电。
    gen = data["total_generation_kwh"]
    load = data["load_kwh"]
    use = data["consumption_kwh"]
    soc = data["storage_soc_kwh"]
    table = pd.DataFrame({
        "发电量": gen, "用电量": load, "新能源直接供电量": use-data["discharge_out_kwh"],
        "储能放电量": data["discharge_out_kwh"], "购电量": load-use,
        "上网电量": data["on_grid_kwh"], "储能充电量": data["charge_source_kwh"],
        "期初储能电量": np.r_[0.,soc[:-1]], "期末储能电量": soc,
        "充放电损耗": data["charge_loss_kwh"] + data["discharge_loss_kwh"]})
    dates = pd.date_range("2025-01-01",periods=len(gen),freq="h")
    groups = table.groupby(dates.month if monthly else dates.normalize())
    result = groups.sum()
    result["期初储能电量"] = groups["期初储能电量"].first()
    result["期末储能电量"] = groups["期末储能电量"].last()
    result["发电直接利用率 (%)"] = result["新能源直接供电量"].div(result["发电量"].where(result["发电量"]>0))*100
    result["绿电占用电比例 (%)"] = (1-result["购电量"].div(result["用电量"].where(result["用电量"]>0)))*100
    return result


def year_view(data):
    st.subheader("月度发用电平衡")
    frame = period_frame(data,True)
    monthly = frame.reset_index(drop=True)
    monthly.insert(0,"月份",np.arange(1,13))
    values = monthly[["新能源直接供电量","储能放电量","购电量","用电量","发电量"]]/10000
    values["月份"] = monthly["月份"]
    stacked = values.melt("月份",value_vars=["新能源直接供电量","储能放电量","购电量"],var_name="供电来源",value_name="万 kWh")
    x = alt.X("月份:O",axis=alt.Axis(labelAngle=0))
    bars = alt.Chart(stacked).mark_bar(size=35).encode(x=x,y=alt.Y("万 kWh:Q",stack="zero"),
        color=alt.Color("供电来源:N",scale=alt.Scale(domain=["新能源直接供电量","储能放电量","购电量"],
            range=["#83b9df","#91cc9e","#f6bf77"]),legend=alt.Legend(orient="top")),
        tooltip=["月份:O","供电来源:N",alt.Tooltip("万 kWh:Q",format=",.2f")])
    lines = values.melt("月份",value_vars=["发电量","用电量"],var_name="电量",value_name="万 kWh")
    line = alt.Chart(lines).mark_line(point=True,strokeWidth=2.6).encode(
        x=x,y="万 kWh:Q",color=alt.Color("电量:N",scale=alt.Scale(domain=["发电量","用电量"],range=["#ff6347","#1f77b4"]),
        legend=alt.Legend(orient="top")),tooltip=["月份:O","电量:N",alt.Tooltip("万 kWh:Q",format=",.2f")])
    st.altair_chart((bars+line).resolve_scale(color="independent").properties(height=300),width="stretch")
    st.caption("柱形表示园区每月用电来源，包括新能源直接供电、储能放电和电网购电。折线分别表示月发电量和用电量。")
    with st.expander("月度电量与储能结转明细（kWh）"):
        st.dataframe(monthly.round(2),hide_index=True,width="stretch")
        st.download_button("下载月度明细",monthly.to_csv(index=False).encode("utf-8-sig"),"月度平衡.csv")
    st.subheader("全年发用电趋势")
    daily = period_frame(data,False)
    frequency = st.radio("统计周期",["逐日","逐周","逐月","自定义日期"],horizontal=True)
    dates = daily.copy()
    if frequency == "逐月":
        dates = frame.copy()
        dates.index = pd.date_range("2025-01-01",periods=12,freq="MS")
    elif frequency == "逐周":
        dates = daily.resample("7D").sum()
        dates["发电直接利用率 (%)"] = dates["新能源直接供电量"]/dates["发电量"].where(dates["发电量"]>0)*100
        dates["绿电占用电比例 (%)"] = (1-dates["购电量"]/dates["用电量"].where(dates["用电量"]>0))*100
        st.caption("自 1 月 1 日起每 7 天汇总一次，年末不足一周的部分按实际天数统计。")
    elif frequency == "自定义日期":
        span = st.date_input("选择日期区间", (datetime.date(2025,8,1),datetime.date(2025,8,31)),
                             min_value=datetime.date(2025,1,1),max_value=datetime.date(2025,12,31))
        if len(span)!=2:
            return
        dates = daily.loc[str(span[0]):str(span[1])]
    dates = dates.rename_axis("日期").reset_index()
    axis = alt.X("日期:T",axis=alt.Axis(format="%m/%d"))
    lines = dates.melt("日期",value_vars=["发电量","用电量"],var_name="指标",value_name="kWh")
    st.altair_chart(alt.Chart(lines).mark_line(point=len(dates)<32).encode(x=axis,y="kWh:Q",
        color=alt.Color("指标:N",scale=alt.Scale(domain=["发电量","用电量"],range=["#ff6347","#1f77b4"]),legend=alt.Legend(orient="top")),
        tooltip=[alt.Tooltip("日期:T",format="%m/%d"),"指标:N",alt.Tooltip("kWh:Q",format=",.1f")]).properties(height=245),width="stretch")
    for col,field,color in zip(st.columns(2),["发电直接利用率 (%)","绿电占用电比例 (%)"],["#ff6347","#1f77b4"]):
        col.markdown(f"**{field}**")
        col.altair_chart(alt.Chart(dates).mark_line(color=color,point=len(dates)<32).encode(
            x=axis,y=alt.Y(field=field,type="quantitative",title="%"),
            tooltip=[alt.Tooltip("日期:T",format="%m/%d"),alt.Tooltip(field=field,type="quantitative",format=".2f")]).properties(height=200),width="stretch")
    st.caption("发电直接利用率为新能源直接供电量占同期发电量的比例。绿电占比还计入储能放电量，包括此前储存、本期使用的电量。分母为零时不显示该比例。")
    st.download_button("下载逐日电量及储能明细 (CSV)",daily.to_csv(date_format="%m-%d",index_label="日期").encode("utf-8-sig"),"逐日电量.csv")


def sensitivity(records):
    st.subheader("储能时长敏感性分析")
    df = pd.DataFrame(records)
    a,b = st.columns(2)
    x = alt.X("时长 (h):O",axis=alt.Axis(labelAngle=0),sort="ascending")
    with a:
        st.markdown("**储能时长对全年新能源自用比例和绿电占比的影响**")
        melted = df.melt("时长 (h)",value_vars=["自用比例 (%)","绿电占用电比例 (%)"],var_name="指标",value_name="比例 (%)")
        st.altair_chart(alt.Chart(melted).mark_line(point=True,strokeWidth=2.5).encode(
            x=x,y=alt.Y("比例 (%):Q",scale=alt.Scale(zero=False)),
            color=alt.Color("指标:N",scale=alt.Scale(domain=["自用比例 (%)","绿电占用电比例 (%)"],range=["#ff6347","#1f77b4"]),legend=alt.Legend(orient="top",title=None)),
            tooltip=["时长 (h):Q","指标:N",alt.Tooltip("比例 (%):Q",format=".2f")]).properties(height=260),width="stretch")
    with b:
        st.markdown("**不同储能时长下的年购电减少量**")
        diff = df.copy()
        diff["年购电减少量 (万 kWh)"] = -df["年购电量 (万 kWh)"].diff()
        diff["新增容量 (MWh)"] = df["容量 (MWh)"].diff()
        diff["时长变化 (h)"] = [""]+[f"{s:g}→{e:g}" for s,e in zip(df["时长 (h)"],df["时长 (h)"].iloc[1:])]
        bars = alt.Chart(diff.iloc[1:]).mark_bar(color="#1f77b4").encode(
            x=alt.X("时长变化 (h):N",sort=None,axis=alt.Axis(labelAngle=0)),y="年购电减少量 (万 kWh):Q",
            tooltip=["时长变化 (h):N","新增容量 (MWh):Q",alt.Tooltip("年购电减少量 (万 kWh):Q",format=",.2f"),
                     alt.Tooltip("每延长 1 h 的年购电减少量 (万 kWh):Q",format=",.2f")])
        st.altair_chart(bars.properties(height=260),width="stretch")
    st.caption("右图以相邻方案中储能时长较短的一组为基准。明细表按每增加 1 小时储能时长折算年购电减少量。方案经济性还需结合投资、电价和设备寿命评估。")
    with st.expander("展开储能时长比选明细"):
        st.dataframe(df.round(3),hide_index=True,width="stretch")
        st.download_button("下载时长比选明细",df.to_csv(index=False).encode("utf-8-sig"),"储能时长.csv")


def hourly_chart(lines, unit="kWh"):
    frame = pd.DataFrame(lines)
    frame["小时"] = np.arange(24)
    x = alt.X("小时:Q",title="小时",scale=alt.Scale(domain=[-0.5,23.5]),
              axis=alt.Axis(values=list(range(0,24,2)),labelAngle=0))
    combo = "储能充电量" in lines
    keys = list(lines)
    if combo:
        frame["储能充电量"] *= -1
    data = frame.melt(id_vars="小时",var_name="指标",value_name="数值")
    pick = alt.selection_point(fields=["指标"],bind="legend",name="series_day" if combo else "series_compare")
    def marks(sub, bar=False):
        chart = alt.Chart(sub)
        chart = chart.mark_bar(size=12,opacity=.85) if bar else chart.mark_line(point=True,strokeWidth=2.5)
        return chart.encode(x=x,y=alt.Y("数值:Q",title=unit,stack=None),
            opacity=alt.condition(pick,alt.value(1),alt.value(.08)),
            color=alt.Color("指标:N",scale=alt.Scale(domain=keys,range=["#ff6347","#1f77b4","#2ca02c","#9467bd"][:len(keys)]),
                            legend=alt.Legend(orient="top",columns=2,title=None,labelFontSize=13)),
            tooltip=["小时:Q","指标:N",alt.Tooltip("数值:Q",title=unit,format=",.2f")])
    line = marks(data[data["指标"].isin(keys[:2])])
    if combo:
        line = marks(data[data["指标"].isin(keys[2:])],True) + line
    hover = alt.Chart(frame).mark_rule(strokeWidth=22,opacity=0).encode(
        x=x,tooltip=[alt.Tooltip("小时:Q")]+[
            alt.Tooltip(field=k,type="quantitative",title=f"{k} ({unit})",format=",.2f") for k in keys])
    st.altair_chart((line+hover).add_params(pick).properties(height=285),width="stretch")


def annual_indicators(data):
    used = data["consumption_kwh"].sum()
    gen, load = data["total_generation_kwh"].sum(), data["load_kwh"].sum()
    return (100 * used / gen if gen > 0 else None,
            100 * used / load if load > 0 else None, (load - used) / 10000)


def reset_comparison(prefix, duration):
    st.session_state[prefix + "hours"] = duration
    st.session_state[prefix + "date"] = datetime.date(2025, 8, 17)
    st.session_state[prefix + "view"] = "电网购电"


@st.fragment
def typical_day(inputs, scheme, params, original, prefix):
    base = float(scheme["储能时长 (h)"])
    power = float(scheme["储能功率 (MW)"])
    st.subheader("典型日分析与方案对比")
    st.caption(f"光伏交流侧 {scheme['光伏交流侧容量 (MW)']:g} MW，直流侧 {scheme['光伏直流侧容量 (MWp)']:g} MWp（容配比 {scheme['光伏容配比']:g}）　｜　风电 {scheme['风电容量 (MW)']:g} MW　｜　"
               f"储能功率 {power:g} MW　｜　基准方案储能时长 {base:g} h　｜　其余参数与基准方案一致")
    if power == 0:
        st.info("当前方案未配置储能。请选择已配置储能的方案，再比较不同储能时长。")
    a, b, c, d = st.columns([1.2, 1.2, 1.5, 0.75], vertical_alignment="bottom")
    first = datetime.date(2025, 1, 1)
    chosen = a.date_input("典型日日期", datetime.date(2025, 8, 17),
                          min_value=first, max_value=datetime.date(2025, 12, 31),
                          format="MM/DD/YYYY", key=prefix+"date")
    duration = b.number_input("对比方案储能时长 (h)", min_value=0.0, value=max(base, 0.0),
                              step=1.0, key=prefix+"hours")
    view = c.selectbox("对比指标", ["电网购电", "余电上网", "储能充电量", "储能放电量", "荷电状态（SOC）"],
                       key=prefix+"view")
    d.button("恢复基准", on_click=reset_comparison, args=(prefix, base), width="stretch", key=prefix+"reset")
    if not chosen:
        return
    start = (chosen - first).days * 24
    sl = slice(start, start + 24)
    if duration == base:
        other = original
    else:
        cached = st.session_state.get("duration_case")
        if cached is None or cached[:2] != (prefix, duration):
            cached = (prefix, duration, hourly_case(inputs, scheme, params, duration))
            st.session_state.duration_case = cached
        other = cached[2]
    before, after = annual_indicators(original), annual_indicators(other)
    cols = st.columns(3)
    for i, label in enumerate(["全年新能源自用比例", "全年绿电占比", "全年电网购电量（万 kWh）"]):
        old, new = before[i], after[i]
        if new is None or old is None:
            cols[i].metric(label, "—")
            continue
        suffix = "%" if i < 2 else ""
        delta = f"{new-old:+,.2f}" + (" 个百分点" if i < 2 else " 万 kWh")
        cols[i].metric(label + f" · 基准 {old:,.2f}{suffix}", f"{new:,.2f}{suffix}",
                       delta if duration != base else None, delta_color="normal" if i < 2 else "inverse")

    def day_data(data, hours):
        return {
            "电网购电": data["load_kwh"][sl] - data["consumption_kwh"][sl],
            "余电上网": data["on_grid_kwh"][sl],
            "储能充电量": data["charge_source_kwh"][sl],
            "储能放电量": data["discharge_out_kwh"][sl],
            "荷电状态（SOC）": data["storage_soc_kwh"][sl] / (power * hours * 10)
                        if power * hours > 0 else np.zeros(24)
        }

    ref, new = day_data(original, base), day_data(other, duration)
    left, right = st.columns(2)
    gen, load = other["total_generation_kwh"], other["load_kwh"]
    with left:
        st.markdown(f"**{chosen.month} 月 {chosen.day} 日发用电与储能充放电**")
        hourly_chart({"发电量": gen[sl], "用电量": load[sl],
                      "储能充电量": new["储能充电量"], "储能放电量": new["储能放电量"]})
    with right:
        st.markdown(f"**{view}对比（{base:g} h → {duration:g} h）**")
        hourly_chart({f"基准 {base:g} h": ref[view], f"对比 {duration:g} h": new[view]},
                     "%" if view == "荷电状态（SOC）" else "kWh")
    st.caption('左图中，向下的柱形表示充电，向上的柱形表示放电。单击图例可突出显示对应指标，双击恢复。将鼠标移至图中可查看逐时数据。')
    gap = ref["电网购电"] - new["电网购电"]
    peak = int(np.argmax(np.abs(gap)))
    summary = (f"储能容量 **{base*power:g} → {duration*power:g} MWh**，"
               f"当日购电量 **{ref['电网购电'].sum():,.0f} → {new['电网购电'].sum():,.0f} kWh**。")
    if np.max(np.abs(gap)) > 0.01:
        summary += (f"与基准方案相比，当日购电量{'减少' if gap.sum() >= 0 else '增加'} **{abs(gap.sum()):,.0f} kWh**，"
                    f"{peak:02d}:00–{peak+1:02d}:00 购电量差异最大"
                    f"（{ref['电网购电'][peak]:,.0f} → {new['电网购电'][peak]:,.0f} kWh）。")
    else:
        summary += "两个方案当日各时段的购电量相同。"
    st.info(summary)
    st.caption(f"全年发电量 {gen.sum()/10000:,.2f} 万 kWh，全年用电量 {load.sum()/10000:,.2f} 万 kWh。"
               "按非闰年选取月、日，年份仅用于日期定位。横轴表示时段起点，荷电状态（SOC）取每小时末值。未配置储能时显示为零。")
    with st.expander("查看典型日逐时明细与计算口径"):
        st.caption("自用比例为新能源消纳电量占发电量的比例，绿电占比为新能源消纳电量占园区用电量的比例。"
                   "新能源消纳电量包括直接供电量和储能向负荷提供的电量。全年按小时连续计算，日末剩余电量结转至次日。")
        detail = {"小时": np.arange(24), "发电量 (kWh)": gen[sl], "用电量 (kWh)": load[sl]}
        for name, data in [("基准", ref), ("对比", new)]:
            for key, values in data.items():
                detail[f"{name}{key} ({'%' if key == '荷电状态（SOC）' else 'kWh'})"] = values
        df = pd.DataFrame(detail)
        st.dataframe(df.round(2), hide_index=True, width="stretch")
        st.download_button("下载典型日对比明细 (CSV)", df.to_csv(index=False).encode("utf-8-sig"),
                           file_name=f"典型日_{chosen:%m%d}_{base:g}h_{duration:g}h.csv",
                           mime="text/csv", key=prefix+"csv")
    if power > 0:
        records = []
        previous = None
        for t in sorted({0., 1., 2., 3., 4., 5., 6., 7., 8., base, duration}):
            if t == base:
                indicators = before
            elif t == duration:
                indicators = after
            else:
                cache = st.session_state.setdefault("duration_table", {})
                if t not in cache:
                    cache[t] = annual_indicators(hourly_case(inputs, scheme, params, t))
                indicators = cache[t]
            own, green, buy = indicators
            records.append({"时长 (h)": t, "容量 (MWh)": t*power, "自用比例 (%)": own,
                            "绿电占用电比例 (%)": green, "年购电量 (万 kWh)": buy,
                            "每延长 1 h 的年购电减少量 (万 kWh)": (previous[1]-buy)/(t-previous[0]) if previous else None})
            previous = t, buy
        sensitivity(records)
    year_view(other)


def main():
    logout()
    init_session_state()
    tab1, tab2 = st.tabs(["计算与分析", "电价与时段配置"])
    hourly_self_prices = None
    hourly_on_grid_prices = None

    # ========== tab2：电价与时段配置 ==========
    with tab2:
        st.subheader("1. 电价模式选择")
        price_mode = st.radio(
            "选择电价模式",
            options=['period', 'csv'],
            format_func=lambda x: '分时段电价（默认）' if x == 'period' else 'CSV 逐时电价',
            horizontal=True,
            key="price_mode_radio"
        )
        prices = {'Curtailment': st.number_input("折损/弃电电价 (元/kWh)", value=0.0, format="%.4f")}
        periods = ['尖峰', '峰', '平', '谷', '深谷']

        # ---- CSV 模式 ----
        if price_mode == 'csv':
            st.info("请上传包含 **8760 行** 逐时电价数据的 CSV 文件，需包含两列：**自用电价** 和 **上网电价**（单位：元/kWh）")
            csv_price_file = st.file_uploader("上传逐时电价 CSV", type="csv", key="price_csv_uploader")
            if csv_price_file is not None:
                try:
                    price_df = read_hourly_csv(csv_price_file.getvalue())
                except ValueError as error:
                    st.error(f"逐时电价 CSV 校验失败：{error}")
                else:
                    cols = price_df.columns.tolist()
                    c1, c2 = st.columns(2)
                    self_col = c1.selectbox("自用电价对应列", cols, index=0, key="self_col_select")
                    on_grid_col = c2.selectbox("上网电价对应列", cols, index=1, key="on_grid_col_select")
                    try:
                        if self_col == on_grid_col:
                            raise ValueError("自用电价和上网电价必须选择不同的列。")
                        price_arrays, negative_entries = read_hourly_numbers(price_df, (self_col, on_grid_col))
                    except ValueError as error:
                        st.error(f"逐时电价 CSV 校验失败：{error}")
                    else:
                        hourly_self_prices, hourly_on_grid_prices = price_arrays
                        if negative_entries:
                            st.warning("逐时电价含负值，将按原值计算。" + "。".join(negative_entries) + "。")
                        else:
                            st.success(f"已校验 {len(price_df)} 行逐时电价数据。")
                        st.markdown("**逐时电价预览（前 24 小时）：**")
                        preview_df = pd.DataFrame({
                            "小时": range(1, 25),
                            "自用电价 (元/kWh)": hourly_self_prices[:24],
                            "上网电价 (元/kWh)": hourly_on_grid_prices[:24],
                        })
                        st.dataframe(preview_df, height=(len(preview_df)+1)*35+3, width="stretch")
            for p in periods:
                prices[p] = {'self': 0.0, 'on_grid': 0.0}

        # ---- 分时段模式 ----
        if price_mode == 'period':
            st.subheader("时段电价")
            header_cols = st.columns([0.8] + [1]*5)
            with header_cols[0]:
                st.markdown("**时段 →**")
            for i, p in enumerate(periods):
                with header_cols[i+1]:
                    st.markdown(f"**{p}**")
            row1_cols = st.columns([0.8] + [1]*5)
            with row1_cols[0]:
                st.markdown("**自用电价**")
            for i, p in enumerate(periods):
                with row1_cols[i+1]:
                    prices[p] = prices.get(p, {})
                    prices[p]['self'] = st.number_input(
                        label="", value=0.3 if p == '深谷' else (1.2 if i < 2 else 0.6),
                        format="%.4f", key=f"s_{p}", label_visibility="collapsed"
                    )
            row2_cols = st.columns([0.8] + [1]*5)
            with row2_cols[0]:
                st.markdown("**上网电价**")
            for i, p in enumerate(periods):
                with row2_cols[i+1]:
                    prices[p]['on_grid'] = st.number_input(
                        label="", value=0.38, format="%.4f", key=f"o_{p}", label_visibility="collapsed"
                    )

        # ---- 允许放电时段 ----
        st.markdown("---")
        st.subheader("2. 允许放电时段")
        if price_mode == 'csv':
            st.caption("输入允许放电的小时范围（0–23），多个时段用逗号分隔，适用于全年每日")
            csv_discharge_input = st.text_input(
                "允许放电时段",
                value=st.session_state.csv_discharge_str,
                placeholder="例：7-22 或 0-5, 19-23",
                key="csv_discharge_text"
            )
            st.session_state.csv_discharge_str = csv_discharge_input
            try:
                allowed_set = set()
                for part in csv_discharge_input.replace(' ', '').split(','):
                    if not part: continue
                    if '-' in part:
                        s, e = part.split('-')
                        for h in range(int(s), int(e)+1):
                            if 0 <= h <= 23: allowed_set.add(h)
                    else:
                        h = int(part)
                        if 0 <= h <= 23: allowed_set.add(h)
                st.session_state.discharge_allowed = {h: (h in allowed_set) for h in range(24)}
                st.caption(f"已解析：允许放电 {len(allowed_set)} 小时 → {sorted(allowed_set)}")
            except:
                st.warning("格式解析失败，请检查输入。当前默认全部允许。")
                st.session_state.discharge_allowed = {h: True for h in range(24)}
        else:
            if any(isinstance(k, int) for k in st.session_state.discharge_allowed.keys()):
                st.session_state.discharge_allowed = {'尖峰': True, '峰': True, '平': True, '谷': True, '深谷': True}
            row3_cols = st.columns([0.8] + [1]*5)
            with row3_cols[0]:
                st.markdown("**允许放电**")
            for i, p in enumerate(periods):
                with row3_cols[i+1]:
                    st.session_state.discharge_allowed[p] = st.checkbox(
                        label="", value=st.session_state.discharge_allowed.get(p, True),
                        key=f"d_{p}", label_visibility="collapsed"
                    )

        # ---- 月度时段详细配置（CSV 模式隐藏） ----
        if price_mode != 'csv':
            st.markdown("---")
            st.subheader("3. 月度时段详细配置")
            st.info("格式: 开始-结束 (0-23)，多个时段用逗号分隔。优先级：尖峰 > 峰 > 平 > 谷 > 深谷")
            edit_col1, _ = st.columns([1, 2])
            with edit_col1:
                month = st.selectbox("当前编辑月份", range(1, 13))
            m_cols = st.columns(5)
            temp_inputs = {}
            for i, p in enumerate(['尖峰', '峰', '平', '谷', '深谷']):
                temp_inputs[p] = m_cols[i].text_input(
                    f"{p}时段定义",
                    value=st.session_state.monthly_config_data[month][p],
                    key=f"input_{month}_{p}"
                )
                st.session_state.monthly_config_data[month][p] = temp_inputs[p]
            with st.expander("批量复制当前月份配置到其他月份"):
                target_months = st.multiselect("选择目标月份", [m for m in range(1, 13) if m != month])
                if st.button("执行批量同步"):
                    if target_months:
                        for tm in target_months:
                            st.session_state.monthly_config_data[tm] = temp_inputs.copy()
                        st.success(f"已成功将 {month} 月配置同步至 {target_months} 月")
                        st.rerun()
                    else:
                        st.warning("请先选择目标月份")

        # ---- 4. 全年日均逐时电价趋势（Altair 静态图） ----
        st.markdown("---")
        st.subheader("4. 全年日均逐时电价趋势")
        price_ready = price_mode == 'period' or hourly_self_prices is not None
        if not price_ready:
            st.caption("逐时电价通过校验后显示趋势。")
        elif price_mode == 'csv':
            hourly_prices_self = hourly_self_prices.reshape(-1, 24).mean(axis=0)
            hourly_prices_on_grid = hourly_on_grid_prices.reshape(-1, 24).mean(axis=0)
        else:
            f_map = get_final_map()
            hourly_prices_self = np.zeros(24)
            hourly_prices_on_grid = np.zeros(24)
            for h in range(24):
                total_self = 0.0
                total_on_grid = 0.0
                for m in range(1, 13):
                    period = f_map.get(f"{h}_{m}", "平")
                    total_self += prices[period]['self']
                    total_on_grid += prices[period]['on_grid']
                hourly_prices_self[h] = total_self / 12
                hourly_prices_on_grid[h] = total_on_grid / 12

        if price_ready:
            chart_data = pd.DataFrame({
                "小时": [f"{h:02d}:00" for h in range(24)],
                "日均自用电价 (元/kWh)": hourly_prices_self,
                "日均上网电价 (元/kWh)": hourly_prices_on_grid
            })

            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**日均自用电价趋势**")
                alt_self = alt.Chart(chart_data).mark_line(color="#ff6347").encode(
                    x=alt.X("小时", sort=None),
                    y=alt.Y("日均自用电价 (元/kWh)", scale=alt.Scale(padding=50))
                ).properties(height=300)
                st.altair_chart(alt_self, width="stretch")

            with c2:
                st.markdown("**日均上网电价趋势**")
                alt_ongrid = alt.Chart(chart_data).mark_line(color="#1f77b4").encode(
                    x=alt.X("小时", sort=None),
                    y=alt.Y("日均上网电价 (元/kWh)", scale=alt.Scale(padding=50))
                ).properties(height=300)
                st.altair_chart(alt_ongrid, width="stretch")

    # ========== tab1：计算与分析 ==========
    with tab1:
        st.title("新能源项目源荷储匹配分析平台")
        source_file = st.file_uploader("上传 8760 逐时数据 (CSV)", type="csv")
        if source_file is not None:
            contents = source_file.getvalue()
            try:
                frame = read_hourly_csv(contents, required_columns=SOURCE_COLUMNS)
                source_arrays, negative_entries = read_hourly_numbers(frame, SOURCE_COLUMNS)
            except ValueError as error:
                st.error(f"源荷 CSV 校验失败：{error}")
                return

            pv_unit, wind_unit, load = source_arrays
            source_digest = hashlib.sha256(contents).digest()
            if negative_entries:
                st.warning("源荷数据含负值，将按原值计算。" + "。".join(negative_entries) + "。")
            else:
                st.success(f"已校验 {len(frame)} 行源荷数据。")
            c1, c2 = st.columns(2)
            eff = c1.number_input("储能往返效率 (P3)", value=0.85, max_value=1.0)
            dep = c2.number_input("储能放电深度 (P2)", value=0.9, max_value=1.0)

            st.markdown("---")
            st.subheader("批量计算参数设置")
            cases, mode, ratio = scenario_inputs()
            if not price_ready:
                st.info("请先在「电价与时段配置」页签上传并校验逐时电价。")
            if st.button("开始执行模拟计算", type="primary", disabled=not price_ready or not cases):
                if not 0 < eff <= 1 or not 0 <= dep <= 1:
                    st.error("效率须大于 0 且不超过 1，放电深度须为 0 至 1。")
                    return
                with st.spinner("正在进行计算..."):
                    params = {
                        "cases": cases, "pv_ratio": ratio, "mode": mode, "efficiency": eff, "depth": dep,
                        "peak_valley_map": get_final_map(), "prices": prices,
                        "discharge_allowed": dict(st.session_state.discharge_allowed),
                        "hourly_self_prices": hourly_self_prices, "hourly_on_grid_prices": hourly_on_grid_prices,
                    }
                    progress = st.progress(0.,text=f"开始计算 {len(cases)} 个方案")
                    st.session_state.batch_results = perform_batch_calculation(
                        pv_unit, wind_unit, load, dict(params,progress=progress), generate_8760_month_array())
                    progress.empty()
                    st.session_state.pop("scheme_selector", None)
                    st.session_state.pop("analysis_result", None)
                    st.session_state.last_params = params
                    st.session_state.last_source_digest = source_digest
                    st.success("计算完成！")

            if (price_ready and st.session_state.batch_results
                    and st.session_state.get("last_source_digest") == source_digest):
                res_df = pd.DataFrame(st.session_state.batch_results)
                snapshot = st.session_state.last_params
                if (ratio != snapshot.get("pv_ratio",1.) or cases != snapshot["cases"] or mode != snapshot["mode"] or eff != snapshot["efficiency"]
                        or dep != snapshot["depth"] or prices != snapshot["prices"]
                        or get_final_map() != snapshot["peak_valley_map"]
                        or snapshot["discharge_allowed"] != st.session_state.discharge_allowed
                        or not np.array_equal(snapshot["hourly_self_prices"],hourly_self_prices)
                        or not np.array_equal(snapshot["hourly_on_grid_prices"],hourly_on_grid_prices)):
                    st.warning("参数已变动。下方仍显示上一次批量计算的结果，请重新计算以应用新参数。")
                matching = results_panel(res_df,snapshot["mode"])
                ex_data = write_batch_results_to_excel(st.session_state.batch_results, st.session_state.last_params)
                st.download_button(
                    label="下载 Excel 完整报表",
                    data=ex_data,
                    file_name=f"能源模拟分析_{datetime.datetime.now().strftime('%Y%m%d%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width='stretch'
                )

                if not matching:
                    return
                if st.session_state.get("scheme_selector") not in matching:
                    st.session_state.pop("scheme_selector", None)
                scheme_options = [
                    f"方案{idx}：光伏{res['光伏交流侧容量 (MW)']:g}MW / {res['光伏直流侧容量 (MWp)']:g}MWp_风电{res['风电容量 (MW)']}MW_储能{res['储能功率 (MW)']}MWx{res['储能时长 (h)']}h"
                    for idx, res in enumerate(st.session_state.batch_results, 1)
                ]
                selected_scheme_idx = st.selectbox(
                    "选择方案导出逐时数据",
                    matching,
                    format_func=lambda i: scheme_options[i],
                    key="scheme_selector"
                )

                inputs = (pv_unit, wind_unit, load)
                selected = st.session_state.batch_results[selected_scheme_idx]
                params = st.session_state.last_params
                result_key = (source_digest, selected_scheme_idx)
                if st.button("计算该方案 8760 逐时过程量", width='stretch', key="export_hourly"):
                    with st.spinner("正在计算逐时数据并生成 Excel..."):
                        hourly = hourly_case(inputs, selected, params, selected["储能时长 (h)"])
                        workbook = write_hourly_data_to_excel(hourly, selected).getvalue()
                        st.session_state.analysis_serial = st.session_state.get("analysis_serial", 0) + 1
                        st.session_state.analysis_result = (result_key, hourly, workbook)
                        st.session_state.pop("duration_case", None)
                        st.session_state.pop("duration_table", None)

                result = st.session_state.get("analysis_result")
                if result and result[0] == result_key:
                    st.download_button(
                        label="点击下载逐时过程量 Excel", data=result[2],
                        file_name=f"8760逐时过程量_方案{selected_scheme_idx+1}_{datetime.datetime.now():%Y%m%d%H%M}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width='stretch', key="download_hourly"
                    )
                    st.markdown("---")
                    typical_day(inputs, selected, params, result[1], f"day_{st.session_state.analysis_serial}_")


if __name__ == "__main__":
    st.set_page_config(layout="wide", page_title="新能源项目源荷储匹配分析平台")
    if check_login():
        main()
