import streamlit as st
import pandas as pd
from datetime import datetime
import os
from io import BytesIO

st.set_page_config(page_title="주차 단속 테스트 앱", layout="wide")

VEHICLE_FILE = "vehicles.csv"
LOG_FILE = "inspection_log.csv"


# -----------------------------
# 공통 함수
# -----------------------------
@st.cache_data
def load_vehicle_data():
    if os.path.exists(VEHICLE_FILE):
        df = pd.read_csv(VEHICLE_FILE, dtype=str).fillna("")
        df["차량번호_뒤4자리"] = df["차량번호"].astype(str).str[-4:]
        return df
    return pd.DataFrame(columns=[
        "부서명", "직급", "성명", "연락처", "차량번호", "차종",
        "5부제요일", "차량번호_뒤4자리"
    ])


def save_vehicle_data(df):
    df = df.copy()
    df["차량번호_뒤4자리"] = df["차량번호"].astype(str).str[-4:]
    df.to_csv(VEHICLE_FILE, index=False, encoding="utf-8-sig")
    load_vehicle_data.clear()


def load_log_data():
    if os.path.exists(LOG_FILE):
        return pd.read_csv(LOG_FILE, dtype=str).fillna("")
    return pd.DataFrame()


def save_log_data(df):
    df.to_csv(LOG_FILE, index=False, encoding="utf-8-sig")


def save_log(row_dict):
    df_new = pd.DataFrame([row_dict])
    if os.path.exists(LOG_FILE):
        df_old = pd.read_csv(LOG_FILE, dtype=str).fillna("")
        df_all = pd.concat([df_old, df_new], ignore_index=True)
    else:
        df_all = df_new
    df_all.to_csv(LOG_FILE, index=False, encoding="utf-8-sig")


def get_korean_weekday(dt):
    weekdays = ["월", "화", "수", "목", "금", "토", "일"]
    return weekdays[dt.weekday()]


def check_no_drive_day(vehicle_day, inspect_dt):
    today_kr = get_korean_weekday(inspect_dt)
    if not vehicle_day:
        return None, today_kr
    return vehicle_day == today_kr, today_kr


def highlight_log_rows(row):
    result = [""] * len(row)

    violation = str(row.get("위반여부", ""))
    registered = str(row.get("등록여부판정", ""))

    if violation == "위반":
        result = ["background-color: #ffe5e5"] * len(row)
    elif registered == "미등록차량":
        result = ["background-color: #fff4cc"] * len(row)

    return result


def build_log_row(inspector, location, inspect_time, rear4, remark, uploaded_file, selected_vehicle):
    today_kr = get_korean_weekday(inspect_time)

    if selected_vehicle is not None:
        violation, today_kr = check_no_drive_day(
            selected_vehicle.get("5부제요일", ""),
            inspect_time
        )

        if violation is True:
            violation_result = "위반"
        elif violation is False:
            violation_result = "해당 없음"
        else:
            violation_result = "요일정보 없음"

        registered_status = "등록차량"
    else:
        violation_result = "미등록"
        registered_status = "미등록차량"

    row = {
        "단속자": inspector,
        "단속장소": str(location),
        "단속시간": str(inspect_time),
        "입력뒤4자리": rear4,
        "등록여부판정": registered_status,
        "저장일시": str(datetime.now()),
        "위반여부": violation_result,
        "사진파일명": uploaded_file.name if uploaded_file else ""
    }

    if selected_vehicle is not None:
        row["부서명"] = selected_vehicle.get("부서명", "")
        row["직급"] = selected_vehicle.get("직급", "")
        row["성명"] = selected_vehicle.get("성명", "")
        row["연락처"] = selected_vehicle.get("연락처", "")
        row["차량번호"] = selected_vehicle.get("차량번호", "")
        row["차종"] = selected_vehicle.get("차종", "")
        row["5부제요일"] = selected_vehicle.get("5부제요일", "")
    else:
        row["부서명"] = ""
        row["직급"] = ""
        row["성명"] = ""
        row["연락처"] = ""
        row["차량번호"] = ""
        row["차종"] = ""
        row["5부제요일"] = ""

    # 비고를 맨 마지막 열로 배치
    row["비고"] = remark
    return row


def dataframe_to_excel_bytes(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
    output.seek(0)
    return output.getvalue()


def get_vehicle_template_df():
    return pd.DataFrame(columns=[
        "부서명", "직급", "성명", "연락처", "차량번호", "차종", "5부제요일"
    ])


def bulk_upsert_vehicles(existing_df, uploaded_df):
    required_cols = ["부서명", "직급", "성명", "연락처", "차량번호", "차종", "5부제요일"]

    for col in required_cols:
        if col not in uploaded_df.columns:
            raise ValueError(f"엑셀 파일에 '{col}' 열이 없습니다.")

    upload = uploaded_df[required_cols].copy().fillna("")
    upload["차량번호"] = upload["차량번호"].astype(str).str.strip()

    if (upload["차량번호"] == "").any():
        raise ValueError("엑셀 파일에 빈 차량번호가 있습니다.")

    existing = existing_df.copy()
    existing["차량번호"] = existing["차량번호"].astype(str).str.strip()

    updated_count = 0
    inserted_count = 0

    for _, new_row in upload.iterrows():
        car_no = new_row["차량번호"]
        match_idx = existing.index[existing["차량번호"] == car_no].tolist()

        if match_idx:
            idx = match_idx[0]
            existing.loc[idx, "부서명"] = str(new_row["부서명"]).strip()
            existing.loc[idx, "직급"] = str(new_row["직급"]).strip()
            existing.loc[idx, "성명"] = str(new_row["성명"]).strip()
            existing.loc[idx, "연락처"] = str(new_row["연락처"]).strip()
            existing.loc[idx, "차량번호"] = str(new_row["차량번호"]).strip()
            existing.loc[idx, "차종"] = str(new_row["차종"]).strip()
            existing.loc[idx, "5부제요일"] = str(new_row["5부제요일"]).strip()
            updated_count += 1
        else:
            add_row = {
                "부서명": str(new_row["부서명"]).strip(),
                "직급": str(new_row["직급"]).strip(),
                "성명": str(new_row["성명"]).strip(),
                "연락처": str(new_row["연락처"]).strip(),
                "차량번호": str(new_row["차량번호"]).strip(),
                "차종": str(new_row["차종"]).strip(),
                "5부제요일": str(new_row["5부제요일"]).strip(),
            }
            existing = pd.concat([existing, pd.DataFrame([add_row])], ignore_index=True)
            inserted_count += 1

    existing["차량번호_뒤4자리"] = existing["차량번호"].astype(str).str[-4:]
    return existing, inserted_count, updated_count


# -----------------------------
# 데이터 로드
# -----------------------------
vehicles = load_vehicle_data()

st.title("주차 단속 테스트 앱")
st.caption("단속기록 삭제 기능 + 오류 수정 반영 버전")

tab1, tab2 = st.tabs(["주차 단속", "차량 등록 관리"])


# =========================================================
# 1. 주차 단속 탭
# =========================================================
with tab1:
    with st.sidebar:
        st.header("기본정보")
        inspector = st.text_input("단속자", value="감독자1")
        location = st.text_input("단속장소", value="본관 앞 주차장")
        inspect_time = st.datetime_input("단속시간", value=datetime.now())

    st.subheader("1. 차량 사진 업로드")
    uploaded_file = st.file_uploader("차량 사진 업로드", type=["jpg", "jpeg", "png"])

    if uploaded_file:
        st.image(uploaded_file, caption="업로드된 차량 사진", use_container_width=True)

    st.subheader("2. 차량번호 뒤 4자리 입력")
    rear4 = st.text_input("예: 3456", max_chars=4)

    st.subheader("3. 비고 입력")
    st.text_area(
        "비고",
        placeholder="예: 더블주차, 장기주차, 방문차량 의심 등",
        key="remark_input"
    )

    selected_vehicle = None

    if rear4:
        matched = vehicles[vehicles["차량번호_뒤4자리"] == rear4].reset_index(drop=True)

        st.subheader("4. 조회 결과")

        if len(matched) == 0:
            st.warning("일치하는 등록 차량이 없습니다. 미등록차량으로 처리됩니다.")

            unregistered_df = pd.DataFrame([{
                "부서명": "",
                "직급": "",
                "성명": "",
                "연락처": "",
                "차량번호": f"뒤4자리: {rear4}",
                "차종": "",
                "5부제요일": ""
            }])

            st.write("선택한 차량 정보")
            st.dataframe(unregistered_df, use_container_width=True)

            if st.button("미등록차량 저장", key="save_unregistered"):
                row = build_log_row(
                    inspector=inspector,
                    location=location,
                    inspect_time=inspect_time,
                    rear4=rear4,
                    remark=st.session_state.get("remark_input", ""),
                    uploaded_file=uploaded_file,
                    selected_vehicle=None
                )
                save_log(row)
                st.success("미등록차량 단속기록이 저장되었습니다.")
                st.write("방금 저장된 기록")
                st.dataframe(pd.DataFrame([row]), use_container_width=True)

        elif len(matched) == 1:
            selected_vehicle = matched.iloc[0].to_dict()

            st.success("등록차량 1건이 확인되었습니다.")
            st.write("선택한 차량 정보")
            st.dataframe(pd.DataFrame([selected_vehicle]), use_container_width=True)

            violation, today_kr = check_no_drive_day(
                selected_vehicle.get("5부제요일", ""),
                inspect_time
            )

            if violation is True:
                st.error(f"위반: 오늘은 {today_kr}요일이며, 해당 차량의 5부제요일과 일치합니다.")
            elif violation is False:
                st.success(f"확인: 오늘은 {today_kr}요일, 제한일이 아닙니다.")
            else:
                st.info(f"5부제요일 정보가 없습니다. 오늘은 {today_kr}요일입니다.")

            if st.button("선택 차량 저장", key="save_single_registered"):
                row = build_log_row(
                    inspector=inspector,
                    location=location,
                    inspect_time=inspect_time,
                    rear4=rear4,
                    remark=st.session_state.get("remark_input", ""),
                    uploaded_file=uploaded_file,
                    selected_vehicle=selected_vehicle
                )
                save_log(row)
                st.success("선택 차량 단속기록이 저장되었습니다.")
                st.write("방금 저장된 기록")
                st.dataframe(pd.DataFrame([row]), use_container_width=True)

        else:
            st.info(f"동일한 뒤 4자리 차량이 {len(matched)}건 있습니다. 중복차량 중에서 선택하세요.")

            option_map = {}
            option_labels = []

            for i in range(len(matched)):
                row = matched.iloc[i]
                label = f"{i+1}번 / {row['부서명']} / {row['성명']} / {row['차량번호']} / {row['차종']}"
                option_labels.append(label)
                option_map[label] = row.to_dict()

            selected_label = st.radio(
                "차량 선택",
                options=option_labels,
                key=f"vehicle_select_{rear4}"
            )

            selected_vehicle = option_map[selected_label]

            st.success(f"{selected_label.split('/')[0].strip()} 차량을 선택했습니다.")
            st.write("선택한 차량 정보")
            st.dataframe(pd.DataFrame([selected_vehicle]), use_container_width=True)

            violation, today_kr = check_no_drive_day(
                selected_vehicle.get("5부제요일", ""),
                inspect_time
            )

            if violation is True:
                st.error(f"위반: 오늘은 {today_kr}요일이며, 해당 차량의 5부제요일과 일치합니다.")
            elif violation is False:
                st.success(f"확인: 오늘은 {today_kr}요일, 제한일이 아닙니다.")
            else:
                st.info(f"5부제요일 정보가 없습니다. 오늘은 {today_kr}요일입니다.")

            if st.button("선택 차량 저장", key="save_duplicate_selected"):
                row = build_log_row(
                    inspector=inspector,
                    location=location,
                    inspect_time=inspect_time,
                    rear4=rear4,
                    remark=st.session_state.get("remark_input", ""),
                    uploaded_file=uploaded_file,
                    selected_vehicle=selected_vehicle
                )
                save_log(row)
                st.success("선택 차량 단속기록이 저장되었습니다.")
                st.write("방금 저장된 기록")
                st.dataframe(pd.DataFrame([row]), use_container_width=True)

    st.subheader("5. 단속기록")
    log_df = load_log_data()

    if len(log_df) > 0:
        filtered_log_df = log_df[
            (log_df["위반여부"] == "위반") |
            (log_df["등록여부판정"] == "미등록차량")
        ].copy()

        filtered_log_df = filtered_log_df.reset_index(drop=False).rename(columns={"index": "원본인덱스"})

        if len(filtered_log_df) > 0:
            st.download_button(
                label="단속기록 엑셀 다운로드",
                data=dataframe_to_excel_bytes(filtered_log_df.drop(columns=["원본인덱스"], errors="ignore")),
                file_name="inspection_log.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            # 화면 표에는 원본인덱스 숨김
            display_log_df = filtered_log_df.drop(columns=["원본인덱스"], errors="ignore")
            styled_log = display_log_df.style.apply(highlight_log_rows, axis=1)
            st.dataframe(styled_log, use_container_width=True)

            st.divider()
            st.subheader("6. 단속기록 삭제")

            delete_labels = []
            for _, row in filtered_log_df.iterrows():
                label = (
                    f"{row['원본인덱스']} / "
                    f"{row.get('단속시간', '')} / "
                    f"{row.get('성명', '')} / "
                    f"{row.get('차량번호', '')} / "
                    f"{row.get('위반여부', '')} / "
                    f"{row.get('단속장소', '')}"
                )
                delete_labels.append(label)

            selected_delete_log = st.selectbox("삭제할 단속기록 선택", delete_labels)

            st.warning("선택한 단속기록 1건만 삭제됩니다. 중복 저장된 기록 정리에 사용할 수 있습니다.")

            if st.button("선택 단속기록 삭제"):
                origin_index = int(selected_delete_log.split(" / ")[0])
                full_log_df = load_log_data().reset_index(drop=True)
                if origin_index < len(full_log_df):
                    updated_log_df = full_log_df.drop(index=origin_index).reset_index(drop=True)
                    save_log_data(updated_log_df)
                    st.success("선택한 단속기록이 삭제되었습니다.")
                    st.rerun()
                else:
                    st.error("삭제 대상 인덱스를 찾을 수 없습니다.")
        else:
            st.info("표시할 위반차량 또는 미등록차량 단속기록이 없습니다.")
    else:
        st.info("저장된 단속기록이 없습니다.")


# =========================================================
# 2. 차량 등록 관리 탭
# =========================================================
with tab2:
    st.subheader("1. 신규차량 등록")

    with st.form("new_vehicle_form"):
        col1, col2 = st.columns(2)

        with col1:
            new_dept = st.text_input("부서명")
            new_rank = st.text_input("직급")
            new_name = st.text_input("성명")
            new_phone = st.text_input("연락처")

        with col2:
            new_car_no = st.text_input("차량번호")
            new_car_type = st.text_input("차종")
            new_day = st.selectbox("5부제요일", ["", "월", "화", "수", "목", "금"])

        submitted_new = st.form_submit_button("신규차량 등록")

        if submitted_new:
            if not new_car_no.strip():
                st.error("차량번호는 반드시 입력해야 합니다.")
            elif (vehicles["차량번호"] == new_car_no.strip()).any():
                st.error("이미 등록된 차량번호입니다.")
            else:
                new_row = pd.DataFrame([{
                    "부서명": new_dept.strip(),
                    "직급": new_rank.strip(),
                    "성명": new_name.strip(),
                    "연락처": new_phone.strip(),
                    "차량번호": new_car_no.strip(),
                    "차종": new_car_type.strip(),
                    "5부제요일": new_day.strip(),
                    "차량번호_뒤4자리": new_car_no.strip()[-4:]
                }])

                updated = pd.concat([vehicles, new_row], ignore_index=True)
                save_vehicle_data(updated)
                st.success("신규차량이 등록되었습니다.")
                st.rerun()

    st.divider()
    st.subheader("2. 등록차량 수정")

    if len(vehicles) == 0:
        st.info("수정할 등록차량이 없습니다.")
    else:
        vehicle_labels = [
            f"{i} / {row['부서명']} / {row['성명']} / {row['차량번호']} / {row['차종']}"
            for i, row in vehicles.reset_index(drop=True).iterrows()
        ]

        selected_edit_label = st.selectbox("수정할 차량 선택", vehicle_labels)
        selected_edit_index = int(selected_edit_label.split(" / ")[0])
        edit_row = vehicles.reset_index(drop=True).iloc[selected_edit_index]

        with st.form("edit_vehicle_form"):
            col3, col4 = st.columns(2)

            with col3:
                edit_dept = st.text_input("부서명", value=edit_row["부서명"])
                edit_rank = st.text_input("직급", value=edit_row["직급"])
                edit_name = st.text_input("성명", value=edit_row["성명"])
                edit_phone = st.text_input("연락처", value=edit_row["연락처"])

            with col4:
                edit_car_no = st.text_input("차량번호", value=edit_row["차량번호"])
                edit_car_type = st.text_input("차종", value=edit_row["차종"])
                day_options = ["", "월", "화", "수", "목", "금"]
                current_day = edit_row["5부제요일"] if edit_row["5부제요일"] in day_options else ""
                edit_day = st.selectbox("5부제요일", day_options, index=day_options.index(current_day))

            submitted_edit = st.form_submit_button("수정 반영")

            if submitted_edit:
                updated = vehicles.reset_index(drop=True).copy()
                duplicate_check = updated.drop(index=selected_edit_index)

                if edit_car_no.strip() == "":
                    st.error("차량번호는 반드시 입력해야 합니다.")
                elif (duplicate_check["차량번호"] == edit_car_no.strip()).any():
                    st.error("다른 차량과 차량번호가 중복됩니다.")
                else:
                    updated.loc[selected_edit_index, "부서명"] = edit_dept.strip()
                    updated.loc[selected_edit_index, "직급"] = edit_rank.strip()
                    updated.loc[selected_edit_index, "성명"] = edit_name.strip()
                    updated.loc[selected_edit_index, "연락처"] = edit_phone.strip()
                    updated.loc[selected_edit_index, "차량번호"] = edit_car_no.strip()
                    updated.loc[selected_edit_index, "차종"] = edit_car_type.strip()
                    updated.loc[selected_edit_index, "5부제요일"] = edit_day.strip()
                    updated.loc[selected_edit_index, "차량번호_뒤4자리"] = edit_car_no.strip()[-4:]

                    save_vehicle_data(updated)
                    st.success("차량 정보가 수정 반영되었습니다.")
                    st.rerun()

    st.divider()
    st.subheader("3. 등록차량 삭제")

    vehicles_for_delete = load_vehicle_data()
    if len(vehicles_for_delete) == 0:
        st.info("삭제할 등록차량이 없습니다.")
    else:
        delete_labels = [
            f"{i} / {row['부서명']} / {row['성명']} / {row['차량번호']} / {row['차종']}"
            for i, row in vehicles_for_delete.reset_index(drop=True).iterrows()
        ]

        selected_delete_label = st.selectbox("삭제할 차량 선택", delete_labels)
        selected_delete_index = int(selected_delete_label.split(" / ")[0])

        st.warning("삭제 후에는 해당 차량이 등록차량 목록에서 제거됩니다.")

        if st.button("선택 차량 삭제"):
            updated_delete = vehicles_for_delete.reset_index(drop=True).drop(index=selected_delete_index).reset_index(drop=True)
            save_vehicle_data(updated_delete)
            st.success("선택한 차량이 삭제되었습니다.")
            st.rerun()

    st.divider()
    st.subheader("4. 엑셀 일괄 업로드 / 수정")

    template_df = get_vehicle_template_df()
    st.download_button(
        label="차량 일괄업로드 엑셀 양식 다운로드",
        data=dataframe_to_excel_bytes(template_df),
        file_name="vehicle_bulk_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    bulk_file = st.file_uploader(
        "엑셀 파일 업로드 (.xlsx)",
        type=["xlsx"],
        key="bulk_vehicle_upload"
    )

    if bulk_file is not None:
        try:
            upload_df = pd.read_excel(bulk_file, dtype=str).fillna("")
            st.write("업로드 미리보기")
            st.dataframe(upload_df, use_container_width=True)

            if st.button("엑셀 반영 실행"):
                refreshed = load_vehicle_data()
                merged_df, inserted_count, updated_count = bulk_upsert_vehicles(refreshed, upload_df)
                save_vehicle_data(merged_df)
                st.success(f"엑셀 반영 완료: 신규 {inserted_count}건, 수정 {updated_count}건")
                st.rerun()

        except Exception as e:
            st.error(f"엑셀 업로드 처리 중 오류가 발생했습니다: {e}")

    st.divider()
    st.subheader("5. 현재 등록차량 현황")
    current_vehicle_df = load_vehicle_data()
    st.dataframe(current_vehicle_df, use_container_width=True)

    if len(current_vehicle_df) > 0:
        st.download_button(
            label="현재 등록차량 엑셀 다운로드",
            data=dataframe_to_excel_bytes(current_vehicle_df.drop(columns=["차량번호_뒤4자리"], errors="ignore")),
            file_name="registered_vehicles.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )