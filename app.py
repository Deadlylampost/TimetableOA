import io
import json
import datetime
from collections import defaultdict

import pandas as pd
import streamlit as st

# ------------------------------ App Config ------------------------------
st.set_page_config(page_title="Learning Mentor Scheduler", layout="wide")

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
PERIODS = ["P1", "P2", "P3", "P4", "P5", "P6", "P7"]

# ------------------------------ Helpers ------------------------------
def extract_from_csv(csv_file):
    df_raw = pd.read_csv(csv_file)
    df_raw.columns = [col.strip() for col in df_raw.columns]
    df_raw = df_raw[df_raw["Period"].astype(str).isin(['1','2','3','4','5','6','7'])]

    records = []
    for _, row in df_raw.iterrows():
        raw_name = str(row["LegalFullName"]).strip()
        if "," in raw_name:
            last, first = raw_name.split(",", 1)
            name = f"{first.strip()} {last.strip()}"
        else:
            name = raw_name

        day_map = {'Mon':'Monday','Tue':'Tuesday','Wed':'Wednesday','Thu':'Thursday','Fri':'Friday'}
        raw_day = str(row["WeekDayName"]).strip()
        day = day_map.get(raw_day, raw_day)

        period = f"P{int(row['Period'])}"
        lesson = str(row["ClassName"]).strip()
        room   = str(row["Location"]).strip()

        records.append({
            "Pupil": name,
            "Day": day,
            "Period": period,
            "Lesson Name": lesson,
            "Room": room,
            "Teacher": ""
        })

    df_final = pd.DataFrame(records)
    if df_final.empty:
        raise ValueError("No valid lessons found after filtering.")
    return df_final


def get_room_for(df, pupil, day, period):
    m = df[(df["Pupil"] == pupil) & (df["Day"] == day) & (df["Period"] == period)]
    if m.empty:
        return "", ""
    return m.iloc[0]["Room"], m.iloc[0]["Lesson Name"]


def assign_mentor_to_room_group(df, mentor_sessions, day, period, mentor, anchor_pupil):
    """Assign mentor to ALL pupils who share the same Day+Period+Room as the anchor pupil."""
    row = df[(df["Pupil"] == anchor_pupil) & (df["Day"] == day) & (df["Period"] == period)]
    if row.empty:
        return
    room = row.iloc[0]["Room"]
    same_room_pupils = df[(df["Day"] == day) & (df["Period"] == period) & (df["Room"] == room)]["Pupil"].unique()
    for p in same_room_pupils:
        mentor_sessions[(p, day, period)] = mentor


def clear_mentor_slot(mentor_sessions, mentor, day, period):
    """Remove ALL of this mentor's assignments at a specific day/period."""
    to_del = [k for k, v in mentor_sessions.items() if v == mentor and k[1] == day and k[2] == period]
    for k in to_del:
        mentor_sessions.pop(k, None)


def compute_slot_conflicts(df, mentor_sessions, mentor, day, period, target_room):
    """Return a list of (pupil, room) where mentor is already in a DIFFERENT room same slot."""
    conflicts = []
    for (p, d, pd), m in mentor_sessions.items():
        if m == mentor and d == day and pd == period:
            r, _ = get_room_for(df, p, day, period)
            if r != target_room:
                conflicts.append((p, r))
    return conflicts


def build_dashboard_df(df, mentor_sessions, day):
    rows = []
    for (pupil, d, period), mentor in mentor_sessions.items():
        if d != day:
            continue
        match = df[(df["Pupil"] == pupil) & (df["Day"] == d) & (df["Period"] == period)]
        lesson = match.iloc[0]["Lesson Name"] if not match.empty else ""
        room   = match.iloc[0]["Room"] if not match.empty else ""
        rows.append({"Mentor": mentor, "Period": period, "Pupil": pupil, "Lesson": lesson, "Room": room})
    if not rows:
        return pd.DataFrame(columns=["Mentor", "Period", "Pupil", "Lesson", "Room"])
    return pd.DataFrame(rows).sort_values(["Mentor", "Period", "Pupil"])


def build_tracker_df(df, mentor_sessions):
    # Build an index: mentor -> {(day, period): set(rooms)}
    mp_index = defaultdict(lambda: defaultdict(set))
    for (pupil, day, period), mentor in mentor_sessions.items():
        mrow = df[(df["Pupil"] == pupil) & (df["Day"] == day) & (df["Period"] == period)]
        room = mrow.iloc[0]["Room"] if not mrow.empty else ""
        mp_index[mentor][(day, period)].add(room)

    out = []
    for (pupil, day, period), mentor in sorted(mentor_sessions.items()):
        match = df[(df["Pupil"] == pupil) & (df["Day"] == day) & (df["Period"] == period)]
        lesson = match.iloc[0]["Lesson Name"] if not match.empty else ""
        room   = match.iloc[0]["Room"] if not match.empty else ""
        rooms_for_slot = mp_index.get(mentor, {}).get((day, period), set())
        clash = "YES" if len(rooms_for_slot) > 1 else ""
        out.append({"Day": day, "Period": period, "Mentor": mentor, "Pupil": pupil, "Lesson": lesson, "Room": room, "Clash": clash})
    if not out:
        return pd.DataFrame(columns=["Day","Period","Mentor","Pupil","Lesson","Room","Clash"])
    return pd.DataFrame(out).sort_values(["Mentor","Day","Period","Pupil"])


def build_excel_bytes(tracker_df):
    if tracker_df is None or tracker_df.empty:
        return None
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        workbook = writer.book
        days = DAYS
        periods = PERIODS

        for mentor in sorted(tracker_df["Mentor"].dropna().unique()):
            df_m = tracker_df[tracker_df["Mentor"] == mentor]
            # grid table
            table = pd.DataFrame(index=periods, columns=days).fillna("")
            # group by Day+Period+Room, build "Pupil1, Pupil2\nLesson\nRoom"
            if not df_m.empty:
                for (d, pd_slot, room), grp in df_m.groupby(["Day", "Period", "Room"], dropna=False):
                    pupils = ", ".join(sorted(grp["Pupil"].unique()))
                    lesson = grp["Lesson"].iloc[0] if not grp.empty else ""
                    block = pupils
                    if lesson:
                        block += f"\n{lesson}"
                    if room:
                        block += f"\n{room}"
                    existing = table.at[pd_slot, d]
                    table.at[pd_slot, d] = (existing + ("\n\n" if existing else "") + block).strip()

            sheet = mentor[:31]
            table.to_excel(writer, sheet_name=sheet, startrow=1)
            ws = writer.sheets[sheet]

            header_fmt = workbook.add_format({'bold': True, 'font_size': 14, 'align': 'center', 'valign': 'vcenter'})
            ws.merge_range(0, 0, 0, len(days), mentor, header_fmt)

            col_fmt = workbook.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter', 'border': 1})
            for col_num, col_name in enumerate(["Period"] + days):
                ws.write(1, col_num, col_name, col_fmt)

            cell_fmt = workbook.add_format({'text_wrap': True, 'align': 'center', 'valign': 'center', 'border': 1})
            for i, per in enumerate(periods, start=2):
                ws.set_row(i, 48)
                ws.write(i, 0, per, cell_fmt)
                for j, d in enumerate(days, start=1):
                    ws.write(i, j, table.at[per, d], cell_fmt)

            ws.set_column(0, 0, 10)
            ws.set_column(1, len(days), 30)
    out.seek(0)
    return out


def detect_room_changes(old_df, new_df):
    """Return dataframe of rows where Room changed for the same Pupil+Day+Period+Lesson."""
    if old_df is None or old_df.empty:
        return pd.DataFrame(columns=["Pupil","Day","Period","Lesson Name","Room_old","Room_new"])
    merged = pd.merge(
        old_df, new_df,
        on=["Pupil","Day","Period","Lesson Name"],
        suffixes=("_old", "_new"),
        how="inner"
    )
    changes = merged[merged["Room_old"] != merged["Room_new"]].copy()
    return changes[["Pupil","Day","Period","Lesson Name","Room_old","Room_new"]]


# ------------------------------ Session State ------------------------------
if "df" not in st.session_state: st.session_state.df = pd.DataFrame()
if "prev_df" not in st.session_state: st.session_state.prev_df = pd.DataFrame()
if "mentors" not in st.session_state: st.session_state.mentors = []
if "mentor_sessions" not in st.session_state: st.session_state.mentor_sessions = {}  # (pupil, day, period) -> mentor

# pending conflict when clicking timetable cell
if "pending_conflict" not in st.session_state: st.session_state.pending_conflict = None

# room change actions cache
if "room_changes" not in st.session_state: st.session_state.room_changes = pd.DataFrame()
if "room_change_actions" not in st.session_state: st.session_state.room_change_actions = {}  # (pupil, day, period) -> 'allocate'|'remove'|'cancel'

# ------------------------------ Sidebar: Data + Mentors + Save/Load ------------------------------
with st.sidebar:
    st.header("Data")
    csv_up = st.file_uploader("Upload timetable CSV", type=["csv"], key="csv_up")
    if csv_up is not None:
        new_df = extract_from_csv(csv_up)
        # detect room changes vs previous df
        changes = detect_room_changes(st.session_state.df, new_df)
        st.session_state.room_changes = changes
        st.session_state.prev_df = st.session_state.df.copy()
        st.session_state.df = new_df  # load new timetable into app
        if not changes.empty:
            st.info(f"Detected {len(changes)} room change(s). See 'Room Changes' section in the Timetable tab.")

    st.divider()
    st.header("Mentors")
    new_m = st.text_input("Add mentor")
    if st.button("Add mentor"):
        if new_m and new_m not in st.session_state.mentors:
            st.session_state.mentors.append(new_m)
            st.success(f"Added mentor: {new_m}")

    st.divider()
    st.header("Save / Load Progress")
    # Save progress -> JSON download
    def build_state_json():
        payload = {
            "mentor_sessions": list(st.session_state.mentor_sessions.items()),
            "mentors": st.session_state.mentors,
            "csv_backup": st.session_state.df.to_dict(orient="records")
        }
        return json.dumps(payload, indent=2).encode("utf-8")

    st.download_button(
        "Download progress (JSON)",
        data=build_state_json() if not st.session_state.df.empty else b"{}",
        file_name="mentor_scheduler_save.json",
        mime="application/json",
        disabled=st.session_state.df.empty
    )

    json_up = st.file_uploader("Load progress JSON", type=["json"], key="json_up")
    if json_up is not None:
        try:
            state = json.load(json_up)
            st.session_state.mentor_sessions = {tuple(k): v for k, v in state.get("mentor_sessions", [])}
            st.session_state.mentors = state.get("mentors", [])
            st.session_state.df = pd.DataFrame(state.get("csv_backup", []))
            st.success("Loaded progress.")
        except Exception as e:
            st.error(f"Failed to load save file: {e}")


# ------------------------------ Tabs ------------------------------
tabs = st.tabs(["Dashboard", "Timetable", "Master Tracker", "Mentor Timetables"])

# ------------------------------ Dashboard ------------------------------
with tabs[0]:
    st.subheader("Dashboard")
    today = datetime.datetime.today().strftime("%A")
    default_day = DAYS.index(today) if today in DAYS else 0
    dash_day = st.selectbox("Select day", DAYS, index=default_day, key="dash_day")
    dash_df = build_dashboard_df(st.session_state.df, st.session_state.mentor_sessions, dash_day)
    st.dataframe(dash_df, use_container_width=True)

# ------------------------------ Timetable ------------------------------
with tabs[1]:
    st.subheader("Timetable")

    df = st.session_state.df
    if df.empty:
        st.info("Upload a timetable CSV in the sidebar to get started.")
    else:
        c1, c2 = st.columns([2,2])
        with c1:
            pupil = st.selectbox("Select Pupil", sorted(df["Pupil"].unique()), key="tt_pupil")
        with c2:
            mentor = st.selectbox("Mentor", st.session_state.mentors, key="tt_mentor", placeholder="Add a mentor in the sidebar")

        # ---- Room changes UI (summary + per-change actions) ----
        with st.expander("Room Changes (from last load)"):
            changes = st.session_state.room_changes
            if changes is None or changes.empty:
                st.write("No room changes detected.")
            else:
                # Summary table
                show_cols = changes.rename(columns={
                    "Lesson Name": "Lesson",
                    "Room_old": "Old Room",
                    "Room_new": "New Room"
                })[["Pupil","Day","Period","Lesson","Old Room","New Room"]]
                st.dataframe(show_cols, use_container_width=True, hide_index=True)

                st.markdown("**Actions for room changes where a mentor is already assigned:**")
                for idx, row in changes.iterrows():
                    key = (row["Pupil"], row["Day"], row["Period"])
                    assigned_mentor = st.session_state.mentor_sessions.get(key)
                    if not assigned_mentor:
                        continue
                    act_key = f"rc_act_{row['Pupil']}_{row['Day']}_{row['Period']}"
                    choice = st.selectbox(
                        f"{row['Pupil']} {row['Day']} {row['Period']} ({assigned_mentor}): {row['Room_old']} → {row['Room_new']}",
                        ["Cancel", "Allocate mentor to new room", "Remove mentor"],
                        key=act_key
                    )
                    st.session_state.room_change_actions[key] = (
                        "allocate" if choice.startswith("Allocate") else
                        "remove" if choice.startswith("Remove") else
                        "cancel"
                    )

                if st.button("Apply room change actions"):
                    # Process chosen actions against CURRENT df (already set to the new_df in sidebar)
                    for key, action in list(st.session_state.room_change_actions.items()):
                        if action == "cancel":
                            continue
                        pupil_k, day_k, period_k = key
                        mentor_k = st.session_state.mentor_sessions.get(key)
                        if not mentor_k:
                            continue
                        if action == "allocate":
                            st.session_state.mentor_sessions.pop(key, None)
                            assign_mentor_to_room_group(
                                st.session_state.df,
                                st.session_state.mentor_sessions,
                                day_k, period_k, mentor_k, pupil_k
                            )
                        elif action == "remove":
                            st.session_state.mentor_sessions.pop(key, None)
                    st.session_state.room_change_actions.clear()
                    st.success("Room change actions applied.")
        
        st.markdown("")

        # ---- Pending clash resolution banner ----
        pc = st.session_state.pending_conflict
        if pc:
            with st.container(border=True):
                st.markdown(f"**Mentor already assigned at {pc['day']} {pc['period']}**")
                st.write(f"Mentor: {pc['mentor']}")
                st.write("Existing pupils/rooms at this slot:")
                st.write(", ".join([f"{p} (Room {r})" for p, r in pc["conflicts"]]))
                colA, colB, colC = st.columns(3)
                if colA.button("Replace child"):
                    clear_mentor_slot(st.session_state.mentor_sessions, pc["mentor"], pc["day"], pc["period"])
                    assign_mentor_to_room_group(st.session_state.df, st.session_state.mentor_sessions, pc["day"], pc["period"], pc["mentor"], pc["pupil"])
                    st.session_state.pending_conflict = None
                    st.success("Replaced existing assignment with this class.")
                if colB.button("Add to support"):
                    assign_mentor_to_room_group(st.session_state.df, st.session_state.mentor_sessions, pc["day"], pc["period"], pc["mentor"], pc["pupil"])
                    st.session_state.pending_conflict = None
                    st.success("Added this class; mentor is now double-booked for this slot.")
                if colC.button("Cancel"):
                    st.session_state.pending_conflict = None

        # ---- Timetable grid for selected pupil ----
        st.markdown("### Pupil timetable")
        # Build a quick lookup for the selected pupil
        pupil_rows = df[df["Pupil"] == pupil]
        # Grid header
        hdr = st.columns([1] + [1]*len(DAYS))
        hdr[0].markdown("**Period/Day**")
        for j, day in enumerate(DAYS, start=1):
            hdr[j].markdown(f"**{day}**")

        for i, period in enumerate(PERIODS):
            row_cols = st.columns([1] + [1]*len(DAYS))
            row_cols[0].markdown(f"**{period}**")
            for j, day in enumerate(DAYS, start=1):
                # Find lesson + room
                match = pupil_rows[(pupil_rows["Day"] == day) & (pupil_rows["Period"] == period)]
                if match.empty:
                    row_cols[j].button("—", key=f"btn_{day}_{period}_disabled", disabled=True)
                    continue
                lesson = match.iloc[0]["Lesson Name"]
                room = match.iloc[0]["Room"]
                label = f"{lesson}\n{room}" if room else lesson

                # Add mentor tag & colour hint
                key = (pupil, day, period)
                assigned = st.session_state.mentor_sessions.get(key)
                if assigned:
                    label = f"{label}\n[Mentor: {assigned}]"

                if row_cols[j].button(label, key=f"btn_{day}_{period}"):
                    # Toggle
                    if assigned:
                        # Remove entire room group assignment at this slot
                        # Identify the room group for anchor pupil
                        same_room = df[(df["Day"] == day) & (df["Period"] == period) & (df["Room"] == room)]["Pupil"].unique()
                        for p in same_room:
                            st.session_state.mentor_sessions.pop((p, day, period), None)
                        st.success("Removed mentor assignment for this room/slot.")
                    else:
                        if not mentor:
                            st.warning("Pick a mentor (top of tab) before assigning.")
                        else:
                            target_room, _ = get_room_for(df, pupil, day, period)
                            conflicts = compute_slot_conflicts(df, st.session_state.mentor_sessions, mentor, day, period, target_room)
                            if conflicts:
                                st.session_state.pending_conflict = {
                                    "pupil": pupil,
                                    "day": day,
                                    "period": period,
                                    "mentor": mentor,
                                    "conflicts": conflicts
                                }
                            else:
                                assign_mentor_to_room_group(df, st.session_state.mentor_sessions, day, period, mentor, pupil)
                                st.success("Assigned mentor to this class (room group).")

# ------------------------------ Master Tracker ------------------------------
with tabs[2]:
    st.subheader("Master Tracker")
    tracker_df = build_tracker_df(st.session_state.df, st.session_state.mentor_sessions)
    st.dataframe(tracker_df, use_container_width=True, hide_index=True)

    st.markdown("#### Export Staff Timetable (per mentor)")
    excel_bytes = build_excel_bytes(tracker_df)
    st.download_button(
        "Download Excel",
        data=excel_bytes,
        file_name="staff_timetable.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disabled=(excel_bytes is None)
    )

# ------------------------------ Mentor Timetables ------------------------------
with tabs[3]:
    st.subheader("Mentor Timetables")
    mentor_sel = st.selectbox("Select Mentor", st.session_state.mentors, key="ment_view_sel", placeholder="Add a mentor in the sidebar")
    if mentor_sel:
        # Build (day, period) -> blocks (one per room): "Pupil1, Pupil2\nLesson\nRoom"
        slot_map = defaultdict(list)
        for (pupil, day, period), m in st.session_state.mentor_sessions.items():
            if m != mentor_sel:
                continue
            match = st.session_state.df[(st.session_state.df["Pupil"] == pupil) & (st.session_state.df["Day"] == day) & (st.session_state.df["Period"] == period)]
            lesson = match.iloc[0]["Lesson Name"] if not match.empty else ""
            room = match.iloc[0]["Room"] if not match.empty else ""
            # group by room inside a slot
            slot_map[(day, period, room)].append((pupil, lesson, room))

        # Build combined text per (day, period)
        cell_text = defaultdict(list)
        for (day, period, room), items in slot_map.items():
            pupils_sorted = ", ".join(sorted([p for (p, _, _) in items]))
            lesson = items[0][1] if items else ""
            block = pupils_sorted
            if lesson:
                block += f"\n{lesson}"
            if room:
                block += f"\n{room}"
            cell_text[(day, period)].append(block)

        # Grid header
        hdr = st.columns([1] + [1]*len(DAYS))
        hdr[0].markdown("**Period/Day**")
        for j, day in enumerate(DAYS, start=1):
            hdr[j].markdown(f"**{day}**")

        for period in PERIODS:
            row_cols = st.columns([1] + [1]*len(DAYS))
            row_cols[0].markdown(f"**{period}**")
            for j, day in enumerate(DAYS, start=1):
                blocks = cell_text.get((day, period), [])
                text = "\n\n".join(blocks) if blocks else ""
                row_cols[j].markdown(f"<pre style='white-space:pre-wrap'>{text}</pre>", unsafe_allow_html=True)
    else:
        st.info("Pick a mentor to view their timetable.")
