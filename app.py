import io
import re
import time
from datetime import datetime, date
import requests
import pandas as pd
import streamlit as st
from googleapiclient.discovery import build

# --- Page Config ---
st.set_page_config(page_title="YouTube Transcript Tracker", layout="wide")

# --- API Keys (Reads from st.secrets, falls back to sidebar input) ---
st.sidebar.header("API Configuration")

default_yt_key = st.secrets.get("YOUTUBE_API_KEY", "") if hasattr(st, "secrets") else ""
default_tf_key = st.secrets.get("TRANSCRIPT_API_KEY", "") if hasattr(st, "secrets") else ""

YOUTUBE_API_KEY = st.sidebar.text_input("YouTube Data API Key", value=default_yt_key, type="password")
TRANSCRIPT_API_KEY = st.sidebar.text_input("Transcript Fetch API Key", value=default_tf_key, type="password")
DELAY_SECONDS = st.sidebar.number_input("Delay between requests (sec)", min_value=0.0, value=6.5, step=0.5, help="6.5s stays under the 10 req/min free-tier limit.")


# --- Helper Functions ---
def resolve_channel_id(youtube, raw_value):
    val = str(raw_value).strip()
    if not val or val.lower() == "nan":
        return None
    if val.startswith("UC") and "/" not in val:
        return val
    try:
        if "@" in val:
            handle = "@" + val.split("@")[-1].split("/")[0]
            res = youtube.channels().list(part="id", forHandle=handle).execute()
            if res.get("items"):
                return res["items"][0]["id"]
        elif "/channel/" in val:
            return val.split("/channel/")[-1].split("/")[0]
    except Exception:
        return None
    return val


def get_channel_videos(youtube, channel_id, after_dt, before_dt):
    videos = []
    try:
        res = youtube.channels().list(part="contentDetails", id=channel_id).execute()
        if not res.get("items"):
            return videos

        uploads_playlist = res["items"][0]["contentDetails"]["relatedPlaylists"]["uploads"]
        next_page = None

        while True:
            res = youtube.playlistItems().list(
                part="snippet",
                playlistId=uploads_playlist,
                maxResults=50,
                pageToken=next_page,
            ).execute()
            items = res.get("items", [])
            if not items:
                break

            oldest_in_page = None
            for item in items:
                pub_str = item["snippet"]["publishedAt"]
                pub_dt = datetime.strptime(pub_str, "%Y-%m-%dT%H:%M:%SZ")
                oldest_in_page = pub_dt

                if after_dt <= pub_dt <= before_dt:
                    vid_id = item["snippet"]["resourceId"]["videoId"]
                    videos.append({
                        "Channel_ID": channel_id,
                        "Video_ID": vid_id,
                        "Title": item["snippet"].get("title", ""),
                        "Published_Date": pub_dt.strftime("%Y-%m-%d"),
                        "Video_URL": f"https://youtu.be/{vid_id}",
                    })

            if oldest_in_page and oldest_in_page < after_dt:
                break

            next_page = res.get("nextPageToken")
            if not next_page:
                break
    except Exception:
        pass
    return videos


def scan_video_transcript(video_id, api_key, pattern):
    url = "https://transcriptfetch.com/api/v2/transcripts/video"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    try:
        res = requests.post(
            url,
            headers=headers,
            json={"video": f"https://youtu.be/{video_id}", "timestamps": True},
            timeout=60,
        )
        payload = res.json()

        if not res.ok or not payload.get("ok"):
            err_msg = payload.get("error", f"HTTP {res.status_code}")
            raise RuntimeError(str(err_msg))

        segments = payload.get("data", {}).get("segments", [])
        total_hits = 0
        hit_timestamps, hit_snippets = [], []

        for seg in segments:
            text = seg.get("text", "")
            hits = pattern.findall(text)
            if hits:
                total_hits += len(hits)
                s = int(float(seg.get("start", 0)))
                ts = f"{s // 3600:02d}:{(s % 3600) // 60:02d}:{s % 60:02d}"
                hit_timestamps.append(ts)
                hit_snippets.append(f"[{ts}] {text}")

        return {
            "count": total_hits,
            "timestamps": ", ".join(hit_timestamps),
            "snippets": " | ".join(hit_snippets),
            "status": "OK",
        }
    except Exception as e:
        return {
            "count": 0,
            "timestamps": "",
            "snippets": "",
            "status": f"Error: {e}",
        }


def to_excel_bytes(df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    buffer.seek(0)
    return buffer


# --- Main UI ---
st.title("YouTube Transcript Keyword Tracker")
st.write("Upload an Excel file with YouTube Channel IDs in one column, pick a date range, and scan transcripts for keyword mentions.")
st.write("---")

uploaded_file = st.file_uploader("Upload Excel File (.xlsx)", type=["xlsx"])

col1, col2 = st.columns(2)
with col1:
    start_date = st.date_input("Start Date", value=date(2026, 12, 1))
with col2:
    end_date = st.date_input("End Date", value=date.today())

keywords_raw = st.text_input(
    "Keywords (comma-separated)",
    value="CoinDCX, Coin DCX, कॉइन डीसीएक्स",
)

if uploaded_file is not None:
    input_df = pd.read_excel(uploaded_file)
    channel_col = input_df.columns[0]
    raw_channels = input_df[channel_col].dropna().astype(str).str.strip().unique().tolist()
    st.caption(f"Loaded **{len(raw_channels)}** unique channels from column `{channel_col}`.")

    if st.button("Run Transcript Scan", type="primary"):
        if not YOUTUBE_API_KEY or not TRANSCRIPT_API_KEY:
            st.error("Please enter both your YouTube Data API Key and Transcript Fetch API Key in the sidebar.")
            st.stop()

        keywords = [k.strip() for k in keywords_raw.split(",") if k.strip()]
        if not keywords:
            st.error("Please enter at least one keyword.")
            st.stop()

        label = keywords[0]
        count_col = f"{label} Count"
        escaped_terms = [re.escape(k) for k in keywords]
        pattern = re.compile(r"(?<!\w)(" + "|".join(escaped_terms) + r")(?!\w)", re.IGNORECASE)

        start_dt = datetime.combine(start_date, datetime.min.time())
        end_dt = datetime.combine(end_date, datetime.max.time())

        youtube = build("youtube", "v3", developerKey=YOUTUBE_API_KEY)

        # Step 1: Collect videos from all channels
        all_videos = []
        status_box = st.empty()
        progress_bar = st.progress(0)

        for i, ch in enumerate(raw_channels):
            status_box.info(f"Fetching videos for channel {i + 1}/{len(raw_channels)}: `{ch}`")
            ch_id = resolve_channel_id(youtube, ch)
            if ch_id:
                vids = get_channel_videos(youtube, ch_id, start_dt, end_dt)
                all_videos.extend(vids)
            progress_bar.progress((i + 1) / len(raw_channels))

        if not all_videos:
            status_box.warning("No videos found across these channels in the selected date range.")
            st.stop()

        # Step 2: Scan transcripts
        results_df = pd.DataFrame(all_videos)
        results_df[count_col] = 0
        results_df["Timestamps"] = ""
        results_df["Matched Snippets"] = ""
        results_df["Status"] = ""

        total_videos = len(results_df)
        progress_bar.progress(0)

        for idx in range(total_videos):
            vid = results_df.at[idx, "Video_ID"]
            status_box.info(f"Scanning transcript {idx + 1}/{total_videos}: `{vid}`")

            res = scan_video_transcript(vid, TRANSCRIPT_API_KEY, pattern)
            results_df.at[idx, count_col] = res["count"]
            results_df.at[idx, "Timestamps"] = res["timestamps"]
            results_df.at[idx, "Matched Snippets"] = res["snippets"]
            results_df.at[idx, "Status"] = res["status"]

            progress_bar.progress((idx + 1) / total_videos)

            if idx < total_videos - 1 and DELAY_SECONDS > 0:
                time.sleep(DELAY_SECONDS)

        status_box.success(f"Completed: {(results_df['Status'] == 'OK').sum()}/{total_videos} videos scanned.")
        st.session_state["results_df"] = results_df
        st.session_state["count_col"] = count_col

# --- Display Results & Download ---
if "results_df" in st.session_state:
    df_out = st.session_state["results_df"]
    count_col = st.session_state["count_col"]

    st.write("---")
    k1, k2, k3 = st.columns(3)
    k1.metric("Total Videos Scanned", len(df_out))
    k2.metric("Videos with Mentions", int((df_out[count_col] > 0).sum()))
    k3.metric("Total Mentions", int(df_out[count_col].sum()))

    st.dataframe(df_out, use_container_width=True)

    st.download_button(
        label="Download Results (.xlsx)",
        data=to_excel_bytes(df_out),
        file_name="final_tracked_results.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
