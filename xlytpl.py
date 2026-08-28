import os
import re
import time
import pandas as pd

from googleapiclient.discovery import build
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials

# --------------------------------------------------
# CONFIG
# --------------------------------------------------

EXCEL_FILE = r"The Great Taste Tracker 1.xlsx"

OUTPUT_FILE = "results.xlsx"

PLAYLIST_TITLE = "The Great Taste Tracker"
PLAYLIST_DESCRIPTION = "Generated from The Great Taste Tracker workbook"

PLAYLIST_PRIVACY = "unlisted"

SCOPES = [
    "https://www.googleapis.com/auth/youtube"
]

# --------------------------------------------------
# YOUTUBE AUTH
# --------------------------------------------------

def authenticate_youtube():

    credentials = None

    if os.path.exists("token.json"):
        credentials = Credentials.from_authorized_user_file(
            "token.json",
            SCOPES
        )

    if (
        credentials
        and credentials.expired
        and credentials.refresh_token
    ):
        credentials.refresh(Request())

    if not credentials or not credentials.valid:

        flow = InstalledAppFlow.from_client_secrets_file(
            "client_secret.json",
            SCOPES
        )

        credentials = flow.run_local_server(
            port=0
        )

        with open("token.json", "w") as token:
            token.write(credentials.to_json())

    youtube = build(
        "youtube",
        "v3",
        credentials=credentials
    )

    return youtube

# --------------------------------------------------
# CLEAN TEXT
# --------------------------------------------------

def clean_text(text):

    text = str(text).lower()

    text = re.sub(
        r"[^\w\s]",
        "",
        text
    )

    text = re.sub(
        r"\s+",
        " ",
        text
    ).strip()

    return text

# --------------------------------------------------
# EXTRACT SONGS FROM TASTE TRACKER
# --------------------------------------------------

def extract_songs_from_workbook(excel_file):

    songs = []

    xls = pd.ExcelFile(excel_file)

    for sheet_name in xls.sheet_names:

        print(f"Scanning sheet: {sheet_name}")

        df = pd.read_excel(
            excel_file,
            sheet_name=sheet_name,
            header=None,
            dtype=str
        )

        for value in df.stack().dropna():

            text = str(value).strip()

            if not text:
                continue

            # skip dates like 08/25/2026
            if re.match(
                r"^\d{1,2}/\d{1,2}/\d{4}$",
                text
            ):
                continue

            # skip averages
            if "average" in text.lower():
                continue

            # skip numeric scores
            try:
                float(text)
                continue
            except:
                pass

            # Song - Artist
            if " - " in text:
                songs.append(text)
                continue

            # Song by Artist
            if re.search(
                r"\bby\b",
                text,
                re.I
            ):
                songs.append(text)
                continue

    # remove duplicates preserving order

    unique = []
    seen = set()

    for song in songs:

        key = song.lower().strip()

        if key not in seen:
            seen.add(key)
            unique.append(song)

    return unique

# --------------------------------------------------
# PARSE SONG / ARTIST
# --------------------------------------------------

def split_song_artist(song_text):

    song_text = str(song_text).strip()

    if " - " in song_text:

        parts = song_text.split(
            " - ",
            1
        )

        return (
            parts[0].strip(),
            parts[1].strip()
        )

    by_match = re.split(
        r"\bby\b",
        song_text,
        maxsplit=1,
        flags=re.I
    )

    if len(by_match) == 2:
        return (
            by_match[0].strip(),
            by_match[1].strip()
        )

    return (
        song_text,
        None
    )

# --------------------------------------------------
# SEARCH YOUTUBE
# --------------------------------------------------

def search_youtube(
    youtube,
    song,
    artist=None
):

    if artist:
        query = f"{song} {artist}"
    else:
        query = song

    print(f"Searching: {query}")

    response = youtube.search().list(
        part="snippet",
        q=query,
        type="video",
        maxResults=10
    ).execute()

    results = response.get(
        "items",
        []
    )

    if not results:
        return None

    song_clean = clean_text(song)

    artist_clean = ""

    if artist:
        artist_clean = clean_text(artist)

    best_result = None
    best_score = -1

    for result in results:

        title = result["snippet"]["title"]

        channel = result["snippet"]["channelTitle"]

        title_clean = clean_text(title)

        channel_clean = clean_text(channel)

        score = 0

        if song_clean in title_clean:
            score += 10

        if (
            artist_clean
            and artist_clean in title_clean
        ):
            score += 10

        if (
            artist_clean
            and artist_clean in channel_clean
        ):
            score += 5

        for keyword in [
            "official",
            "audio",
            "topic",
            "vevo",
            "music"
        ]:
            if keyword in title.lower():
                score += 1

        if score > best_score:

            best_score = score

            best_result = result

    return best_result

# --------------------------------------------------
# CREATE PLAYLIST
# --------------------------------------------------

def create_playlist(
    youtube,
    title,
    description,
    privacy
):

    request = youtube.playlists().insert(
        part="snippet,status",
        body={
            "snippet": {
                "title": title,
                "description": description
            },
            "status": {
                "privacyStatus": privacy
            }
        }
    )

    response = request.execute()

    return response["id"]

# --------------------------------------------------
# ADD VIDEO TO PLAYLIST
# --------------------------------------------------

def add_video_to_playlist(
    youtube,
    playlist_id,
    video_id
):

    request = youtube.playlistItems().insert(
        part="snippet",
        body={
            "snippet": {
                "playlistId": playlist_id,
                "resourceId": {
                    "kind": "youtube#video",
                    "videoId": video_id
                }
            }
        }
    )

    return request.execute()

# --------------------------------------------------
# MAIN
# --------------------------------------------------

def main():

    print("=" * 60)
    print("EXCEL -> YOUTUBE PLAYLIST")
    print("=" * 60)

    print(f"\nReading workbook:\n{EXCEL_FILE}")

    songs = extract_songs_from_workbook(
        EXCEL_FILE
    )

    if not songs:
        raise ValueError(
            "No songs found."
        )

    print(
        f"\nFound {len(songs)} unique songs"
    )

    print("\nAuthenticating...")

    youtube = authenticate_youtube()

    print("Authentication successful")

    print("\nCreating playlist...")

    playlist_id = create_playlist(
        youtube,
        PLAYLIST_TITLE,
        PLAYLIST_DESCRIPTION,
        PLAYLIST_PRIVACY
    )

    playlist_url = (
        f"https://www.youtube.com/playlist?list={playlist_id}"
    )

    print("Playlist created")
    print(playlist_url)

    output_rows = []

    total_songs = len(songs)

    for index, song_text in enumerate(songs):

        print("\n" + "-" * 60)

        song, artist = split_song_artist(
            song_text
        )

        print(
            f"{index + 1}/{total_songs}"
        )

        print(f"Song: {song}")

        if artist:
            print(f"Artist: {artist}")

        result = search_youtube(
            youtube,
            song,
            artist
        )

        if result is None:

            output_rows.append({
                "Song": song,
                "Artist": artist,
                "YouTube Title": "",
                "YouTube Channel": "",
                "YouTube URL": "",
                "Status": "Not Found"
            })

            print("NO MATCH FOUND")

            continue

        video_id = result["id"]["videoId"]

        title = result["snippet"]["title"]

        channel = result["snippet"]["channelTitle"]

        video_url = (
            f"https://www.youtube.com/watch?v={video_id}"
        )

        print(f"Match: {title}")

        try:

            add_video_to_playlist(
                youtube,
                playlist_id,
                video_id
            )

            status = "Added"

            print("Added")

        except Exception as e:

            status = f"Error: {e}"

            print(status)

        output_rows.append({
            "Song": song,
            "Artist": artist,
            "YouTube Title": title,
            "YouTube Channel": channel,
            "YouTube URL": video_url,
            "Status": status
        })

        time.sleep(0.2)

    results_df = pd.DataFrame(
        output_rows
    )

    results_df.to_excel(
        OUTPUT_FILE,
        index=False
    )

    print("\n" + "=" * 60)
    print("COMPLETE")
    print("=" * 60)

    print("\nPlaylist:")
    print(playlist_url)

    print("\nResults:")
    print(OUTPUT_FILE)

if __name__ == "__main__":
    main()