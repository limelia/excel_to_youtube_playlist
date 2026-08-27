import os
import re
import time
import pandas as pd

from googleapiclient.discovery import build
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials

EXCEL_FILE = "file"
OUTPUT_FILE = "results.xlsx"

PLAYLIST_TITLE = "song playlist"
PLAYLIST_DESCRIPTION = "the great taste tracker..."

PLAYLIST_PRIVACY = "private"

SCOPES = ["https://www.googleapis.com/auth/youtube"]

# ------
# youtube auth
# ------

def authenticate_youtube():
    credentials = None

    # reuse existing login tokens
    if os.path.exists("token.json"):
        credentials = Credentials.from_authorized_user_file(
            "token.json",
            SCOPES
        )

    # refresh expired credentials
    if credentials and credentials.expired and credentials.refresh_token:
        credentials.refresh(Request())

    # if no credentials perform login
    if not credentials or not credentials.valid:
        flow = InstalledAppFlow.from_client_secrets_file(
            "client_secret.json",
            SCOPES
        )

        credentials = flow.run_local_server(
            port=0
        )

        # save credentials once pulled
        with open("token.json", "w") as token:
            token.write(credentials.to_json())

    youtube = build(
        "youtube",
        "v3",
        credentials=credentials
    )

    return youtube

# -----
# clean up a text search
# -----

def clean_text(text):

    # normalize text
    text = str(text).lower()
    # remove punctuation
    text = re.sub(r"[^\w\s]", "", text)
    # normalize whitespace
    text = re.sub(r"\s+", " ", text).strip()

    return text

# -----
# perform youtube search
# -----

def search_youtube(youtube, song, artist=None):
    # search youtube for a song and return the best video

    if artist and str(artist).strip():
        query = f"{song} {artist} official audio"
    else:
        query = f"{song} official audio"

    print(f"Searching Youtube for {query}")

    response = youtube.search().list(
        part="snippet",
        q=query,
        type="video",
        maxResults=10
    ).execute()

    results = response.get("items", [])

    if not results:
        return None

    # find the best match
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

        # check if song name appears in title
        if song_clean in title_clean:
            score += 10
        
        # check if artist name appears in title
        if artist_clean and artist_clean in title_clean:
            score += 10

        # check if artist appears in channel name
        if artist_clean and artist_clean in channel_clean:
            score += 5

        # check for "official" sounding results lol
        keywords = [
            "official",
            "official audio",
            "topic",
            "vevo",
            "music"
        ]

        for keyword in keywords:
            if keyword in title.lower():
                score += 2
        
        if score > best_score:
            best_score = score
            best_result = result

    return best_result

# -----
# create a blank playlist on youtube
# -----

def create_playlist(youtube, title, description, privacy):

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

    reponse = request.execute()

    playlist_id = response["id"]

    return playlist_id

# -----
# add a video to the playlist
# -----

def add_video_to_playlist(youtube, playlist_id, video_id):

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

# -----
# MAIN
# -----

def main():

    print("=" * 60)
    print("excel -> yt playlist GOO")
    print("=" * 60)

    # -----
    # read excel file
    # -----

    print(f"\nReading: {EXCEL_FILE}")

    df = pd.read_excel(EXCEL_FILE)

    if "Song" not in df.columns:
        raise ValueError(
            'excel must contain a column named "Song".'
        )

    # auth
    