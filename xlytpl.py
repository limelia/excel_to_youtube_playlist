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

    # -----
    # auth
    # -----

    print("\nAuthenticating with YouTube...")
    youtube = authenticate_youtube()
    print("Authentication successful")

    # create playlist
    
    print(f"\nCreating YouTube playlist") 

    playlist_id = create_playlist(
        youtube,
        PLAYLIST_TITLE,
        PLAYLIST_DESCRIPTION,
        PLAYLIST_PRIVACY
    )

    playlist_url = (
        f"https://www.youtube.com.playlist?list={playlist_id}"
    )

    print(f"\nPlaylist created")
    print(playlist_url)

    # -----
    # add songs to playlist
    # -----

    output_rows = []
    total_songs = len(df)
    print(f"\nProcessing {total_songs} songs...\n")

    for index, row in df.iterrows():
        
        song = row["Song"]
        artist = None

        if "Artist" in df.columns:
            artist = row["Artist"]
        
        print("-" * 60)
        print(f"Song {index + 1}/{total_songs}")
        print(f"Song: {song}")

        if artist:
            print(f"Artist: {artist}")
        
        # search youtube
        result = search_youtube(
            youtube,
            song,
            artist
        )

        if result is None:
            
            print("NO MATCH FOUND")

            output_rows.append({
                "Song": song,
                "Artist": artist,
                "Youtube Title": "",
                "YouTube Channel": "",
                "YouTube URL": "",
                "Status": "Not Found"
            })

            continue

        video_id = result["id"]["videoId"]

        title = result["snippet"]["title"]
        channel = result["snippet"]["channelTitle"]

        video_url = (
            f"https://www.youtube.com/watch?v={video_id}"
        )

        print(f"Match: {title}")
        print(f"Channel: {channel}")

        # check if song is valid then add to playlist
        try:

            add_video_to_playlist(
                youtube,
                playlist_id,
                video_id
            )

            status = "Added"

            print("Added to playlist.")

        except Exception as e:

            print(f"ERROR adding video: {e}")
            status = f"Error: {e}"

        output_rows.append({
            "Song": song,
            "Artist": artist,
            "YouTube Title": title,
            "YouTube Channel": channel,
            "YouTube URL": video_url,
            "Status": status
        })

        # delay between API calls
        time.sleep(0.2)

    # -----
    # save results
    # -----

    results_df = pd.DataFrame(output_rows)

    results_df.to_excel(
        OUTPUT_FILE,
        index=False
    )

    print("\n" + "=" * 60)
    print("COMPLETE")
    print("=" * 60)
    
    print(f"\nPlaylist:")
    print(playlist_url)

    print(f"\nResults saved to:")
    print(OUTPUT_FILE)


if __name__ == "__main__":
    main()