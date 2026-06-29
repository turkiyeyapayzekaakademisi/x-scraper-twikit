"""
Twikit - X (Twitter) Web-based GraphQL API Client Wrapper Example & Excel Exporter
This script demonstrates how to programmatically use Twikit to:
1. Initialize the client and load cookies directly.
2. Fetch user profile metadata, followers, and following.
3. Fetch user timeline tweets.
4. Search tweets by keyword.
5. Export all collected data into a styled, multi-sheet Excel file.

Known Issue (June 2026):
Twikit suffers from the internal xClientTransaction "Couldn't get KEY_BYTE indices" error
due to updates in X's frontend cryptography. This script handles the exception gracefully.
"""
from __future__ import annotations

import asyncio
import os
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from twikit import Client

# Load cookies from environment
AUTH_TOKEN = os.environ.get("X_AUTH_TOKEN", "1841848e8fc4d4b617adb10ff00e78e347fe3d6f")
CT0 = os.environ.get("X_CT0", "63f20733b2d56677ac05d85f9d6fd6db1f16a48f20455d15ccd8bee2739e6382bfa49a375013c421fb46f6ee9d96707361955c1f02660bd2005806bbdbc67ac530a7e3e586d663c70f95aef231c5932a")


def create_excel_report(
    file_path: str | Path,
    profile: Any | None,
    followers: list[Any],
    following: list[Any],
    tweets: list[Any],
    search_tweets: list[Any],
    error_message: str | None = None
) -> None:
    """
    Exports all collected Twikit data to a single Excel file with multiple sheets.
    If an error occurs, writes the error status report.
    """
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Profil / Sistem Durumu
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Sistem Durumu ve Profil")
    ws_profile.append(["X Profil Analiz Raporu (Twikit)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([])

    if error_message:
        ws_profile.append(["❌ HATA RAPORU"])
        ws_profile.append([error_message])
        ws_profile.cell(row=3, column=1).font = Font(name="Calibri", size=12, bold=True, color="FF0000")
    elif profile:
        profile_headers = ["Metrik", "Değer"]
        ws_profile.append(profile_headers)
        for col_idx in range(1, len(profile_headers) + 1):
            cell = ws_profile.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill

        profile_rows = [
            ["Kullanıcı ID", str(getattr(profile, "id", ""))],
            ["Kullanıcı Adı", f"@{getattr(profile, 'screen_name', '')}"],
            ["Görünen Adı", getattr(profile, "name", "")],
            ["Takipçi Sayısı", getattr(profile, "followers_count", 0)],
            ["Takip Ettiği Sayısı", getattr(profile, "following_count", 0)],
            ["Tweet Sayısı", getattr(profile, "statuses_count", 0)],
            ["Beğeni Sayısı", getattr(profile, "favourites_count", 0)],
            ["Doğrulanmış mı (Verified)", "Evet" if getattr(profile, "verified", False) else "Hayır"],
            ["Mavi Tik (Blue Verified)", "Evet" if getattr(profile, "is_blue_verified", False) else "Hayır"],
            ["Açıklama (Bio)", getattr(profile, "description", "")],
            ["Konum", getattr(profile, "location", "")],
            ["Katılım Tarihi", str(getattr(profile, "created_at", ""))],
        ]
        for row in profile_rows:
            ws_profile.append(row)
    else:
        ws_profile.append(["Profil bilgisi bulunamadı."])

    # ------------------------------------------------------------------
    # Sheet 2: Takipçiler
    # ------------------------------------------------------------------
    ws_followers = wb.create_sheet(title="Takipçiler")
    follower_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_followers.append(follower_headers)
    for col_idx in range(1, len(follower_headers) + 1):
        cell = ws_followers.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in followers:
        ws_followers.append([
            str(getattr(user, "id", "")),
            f"@{getattr(user, 'screen_name', '')}",
            getattr(user, "name", ""),
            getattr(user, "followers_count", 0),
            getattr(user, "following_count", 0),
            "Evet" if getattr(user, "is_blue_verified", False) or getattr(user, "verified", False) else "Hayır",
            getattr(user, "description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Takip Edilenler
    # ------------------------------------------------------------------
    ws_following = wb.create_sheet(title="Takip Edilenler")
    following_headers = ["Kullanıcı ID", "Kullanıcı Adı", "Görünen Ad", "Takipçi S.", "Takip Ettiği S.", "Mavi Tik", "Açıklama"]
    ws_following.append(following_headers)
    for col_idx in range(1, len(following_headers) + 1):
        cell = ws_following.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for user in following:
        ws_following.append([
            str(getattr(user, "id", "")),
            f"@{getattr(user, 'screen_name', '')}",
            getattr(user, "name", ""),
            getattr(user, "followers_count", 0),
            getattr(user, "following_count", 0),
            "Evet" if getattr(user, "is_blue_verified", False) or getattr(user, "verified", False) else "Hayır",
            getattr(user, "description", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 4: Zaman Tüneli Tweetleri
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Zaman Tüneli Tweetleri")
    ws_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S.", "Görüntülenme"])
    for col_idx in range(1, 8):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in tweets:
        ws_tweets.append([
            str(getattr(t, "id", "")),
            str(getattr(t, "created_at", "")),
            getattr(t, "text", ""),
            getattr(t, "favorite_count", 0),
            getattr(t, "retweet_count", 0),
            getattr(t, "reply_count", 0),
            str(getattr(t, "view_count", 0))
        ])

    # ------------------------------------------------------------------
    # Sheet 5: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_search = wb.create_sheet(title="Tweet Arama Sonuçları")
    ws_search.append(["Tweet ID", "Yazar", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Cevap S."])
    for col_idx in range(1, 8):
        cell = ws_search.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in search_tweets:
        author = getattr(t, "user", None)
        username = getattr(author, "screen_name", "") if author else ""
        ws_search.append([
            str(getattr(t, "id", "")),
            f"@{username}" if username else "",
            str(getattr(t, "created_at", "")),
            getattr(t, "text", ""),
            getattr(t, "favorite_count", 0),
            getattr(t, "retweet_count", 0),
            getattr(t, "reply_count", 0)
        ])

    # Column width optimization
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu kaydedildi: {file_path}")


async def scrape_data():
    """
    Orchestrates the scraping with Twikit client.
    """
    client = Client("en-US")
    
    print("\n" + "="*50)
    print("🔑 TWIKIT CLIENT INITIALIZATION")
    print("="*50)
    print(f"[*] Initializing Twikit client and loading cookies...")
    
    profile_data = None
    followers_list = []
    following_list = []
    tweets_list = []
    search_list = []
    error_msg = None

    try:
        # Load cookies
        cookies_dict = {"auth_token": AUTH_TOKEN, "ct0": CT0}
        client.set_cookies(cookies_dict)
        print("[+] Cookies loaded successfully.")

        target_user = "XDevelopers"
        query = "ChatGPT lang:tr"

        # 1. Fetch User Profile
        print(f"\n[*] @{target_user} profil bilgileri çekiliyor...")
        profile_data = await client.get_user_by_screen_name(target_user)
        if profile_data:
            print(f"  - Bulundu: {profile_data.name} (@{profile_data.screen_name})")

            # 2. Fetch Followers
            print(f"[*] @{target_user} takipçileri çekiliyor (limit: 10)...")
            followers_res = await client.get_user_followers(profile_data.id, count=10)
            followers_list = list(followers_res)
            print(f"  - {len(followers_list)} takipçi çekildi.")

            # 3. Fetch Following
            print(f"[*] @{target_user} takip ettiği hesaplar çekiliyor (limit: 10)...")
            following_res = await client.get_user_following(profile_data.id, count=10)
            following_list = list(following_res)
            print(f"  - {len(following_list)} takip edilen hesap çekildi.")

            # 4. Fetch User Tweets
            print(f"[*] @{target_user} zaman tüneli tweetleri çekiliyor...")
            tweets_res = await client.get_user_tweets(profile_data.id, tweet_type="Tweets", count=10)
            tweets_list = list(tweets_res)
            print(f"  - {len(tweets_list)} tweet çekildi.")

        # 5. Search Tweets
        print(f"\n[*] '{query}' araması yapılıyor...")
        search_res = await client.search_tweet(query, product="Top", count=15)
        search_list = list(search_res)
        print(f"  - {len(search_list)} tweet bulundu.")

    except Exception as e:
        error_msg = f"Hata Sınıfı: {e.__class__.__name__} | Detay: {str(e)}"
        print(f"\n[-] TWIKIT ÇALIŞMA ZAMANI HATASI: {error_msg}")
        print("[!] Not: Twikit reverse-engineering kullandığından X güncellemelerinde çökebilir.")

    # Save output to Excel
    create_excel_report(
        file_path="twikit/twikit_results.xlsx",
        profile=profile_data,
        followers=followers_list,
        following=following_list,
        tweets=tweets_list,
        search_tweets=search_list,
        error_message=error_msg
    )


if __name__ == "__main__":
    asyncio.run(scrape_data())
