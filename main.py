import os
import sys
import json
import random
import datetime
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from rich.console import Console
from rich.panel import Panel
from rich.text import Text
from rich.progress import track
from colorama import Fore, init

# ---------------------------------------------------------
# DAILY MOTIVATION HUB
# ---------------------------------------------------------

init(autoreset=True)
console = Console()

DATA_FILES = {
    "advice": "data/advice_data.xlsx",
    "books": "data/books_data.xlsx",
    "quotes": "data/quotes_data.xlsx",
    "dogs": "data/dogs_data.xlsx",
}

APIS = {
    "advice": "https://api.adviceslip.com/advice",
    "books": "https://potterapi-fedeperin.vercel.app/en/books",
    "quotes": "https://hindi-quotes.vercel.app/random",
    "dogs": "https://dog.ceo/api/breeds/image/random",
}

HEADERS = {
    "advice": ["ID", "Advice", "Timestamp"],
    "books": ["Title", "Author", "Description", "Release Date", "Pages", "Timestamp"],
    "quotes": ["Quote", "Author", "Category", "Timestamp"],
    "dogs": ["Image URL", "Breed Info", "Timestamp"],
}


# ---------------------------------------------------------
# BASIC HELPERS
# ---------------------------------------------------------

def time_now():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def log_error(message):
    Path("logs").mkdir(exist_ok=True)
    with open("logs/app.log", "a", encoding="utf-8") as log_file:
        log_file.write(f"[{time_now()}] ERROR: {message}\n")


def setup_directories():
    Path("data").mkdir(exist_ok=True)
    Path("logs").mkdir(exist_ok=True)
    Path("images").mkdir(exist_ok=True)


def init_excel_files():
    """Create Excel files and headers if they do not exist."""
    for data_type, headers in HEADERS.items():
        file_path = DATA_FILES[data_type]

        if not os.path.exists(file_path):
            wb = Workbook()
            ws = wb.active
            ws.title = f"{data_type.capitalize()} Data"
            ws.append(headers)
            wb.save(file_path)


def show_loading():
    # Small loading animation without delaying the program unnecessarily.
    for _ in track(range(20), description="[green]Fetching data"):
        pass


# ---------------------------------------------------------
# UI
# ---------------------------------------------------------

def welcome():
    banner = """
╔══════════════════════════════════════════════════════════════╗
║                     DAILY MOTIVATION HUB                    ║
║                                                              ║
║         Your one-stop destination for daily inspiration!    ║
║                                                              ║
║   Books  |  Advice  |  Quotes  |  Cute Dogs                 ║
╚══════════════════════════════════════════════════════════════╝
"""
    print(Fore.GREEN + banner)


def menu():
    menu_text = """
┌──────────────────────────────────────────────────────────────┐
│                    DAILY MOTIVATION HUB                      │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│   💡 1. Get Advice                                           │
│   🎯 2. Get Quote                                            │
│   📚 3. Get Harry Potter Recommendation                      │
│   📊 4. Get Stats                                            │
│   🐕 5. Get Cute Dog Image                                   │
│   🌟 6. Get All Data                                         │
│   🚪 7. Exit                                                 │
│                                                              │
└──────────────────────────────────────────────────────────────┘
"""
    print(Fore.BLUE + menu_text)


def card(title, text, subtitle="", color="green"):
    panel = Panel(
        str(text),
        title=title,
        subtitle=subtitle,
        border_style=color,
        padding=(1, 2),
    )
    console.print(panel)


# ---------------------------------------------------------
# API
# ---------------------------------------------------------

def make_api_request(api_name, timeout=15):
    """Call an API safely and return JSON data or None."""
    url = APIS.get(api_name)

    if not url:
        log_error(f"Unknown API name: {api_name}")
        return None

    try:
        show_loading()

        response = requests.get(
            url,
            timeout=timeout,
            headers={"User-Agent": "Daily-Motivation-Hub/1.0"},
        )
        response.raise_for_status()

        data = response.json()

        if data is None:
            raise ValueError("API returned empty data")

        return data

    except requests.exceptions.Timeout:
        log_error(f"Timeout while calling {api_name}")
        print(Fore.RED + "❌ Request timed out. Please try again.")
        return None

    except requests.exceptions.ConnectionError:
        log_error(f"Connection error while calling {api_name}")
        print(Fore.RED + "❌ Could not connect to the API. Check your internet.")
        return None

    except requests.exceptions.HTTPError as e:
        log_error(f"HTTP error for {api_name}: {e}")
        print(Fore.RED + f"❌ API returned an HTTP error: {e}")
        return None

    except (ValueError, json.JSONDecodeError) as e:
        log_error(f"Invalid JSON from {api_name}: {e}")
        print(Fore.RED + "❌ API returned invalid data.")
        return None

    except requests.exceptions.RequestException as e:
        log_error(f"Request error for {api_name}: {e}")
        print(Fore.RED + f"❌ API request failed: {e}")
        return None

    except Exception as e:
        log_error(f"Unexpected API error for {api_name}: {e}")
        print(Fore.RED + f"❌ Unexpected API error: {e}")
        return None


# ---------------------------------------------------------
# EXCEL
# ---------------------------------------------------------

def save_to_excel(data_type, data):
    """Save one API result to the correct Excel file."""
    try:
        file_path = DATA_FILES[data_type]

        # Make sure the file exists even if it was deleted manually.
        if not os.path.exists(file_path):
            init_excel_files()

        wb = load_workbook(file_path)
        ws = wb.active

        if data_type == "advice":
            slip = data.get("slip", {})
            advice_id = slip.get("slip_id", "N/A")
            advice_text = slip.get("advice", "N/A")

            ws.append([
                advice_id,
                advice_text,
                time_now(),
            ])

        elif data_type == "books":
            book = data

            ws.append([
                book.get("title", "Unknown"),
                book.get("author", "Unknown"),
                book.get("description", "No description"),
                book.get("releaseDate", "Unknown"),
                book.get("pages", "Unknown"),
                time_now(),
            ])

        elif data_type == "quotes":
            ws.append([
                data.get("quote", "No quote available"),
                data.get("author", "Anonymous"),
                data.get("type", "General"),
                time_now(),
            ])

        elif data_type == "dogs":
            image_url = data.get("message", "N/A")
            breed_info = get_breed_from_url(image_url)

            ws.append([
                image_url,
                breed_info,
                time_now(),
            ])

        else:
            log_error(f"Unknown data type: {data_type}")
            return False

        wb.save(file_path)
        return True

    except Exception as e:
        log_error(f"Excel Save Error for {data_type}: {e}")
        return False


# ---------------------------------------------------------
# BREED / IMAGE HELPERS
# ---------------------------------------------------------

def get_breed_from_url(image_url):
    """Try to extract breed information from a Dog CEO image URL."""
    if not image_url or "/breeds/" not in image_url:
        return "Random Dog"

    try:
        breed_part = image_url.split("/breeds/")[1].split("/")[0]
        breed_name = breed_part.replace("-", " ").title()
        return breed_name
    except Exception:
        return "Random Dog"


def download_dog_image(image_url):
    """Download the dog image into the images folder."""
    try:
        response = requests.get(
            image_url,
            timeout=15,
            headers={"User-Agent": "Daily-Motivation-Hub/1.0"},
        )
        response.raise_for_status()

        extension = ".jpg"
        content_type = response.headers.get("Content-Type", "").lower()

        if "png" in content_type:
            extension = ".png"
        elif "webp" in content_type:
            extension = ".webp"

        filename = f"dog_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S_%f')}{extension}"
        image_path = Path("images") / filename

        with open(image_path, "wb") as image_file:
            image_file.write(response.content)

        return str(image_path)

    except Exception as e:
        log_error(f"Dog image download error: {e}")
        return None


# ---------------------------------------------------------
# FEATURES
# ---------------------------------------------------------

def get_advice():
    """Fetch and display random advice."""
    data = make_api_request("advice")

    if not isinstance(data, dict) or not isinstance(data.get("slip"), dict):
        print(Fore.RED + "❌ Failed to fetch advice. Please try again later.")
        return

    slip = data["slip"]

    advice_id = slip.get("slip_id", "N/A")
    advice_text = slip.get("advice", "No advice available")

    card(
        title="💡 ADVICE FOR TODAY",
        text=advice_text,
        subtitle=f"Advice ID: {advice_id}",
        color="green",
    )

    if save_to_excel("advice", data):
        print(Fore.GREEN + "✓ Advice saved to Excel!")
    else:
        print(Fore.RED + "✗ Failed to save advice.")


def get_book():
    """Fetch and display a random Harry Potter book."""
    data = make_api_request("books")

    if not isinstance(data, list) or not data:
        print(Fore.RED + "❌ Failed to fetch Harry Potter books.")
        return

    book = random.choice(data)

    book_info = (
        f"Title: {book.get('title', 'Unknown')}\n"
        f"Author: {book.get('author', 'Unknown')}\n"
        f"Pages: {book.get('pages', 'Unknown')}\n"
        f"Release Date: {book.get('releaseDate', 'Unknown')}"
    )

    card(
        title="📚 HARRY POTTER RECOMMENDATION",
        text=book_info,
        subtitle="Enjoy Reading!",
        color="cyan",
    )

    description = book.get("description")
    if description:
        card(
            title="📖 DESCRIPTION",
            text=description,
            subtitle="Book Description",
            color="green",
        )

    if save_to_excel("books", book):
        print(Fore.GREEN + "✓ Book recommendation saved to Excel!")
    else:
        print(Fore.RED + "✗ Failed to save book recommendation.")


def get_quote():
    """Fetch and display a random Hindi quote."""
    data = make_api_request("quotes")

    if not isinstance(data, dict):
        print(Fore.RED + "❌ Failed to fetch quote. Please try again later.")
        return

    quote_text = data.get("quote", "No quote available")
    category = data.get("type", "General")
    author = data.get("author", "Anonymous")

    card(
        title="🎯 INSPIRATIONAL QUOTE",
        text=f'"{quote_text}"\n\n— {author}',
        subtitle=f"Category: {category}",
        color="yellow",
    )

    if save_to_excel("quotes", data):
        print(Fore.GREEN + "✓ Quote saved to Excel!")
    else:
        print(Fore.RED + "✗ Failed to save quote.")


def get_dog_image():
    """Fetch a random dog image, display its URL, and download it."""
    data = make_api_request("dogs")

    if not isinstance(data, dict) or data.get("status") != "success":
        print(Fore.RED + "❌ Failed to fetch dog image. Please try again later.")
        return

    image_url = data.get("message")

    if not image_url:
        print(Fore.RED + "❌ Dog API returned no image URL.")
        return

    breed_info = get_breed_from_url(image_url)

    downloaded_file = download_dog_image(image_url)

    dog_info = (
        f"Breed: {breed_info}\n"
        f"Image URL: {image_url}\n"
        f"Downloaded: {downloaded_file if downloaded_file else 'No'}"
    )

    card(
        title="🐕 CUTE DOG IMAGE",
        text=dog_info,
        subtitle="Random Dog",
        color="green",
    )

    if save_to_excel("dogs", data):
        print(Fore.GREEN + "✓ Dog image information saved to Excel!")
    else:
        print(Fore.RED + "✗ Failed to save dog image information.")


def get_everything():
    """Fetch all available content types."""
    print(Fore.CYAN + "\n🌟 Preparing your daily dose of motivation...\n")

    print(Fore.YELLOW + "=" * 65)
    get_advice()

    print(Fore.YELLOW + "\n" + "=" * 65)
    get_quote()

    print(Fore.YELLOW + "\n" + "=" * 65)
    get_book()

    print(Fore.YELLOW + "\n" + "=" * 65)
    get_dog_image()

    print(
        Fore.GREEN
        + "\n🎉 Your daily motivation dose is complete! Have a great day! 🎉"
    )


def show_statistics():
    """Display the number of saved entries in each Excel file."""
    stats = {}

    for data_type, file_path in DATA_FILES.items():
        try:
            if not os.path.exists(file_path):
                stats[data_type] = 0
                continue

            wb = load_workbook(file_path, read_only=True, data_only=True)
            ws = wb.active

            # Count rows after the header.
            count = max(0, ws.max_row - 1)
            stats[data_type] = count

            wb.close()

        except Exception as e:
            log_error(f"Statistics error for {data_type}: {e}")
            stats[data_type] = 0

    total_entries = sum(stats.values())

    stats_info = (
        f"📝 Total Entries : {total_entries}\n"
        f"💡 Advice Count : {stats['advice']}\n"
        f"📚 Books Count  : {stats['books']}\n"
        f"🎯 Quotes Count : {stats['quotes']}\n"
        f"🐕 Dogs Count   : {stats['dogs']}"
    )

    card(
        title="📊 DATA STATISTICS",
        text=stats_info,
        subtitle="Saved Excel Records",
        color="cyan",
    )


# ---------------------------------------------------------
# MAIN
# ---------------------------------------------------------

def main():
    """Main application loop."""

    if sys.version_info < (3, 9):
        print(Fore.RED + "❌ Python 3.9 or higher is required.")
        sys.exit(1)

    setup_directories()
    init_excel_files()

    welcome()
    print("\n")

    while True:
        try:
            menu()

            choice = input(
                Fore.MAGENTA + "Enter your choice (1-7): "
            ).strip()

            if choice == "1":
                get_advice()

            elif choice == "2":
                get_quote()

            elif choice == "3":
                get_book()

            elif choice == "4":
                show_statistics()

            elif choice == "5":
                get_dog_image()

            elif choice == "6":
                get_everything()

            elif choice == "7":
                print(
                    Fore.GREEN
                    + "\nThank you for using Daily Motivation Hub! 🌟"
                )
                print(Fore.GREEN + "Stay motivated and have a great day! 💪")
                break

            else:
                warning = Text("⚠ Invalid Choice")
                warning.stylize("bold red")
                warning.append(" — Please enter a number from 1 to 7.", style="yellow")
                console.print(warning)
                continue

            if choice in {"1", "2", "3", "4", "5", "6"}:
                input(Fore.LIGHTBLACK_EX + "\nPress Enter to continue...")
                print("\n" * 2)

        except KeyboardInterrupt:
            print(
                Fore.YELLOW
                + "\n\n👋 Goodbye! Thanks for using Daily Motivation Hub!"
            )
            break

        except EOFError:
            print(Fore.YELLOW + "\n👋 Input closed. Goodbye!")
            break

        except Exception as e:
            print(Fore.RED + f"\n❌ An unexpected error occurred: {e}")
            log_error(f"Unexpected error in main loop: {e}")


if __name__ == "__main__":
    main()
