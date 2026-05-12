from datetime import datetime
from pathlib import Path
import json
import logging

import pandas as pd
from nba_api.stats.static import players
from nba_api.stats.endpoints import playergamelog

DATA_DIR = Path("data")
LOG_DIR = Path("logs")

SEASON = "2025-26"
SEASONS_FOR_PROJECTION = ["2023-24", "2024-25", "2025-26"]
SEASON_TYPE = "Regular Season"
REGULAR_SEASON_GAMES = 82


def setup_logging() -> None:
    LOG_DIR.mkdir(exist_ok=True)

    logging.basicConfig(
        filename=LOG_DIR / "app.log",
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def create_data_directory() -> None:
    DATA_DIR.mkdir(exist_ok=True)


def get_report_type_from_input() -> str:
    print("Choose report type:")
    print("1. Single season availability report")
    print("2. Three-season availability projection")

    choice = input("Enter choice: ").strip()

    if choice not in ["1", "2"]:
        raise ValueError("Invalid report type. Choose 1 or 2.")

    return choice


def get_player_names_from_input() -> list[str]:
    user_input = input("Enter NBA player names separated by commas: ")

    player_names = []

    for name in user_input.split(","):
        clean_name = name.strip()
        if clean_name:
            player_names.append(clean_name)

    return player_names


def find_player_id(player_name: str) -> int:
    logging.info(f"Searching player: {player_name}")

    all_players = players.get_players()

    for player in all_players:
        if player["full_name"].lower() == player_name.lower():
            player_id = player["id"]
            logging.info(f"Found player_id: {player_id}")
            return player_id

    raise ValueError(f"Player not found: {player_name}")


def get_player_games_played(player_id: int, season: str) -> int:
    logging.info(f"Fetching game log for player_id={player_id}, season={season}")

    game_log = playergamelog.PlayerGameLog(
        player_id=player_id, season=season, season_type_all_star=SEASON_TYPE
    )

    raw_json = game_log.get_json()
    data = json.loads(raw_json)
    rows = data["resultSets"][0]["rowSet"]
    games_played = len(rows)
    logging.info(f"Games played in {season}: {games_played}")

    return games_played


def calculate_single_season_result(
    player_name: str, season: str, games_played: int
) -> dict:
    missed_games = REGULAR_SEASON_GAMES - games_played
    missed_percentage = round((missed_games / REGULAR_SEASON_GAMES) * 100, 2)
    availability_percentage = round(100 - missed_percentage, 2)

    return {
        "Player Name": player_name,
        "Season": season,
        "Player Games Played": games_played,
        "Estimated Missed Games": missed_games,
        "Estimated Missed Percentage": f"{missed_percentage}%",
        "Estimated Availability Percentage": f"{availability_percentage}%",
        "Calculation Basis": "Full 82-game regular season",
    }


def calculate_three_season_projection(
    player_name: str, season_results: list[dict]
) -> dict:
    missed_percentages = []

    for result in season_results:
        percentage_text = result["Estimated Missed Percentage"]
        percentage = float(percentage_text.replace("%", ""))
        missed_percentages.append(percentage)

    average_missed_percentage = round(
        sum(missed_percentages) / len(missed_percentages), 2
    )
    projected_missed_games = round(
        REGULAR_SEASON_GAMES * average_missed_percentage / 100
    )
    projected_availability = round(100 - average_missed_percentage, 2)

    return {
        "Player Name": player_name,
        "Analyzed Seasons": ", ".join(SEASONS_FOR_PROJECTION),
        "Average Missed Percentage": f"{average_missed_percentage}%",
        "Projected Missed Games Next Season": projected_missed_games,
        "Projected Availability Next Season": f"{projected_availability}%",
        "Projection Basis": "Average missed percentage across last 3 seasons",
    }


def print_result_to_console(result: dict) -> None:
    print("\n--- Player Availability Report ---")

    for key, value in result.items():
        print(f"{key}: {value}")

    print("----------------------------------\n")


def export_results_to_excel(data: list[dict]) -> Path:
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    file_path = DATA_DIR / f"player_availability_{timestamp}.xlsx"
    df = pd.DataFrame(data)

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Player Availability", index=False)
        worksheet = writer.sheets["Player Availability"]

        for column_cells in worksheet.columns:
            max_length = 0
            column = column_cells[0].column_letter

            for cell in column_cells:
                try:
                    cell_length = len(str(cell.value))

                    if cell_length > max_length:
                        max_length = cell_length

                except Exception:
                    pass

            worksheet.column_dimensions[column].width = max_length + 4

    logging.info(f"Excel exported: {file_path}")

    return file_path


def process_single_season_report(player_name: str, player_id: int) -> dict:
    games_played = get_player_games_played(player_id, SEASON)
    result = calculate_single_season_result(
        player_name=player_name,
        season=SEASON,
        games_played=games_played,
    )

    print_result_to_console(result)
    return result


def process_three_season_projection(player_name: str, player_id: int) -> list[dict]:
    season_results = []

    for season in SEASONS_FOR_PROJECTION:
        games_played = get_player_games_played(player_id, season)
        season_result = calculate_single_season_result(
            player_name=player_name,
            season=season,
            games_played=games_played,
        )

        season_results.append(season_result)
        print_result_to_console(season_result)

    projection_result = calculate_three_season_projection(
        player_name=player_name,
        season_results=season_results,
    )

    print_result_to_console(projection_result)

    return season_results + [projection_result]


def main() -> None:

    setup_logging()
    create_data_directory()

    try:
        report_type = get_report_type_from_input()
        player_names = get_player_names_from_input()
        results = []

        for player_name in player_names:
            print(f"Processing: {player_name}")
            player_id = find_player_id(player_name)

            if report_type == "1":
                result = process_single_season_report(player_name, player_id)
                results.append(result)

            elif report_type == "2":
                player_results = process_three_season_projection(player_name, player_id)
                results.extend(player_results)

        file_path = export_results_to_excel(results)
        print(f"Export completed successfully: {file_path}")

    except Exception as error:
        logging.error(f"Export failed: {error}")
        print(f"Export failed: {error}")

    logging.info("Application finished")
    print("Script finished")


if __name__ == "__main__":
    main()
