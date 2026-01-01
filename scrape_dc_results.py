import argparse
import json
import re
import time

import requests
import reverse_geocoder as rg
from tqdm.auto import tqdm



BASE_URL = "https://www.geoguessr.com/api/v4/"


def extract_daily_challenge_tokens(text):
    """Extract daily challenge tokens from API response text."""
    pattern = r'"challengeToken\\":\\?"([^"\\]*)\\?",\\?"gameMode\\":\\?"[^"\\]*\\?",\\?"isDailyChallenge\\":true'

    challenge_tokens = re.findall(pattern, text)
    return challenge_tokens
    


def fetch_challenge_ids(session, max_pages=1000):
    """
    Fetch all daily challenge IDs from the user's feed.
    
    Args:
        session: requests.Session with authentication cookies set
        max_pages: Maximum number of pages to fetch
    
    Returns:
        List of challenge token strings
    """
    pagination_token = ""
    challenge_ids = []
    
    pbar = tqdm(range(max_pages))
    for page in pbar:
        url = f"{BASE_URL}feed/private"
        if pagination_token:
            url += f"?paginationToken={pagination_token}"
        
        response = session.get(url)
        if response.status_code != 200:
            print(f"Error fetching page {page + 1}: {response.status_code}")
            break
        
        data = response.json()
        if not data.get("entries"):
            print("All data fetched.")
            break
        
        # Extract challenge tokens from response
        for token in extract_daily_challenge_tokens(response.text):
            if token not in challenge_ids:
                challenge_ids.append(token)
        
        pagination_token = data.get("paginationToken")
        if not pagination_token:
            break
        
        # Rate limiting: sleep every 50 pages
        if (page + 1) % 50 == 0:
            time.sleep(1)
        
        pbar.set_description(f'Daily Challenges found: {len(challenge_ids)}')
    
    return challenge_ids


def fetch_challenge_data(session, challenge_id):
    """Fetch challenge results data for a specific challenge."""
    response = session.get(f"https://www.geoguessr.com/api/v3/results/highscores/{challenge_id}?friends=true&limit=26&minRounds=5")
    if response.status_code == 200:
        return response.json()
    else:
        return None

def get_country_code(lat, lng):
    """Get country code from coordinates using reverse geocoding."""
    result = rg.search([(lat, lng)])[0]
    return result['cc']


def get_challenge_results(game_data, user_name):
    """
    Extract challenge results for a specific user from game data.
    
    Args:
        game_data: Dict containing 'items' list with game results
        user_name: The player's nickname to filter by (e.g. 'PozhiloyMamontenok')
    
    Returns:
        List of dicts, each containing:
            - date: date of the challenge
            - rounds: list of round results with score, countryCode, timedOut, skippedRound, time
    """
    results = []
    
    for item in game_data.get('items', []):
        game = item.get('game', {})
        player = game.get('player', {})
        
        # Check if this is the user we're looking for
        if player.get('nick') != user_name:
            continue
        
        rounds = game.get('rounds', [])
        guesses = player.get('guesses', [])
        
        # Extract date from first round's startTime
        challenge_date = None
        if rounds and 'startTime' in rounds[0]:
            # Format: '2025-05-30T19:51:44.2500000Z' -> '2025-05-30'
            challenge_date = rounds[0]['startTime'].split('T')[0]
        
        round_results = []
        # Match each guess with its corresponding round
        for i, guess in enumerate(guesses):
            round_info = rounds[i] if i < len(rounds) else {}
            
            # Get country code from real location coordinates
            country_code = None
            if 'lat' in round_info and 'lng' in round_info:
                country_code = get_country_code(round_info['lat'], round_info['lng'])
            
            round_result = {
                'score': guess.get('roundScoreInPoints'),
                'countryCode': country_code,
                'timedOut': guess.get('timedOut'),
                'skippedRound': guess.get('skippedRound'),
                'time': guess.get('time'),
            }
            round_results.append(round_result)
        
        results.append({
            'date': challenge_date,
            'rounds': round_results,
        })
    
    return results

def load_credentials(filepath='credentials.txt'):
    """Load credentials from file."""
    creds = {}
    with open(filepath, 'r') as f:
        for line in f:
            line = line.strip()
            if '=' in line:
                key, value = line.split('=', 1)
                creds[key] = value
    return creds


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Fetch GeoGuessr challenge results for a user')
    parser.add_argument('user_name', help='The player\'s nickname (e.g. PozhiloyMamontenok)')
    parser.add_argument('--output_file', '-o', default='results.json', 
                       help='Output file path (default: results.json)')
    
    args = parser.parse_args()
    
    # Setup session
    creds = load_credentials()
    session = requests.Session()
    session.cookies.set("_ncfa", creds['_ncfa'], domain="www.geoguessr.com")
    session.cookies.set("_ncfa", creds['_ncfa'], domain="game-server.geoguessr.com")
    
    # Fetch all daily challenge IDs
    print("Fetching daily challenge IDs...")
    challenge_ids = fetch_challenge_ids(session)
    print(f"Found {len(challenge_ids)} daily challenges")
    
    # Fetch results for each challenge
    all_results = []
    print(f"\nFetching results for {args.user_name}...")
    for challenge_id in tqdm(challenge_ids, desc="Processing challenges"):
        data = fetch_challenge_data(session, challenge_id)
        if data:
            results = get_challenge_results(data, args.user_name)
            all_results.extend(results)
        time.sleep(0.1)  # Rate limiting
    
    # Save results to file
    with open(args.output_file, 'w') as f:
        json.dump(all_results, f, indent=2)
    
    print(f"\nSaved {len(all_results)} challenge results to {args.output_file}")

