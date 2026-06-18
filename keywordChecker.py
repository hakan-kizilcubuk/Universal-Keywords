#Author: Ahmet Hakan Kızılçubuk
#Date: 2026-06-16

import pandas as pd
import requests
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    from tqdm import tqdm
except ImportError:
    def tqdm(iterable, *args, **kwargs):
        return iterable

# API KEY Insertion area
API_KEY = "YOUR_MOBILEACTION_API_KEY"
# ---------------

# 1. Dataset upload
file_name = '2024-12.xlsx - Sheet0.csv'
df = pd.read_csv(file_name)

# 2. dictionary for country to language mapping (supporting multiple languages per country)
country_to_lang = {
    'United Arab Emirates': ['Arabic'], 'Albania': ['Albanian'], 'Armenia': ['Armenian'], 'Argentina': ['Spanish'],
    'Austria': ['German'], 'Australia': ['English'], 'Azerbaijan': ['Azerbaijani'], 'Belgium': ['Dutch', 'French', 'German'],
    'Bulgaria': ['Bulgarian'], 'Bahrain': ['Arabic'], 'Bolivia': ['Spanish'], 'Brazil': ['Portuguese'],
    'Canada': ['English', 'French'], 'Switzerland': ['German', 'French', 'Italian', 'Romansh'], 'Chile': ['Spanish'], 'China': ['Chinese'],
    'Colombia': ['Spanish'], 'Costa Rica': ['Spanish'], 'Cyprus': ['Greek', 'Turkish'], 'Czech Republic': ['Czech'],
    'Germany': ['German'], 'Denmark': ['Danish'], 'Dominican Republic': ['Spanish'], 'Algeria': ['Arabic', 'Berber'],
    'Ecuador': ['Spanish'], 'Estonia': ['Estonian'], 'Egypt': ['Arabic'], 'Spain': ['Spanish', 'Catalan', 'Galician', 'Basque'],
    'Finland': ['Finnish', 'Swedish'], 'France': ['French'], 'United Kingdom': ['English'], 'Ghana': ['English'],
    'Greece': ['Greek'], 'Guatemala': ['Spanish'], 'Hong Kong': ['Chinese', 'English'], 'Honduras': ['Spanish'],
    'Croatia': ['Croatian'], 'Hungary': ['Hungarian'], 'Indonesia': ['Indonesian'], 'Ireland': ['English', 'Irish'],
    'Israel': ['Hebrew', 'Arabic'], 'India': ['Hindi', 'English', 'Bengali', 'Telugu', 'Marathi', 'Tamil', 'Urdu', 'Gujarati', 'Kannada', 'Odia', 'Malayalam', 'Punjabi'], 'Iraq': ['Arabic', 'Kurdish'], 'Iceland': ['Icelandic'],
    'Italy': ['Italian'], 'Jordan': ['Arabic'], 'Japan': ['Japanese'], 'Kenya': ['English', 'Swahili'],
    'Kyrgyzstan': ['Kyrgyz', 'Russian'], 'Cambodia': ['Khmer'], 'Korea': ['Korean'], 'Kuwait': ['Arabic'],
    'Kazakhstan': ['Kazakh', 'Russian'], 'Lebanon': ['Arabic'], 'Sri Lanka': ['Sinhala', 'Tamil'], 'Luxembourg': ['Luxembourgish', 'French', 'German'],
    'Latvia': ['Latvian'], 'Morocco': ['Arabic', 'Berber'], 'Mongolia': ['Mongolian'], 'Macau': ['Chinese', 'Portuguese'],
    'Mexico': ['Spanish'], 'Malaysia': ['Malay'], 'Netherlands': ['Dutch'], 'Norway': ['Norwegian'],
    'Nepal': ['Nepali'], 'New Zealand': ['English', 'Maori'], 'Oman': ['Arabic'], 'Panama': ['Spanish'],
    'Peru': ['Spanish', 'Quechua', 'Aymara'], 'Philippines': ['Filipino', 'English'], 'Pakistan': ['Urdu', 'English', 'Punjabi', 'Sindhi', 'Pashto', 'Balochi'], 'Poland': ['Polish'],
    'Portugal': ['Portuguese'], 'Paraguay': ['Spanish', 'Guarani'], 'Qatar': ['Arabic'], 'Romania': ['Romanian'],
    'Saudi Arabia': ['Arabic'], 'Sweden': ['Swedish'], 'Singapore': ['English', 'Malay', 'Mandarin', 'Tamil'], 'Slovenia': ['Slovenian'],
    'Slovakia': ['Slovak'], 'El Salvador': ['Spanish'], 'Thailand': ['Thai'], 'Türkiye': ['Turkish'],
    'Taiwan': ['Chinese'], 'Ukraine': ['Ukrainian'], 'United States': ['English', 'Spanish'], 'Uzbekistan': ['Uzbek'],
    'Vietnam': ['Vietnamese'], 'South Africa': ['English', 'Afrikaans', 'Zulu', 'Xhosa']
}

# Country to 2-letter ISO Code Mapping
country_to_iso = {
    'United Arab Emirates': 'AE', 'Albania': 'AL', 'Armenia': 'AM', 'Argentina': 'AR', 'Austria': 'AT', 'Australia': 'AU', 'Azerbaijan': 'AZ', 'Belgium': 'BE',
    'Bulgaria': 'BG', 'Bahrain': 'BH', 'Bolivia': 'BO', 'Brazil': 'BR', 'Canada': 'CA', 'Switzerland': 'CH', 'Chile': 'CL', 'China': 'CN',
    'Colombia': 'CO', 'Costa Rica': 'CR', 'Cyprus': 'CY', 'Czech Republic': 'CZ', 'Germany': 'DE', 'Denmark': 'DK', 'Dominican Republic': 'DO', 'Algeria': 'DZ',
    'Ecuador': 'EC', 'Estonia': 'EE', 'Egypt': 'EG', 'Spain': 'ES', 'Finland': 'FI', 'France': 'FR', 'United Kingdom': 'GB', 'Ghana': 'GH',
    'Greece': 'GR', 'Guatemala': 'GT', 'Hong Kong': 'HK', 'Honduras': 'HN', 'Croatia': 'HR', 'Hungary': 'HU', 'Indonesia': 'ID', 'Ireland': 'IE',
    'Israel': 'IL', 'India': 'IN', 'Iraq': 'IQ', 'Iceland': 'IS', 'Italy': 'IT', 'Jordan': 'JO', 'Japan': 'JP', 'Kenya': 'KE',
    'Kyrgyzstan': 'KG', 'Cambodia': 'KH', 'Korea': 'KR', 'Kuwait': 'KW', 'Kazakhstan': 'KZ', 'Lebanon': 'LB', 'Sri Lanka': 'LK', 'Luxembourg': 'LU',
    'Latvia': 'LV', 'Morocco': 'MA', 'Mongolia': 'MN', 'Macau': 'MO', 'Mexico': 'MX', 'Malaysia': 'MY', 'Netherlands': 'NL', 'Norway': 'NO',
    'Nepal': 'NP', 'New Zealand': 'NZ', 'Oman': 'OM', 'Panama': 'PA', 'Peru': 'PE', 'Philippines': 'PH', 'Pakistan': 'PK', 'Poland': 'PL',
    'Portugal': 'PT', 'Paraguay': 'PY', 'Qatar': 'QA', 'Romania': 'RO', 'Saudi Arabia': 'SA', 'Sweden': 'SE', 'Singapore': 'SG', 'Slovenia': 'SI',
    'Slovakia': 'SK', 'El Salvador': 'SV', 'Thailand': 'TH', 'Türkiye': 'TR', 'Taiwan': 'TW', 'Ukraine': 'UA', 'United States': 'US', 'Uzbekistan': 'UZ',
    'Vietnam': 'VN', 'South Africa': 'ZA'
}

# Language to 2-letter ISO Code Mapping
lang_to_iso = {
    'Arabic': 'AR', 'Albanian': 'SQ', 'Armenian': 'HY', 'Spanish': 'ES', 'German': 'DE', 'English': 'EN', 'Azerbaijani': 'AZ', 'Dutch': 'NL',
    'French': 'FR', 'Bulgarian': 'BG', 'Portuguese': 'PT', 'Chinese': 'ZH', 'Greek': 'EL', 'Turkish': 'TR', 'Czech': 'CS', 'Danish': 'DA',
    'Estonian': 'ET', 'Finnish': 'FI', 'Swedish': 'SV', 'Croatian': 'HR', 'Hungarian': 'HU', 'Indonesian': 'ID', 'Irish': 'GA', 'Hebrew': 'HE',
    'Hindi': 'HI', 'Icelandic': 'IS', 'Italian': 'IT', 'Japanese': 'JA', 'Korean': 'KO', 'Latvian': 'LV', 'Malay': 'MS', 'Norwegian': 'NO',
    'Polish': 'PL', 'Romanian': 'RO', 'Slovak': 'SK', 'Thai': 'TH', 'Ukrainian': 'UK', 'Vietnamese': 'VI', 'Russian': 'RU', 'Urdu': 'UR',
    'Filipino': 'TL', 'Malayalam': 'ML', 'Bengali': 'BN', 'Telugu': 'TE', 'Marathi': 'MR', 'Tamil': 'TA', 'Gujarati': 'GU', 'Kannada': 'KN',
    'Odia': 'OR', 'Punjabi': 'PA', 'Kurdish': 'KU', 'Swahili': 'SW', 'Kyrgyz': 'KY', 'Khmer': 'KM', 'Kazakh': 'KK', 'Sinhala': 'SI',
    'Luxembourgish': 'LB', 'Mongolian': 'MN', 'Nepali': 'NE', 'Maori': 'MI', 'Quechua': 'QU', 'Aymara': 'AY', 'Sindhi': 'SD', 'Pashto': 'PS',
    'Balochi': 'BA', 'Guarani': 'GN', 'Slovenian': 'SL', 'Uzbek': 'UZ', 'Afrikaans': 'AF', 'Zulu': 'ZU', 'Xhosa': 'XH', 'Catalan': 'CA',
    'Galician': 'GL', 'Basque': 'EU', 'Berber': 'BER'
}

# adding a new column for language based on the country mapping
df['Language'] = df['Country or Region'].map(country_to_lang)

# mapping countries to their ISO codes
df['Country_ISO'] = df['Country or Region'].map(country_to_iso)

# Expands the lists into multiple rows so each country's languages are counted individually
df = df.explode('Language')

# filter for rows where 'Search Popularity (1-100)' is greater than 5
df_filtered = df[df['Search Popularity (1-100)'] > 5]

# Sort by Search Popularity descending before grouping to easily extract the most popular country for each keyword
df_filtered = df_filtered.sort_values(by='Search Popularity (1-100)', ascending=False)

# Showing the unique languages for each country in the filtered dataset in ISO format
df_filtered['Language_ISO'] = df_filtered['Language'].map(lang_to_iso)

# calculate unique countries and languages for each search term
grouped = df_filtered.groupby('Search Term').agg(
    unique_countries_count=('Country or Region', 'nunique'),
    unique_languages_count=('Language_ISO', 'nunique'),
    max_single_lang_count=('Language_ISO', lambda x: x.value_counts().max() if not x.empty and not x.dropna().empty else 0),
    most_common_language=('Language_ISO', lambda x: x.value_counts().idxmax() if not x.empty and not x.dropna().empty else None),
    top_country_iso=('Country_ISO', 'first'), # Takes the ISO of the country with highest popularity
    countries_list=('Country_ISO', lambda x: ', '.join(sorted(set(str(i) for i in x if pd.notna(i))))),
    max_popularity=('Search Popularity (1-100)', 'max'),
    avg_popularity=('Search Popularity (1-100)', 'mean')
).reset_index()

# Calculate the ratio of the most common language to the total number of unique countries
grouped['max_lang_ratio'] = grouped['max_single_lang_count'] / grouped['unique_countries_count']
grouped['avg_popularity'] = grouped['avg_popularity'].round(2)

# rename columns for better readability in the CSV
grouped = grouped.rename(columns={
    'Search Term': 'Keyword',
    'unique_countries_count': 'Number of Countries',
    'unique_languages_count': 'Number of Languages',
    'max_lang_ratio': 'Max Language Ratio',
    'countries_list': 'Countries (ISO)',
    'max_popularity': 'Max Popularity',
    'avg_popularity': 'Average Popularity'
})

# filter for universal keywords
is_universal = (
    (grouped['Number of Countries'] >= 5) & 
    (grouped['Number of Languages'] >= 5) & 
    (grouped['Max Language Ratio'] <= 0.50)
)
universal_keywords = grouped[is_universal].copy()

# API INTEGRATION
def check_keyword_with_api(row):
    # safety: ensure API key provided
    if API_KEY == "BURAYA_API_KEY_YAZIN" or not API_KEY:
        return pd.Series(["Missing API Key", "Unknown"])

    keyword = row['Keyword']
    country_iso = row.get('top_country_iso', None)
    most_common_lang = row.get('most_common_language', None)

    if not country_iso or not pd.notna(most_common_lang):
        return pd.Series(["N/A", "Unknown"])

    # Build URL (update if your API docs specify a different path)
    url = f"https://api.mobileaction.co/appstore-keyword-ranking/{country_iso}/keyword-metadata?keyword={keyword}"
    params = {'token': API_KEY}

    # Use a session if available for connection pooling
    session = getattr(check_keyword_with_api, 'session', None)
    if session is None:
        session = requests.Session()
        check_keyword_with_api.session = session

    max_retries = 3
    for attempt in range(max_retries):
        try:
            response = session.get(url, params=params, timeout=10)
            
            if response.status_code == 429:
                time.sleep(2 ** attempt) # try again if 429 obtained
                continue

            if response.status_code == 200:
                data = response.json()
                api_lang_code = str(data.get('languageCode', '')).upper()

                expected_iso = lang_to_iso.get(most_common_lang, '').upper()
                if api_lang_code == expected_iso and api_lang_code:
                    lang_status = f"Match ({api_lang_code})"
                else:
                    lang_status = f"Mismatch (API: {api_lang_code or 'N/A'}, Ours: {expected_iso or 'N/A'})"

                # brandApp field check
                is_brand = False
                if isinstance(data, dict):
                    
                    if data.get('brandApp'):
                        is_brand = True
                    elif 'keywordMetadata' in data and isinstance(data['keywordMetadata'], dict):
                        if data['keywordMetadata'].get('brandApp'):
                            is_brand = True

                brand_status = "Brand" if is_brand else "Not Brand"
                return pd.Series([lang_status, brand_status])
            else:
                error_msg = response.text.strip()[:80]
                return pd.Series([f"API Error {response.status_code}: {error_msg}", "Unknown"])
        except requests.exceptions.RequestException as e:
            if attempt == max_retries - 1:
                return pd.Series([f"Request Failed: {type(e).__name__} {str(e)[:80]}", "Unknown"])
            time.sleep(2 ** attempt)
        except Exception as e:
            return pd.Series([f"Processing Error: {str(e)[:80]}", "Unknown"])
            
    return pd.Series(["API Error 429: Rate Limit", "Unknown"])

print("Querying API for universal keywords... This might take a few moments depending on the list size.")

# Initialize new columns with a default value
universal_keywords['API_Language_Check'] = "Not Processed"
universal_keywords['Brand_Status'] = "Unknown"

try:
    # Use a ThreadPoolExecutor to make concurrent API calls
    with ThreadPoolExecutor(max_workers=3) as executor:
        # Create a dictionary to map futures to their original index
        future_to_index = {executor.submit(check_keyword_with_api, row): index for index, row in universal_keywords.iterrows()}

        # Process futures as they complete and show a progress bar
        for future in tqdm(as_completed(future_to_index), total=len(universal_keywords), desc="Querying API"):
            index = future_to_index[future]
            try:
                # Get the result (a pandas Series)
                api_result = future.result()
                # Update the DataFrame at the specific index
                universal_keywords.loc[index, 'API_Language_Check'] = api_result[0]
                universal_keywords.loc[index, 'Brand_Status'] = api_result[1]
            except Exception as exc:
                print(f"\nKeyword at index {index} generated an exception: {exc}")
                universal_keywords.loc[index, 'API_Language_Check'] = "Processing Error"
                universal_keywords.loc[index, 'Brand_Status'] = "Unknown"
except KeyboardInterrupt:
    print("\nProcess interrupted by user. Saving partial results...")
    # The executor will be shut down automatically by the 'with' statement
# Drop the temporary columns used for API before saving
universal_keywords = universal_keywords.drop(columns=['max_single_lang_count', 'most_common_language', 'top_country_iso'])

# sort the results by Number of Countries in descending order
universal_keywords = universal_keywords.sort_values(by=['Number of Countries', 'Number of Languages'], ascending=[False, False])

# Filter out keywords shorter than 2 characters
universal_keywords = universal_keywords[universal_keywords['Keyword'].str.len() >= 2]

# save the universal keywords report to a CSV file
try:
    universal_keywords.to_csv('universal_keywords_report.csv', index=False)
    
    brand_count = (universal_keywords['Brand_Status'] == 'Brand').sum()
    not_brand_count = (universal_keywords['Brand_Status'] == 'Not Brand').sum()
    
    print(f"Total number of universal keywords found: {len(universal_keywords)}")
    print(f"Total Brand Keywords: {brand_count}")
    print(f"Total Not Brand Keywords: {not_brand_count}")
    print("Report saved successfully!")
except PermissionError:
    print("\nERROR: Permission denied. Please close 'universal_keywords_report.csv' in Excel and run the script again!")