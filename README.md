# 🏃 Garmin Health Coach

Automatically pull **all your health data from Garmin Connect** every morning and get personalized coaching from Claude — acting as your personal trainer, nutritionist, and appearance advisor in one.

## What it does

- **Fetches everything Garmin tracks**: steps, sleep, heart rate, HRV, stress, body battery, respiration, SpO2, workouts, VO2 max, training readiness, race predictions, body composition, hydration, and more
- **Saves it as a formatted Excel report** with multiple sheets (Overview, Workouts, Race Predictions)
- **Runs automatically every morning** via a scheduled Claude task — no manual action needed
- **Gives you personalized health insights** through the included Claude health coach skill, which reads your data and coaches you on training, diet, recovery, and appearance

## Requirements

- A **Garmin Connect** account (any Garmin watch)
- **Python 3.8+** installed on your computer ([python.org](https://python.org))
- **Claude Cowork** desktop app

## Setup (5 minutes)

### 1. Clone the repo

```
git clone https://github.com/YOUR_USERNAME/garmin-health-coach.git
cd garmin-health-coach
```

### 2. Add your Garmin credentials

Copy the example config and fill in your details:

```
cp garmin_config.example.json garmin_config.json
```

Open `garmin_config.json` and replace the placeholders with your Garmin email and password.

> ⚠️ `garmin_config.json` is in `.gitignore` — your credentials will never be committed to GitHub.

### 3. Run the script for the first time

```
python garmin_fetch.py
```

On the first run it will:
- Install required packages automatically (`garminconnect`, `openpyxl`)
- Log in to Garmin Connect (may ask for a 2FA code if you have it enabled)
- Save your authentication tokens so **future runs need no password**
- Generate your first `garmin_health_YYYY-MM-DD.xlsx` report

### 4. Set up daily automation in Claude Cowork

1. Open Claude Cowork and connect this folder
2. Ask Claude: *"Set up a daily scheduled task to run my Garmin fetch script every morning at 8am"*
3. Claude will create the scheduled task — from then on your report generates automatically

### 5. Install the health coach skill

In Claude Cowork:
1. Go to Skills
2. Install the `health-coach.skill` from this repo
3. Ask Claude things like:
   - *"Give me health insights from my Garmin data"*
   - *"What should I do today, am I recovered?"*
   - *"Make me a meal plan for muscle building"*
   - *"Give me a looksmaxxing plan"*

The skill will automatically find your latest report and base all advice on your real data.

## Metrics fetched

| Category | Metrics |
|---|---|
| 🦶 Activity | Steps, distance, calories, active minutes, floors, intensity minutes |
| 😴 Sleep | Duration, score, deep/REM/light sleep, respiration, SpO2 |
| ❤️ Heart Rate | Resting HR, max HR, min HR |
| 💓 HRV | Last night, weekly average, status |
| 🧠 Stress & Energy | Avg/max stress, body battery max/min |
| 🫁 Respiration & SpO2 | Breathing rate, blood oxygen levels |
| 🏋️ Performance | VO2 max, training status, training readiness, training load |
| ⚖️ Body | Weight, BMI, body fat %, muscle mass (requires Garmin scale) |
| 💧 Hydration | Water intake vs goal (if logged in Garmin) |
| 🏃 Workouts | Full activity log with type, duration, distance, pace, HR, calories |
| 🏅 Race Predictions | 5K, 10K, half marathon, marathon estimates |

## Personalizing the health coach

The first time you ask the coach for advice, it will ask you a few questions about your goals, food preferences, gym access, and any injuries. Your answers are saved to `user_profile.json` (also in `.gitignore`) so it remembers you across sessions.

## How it works

```
Garmin Connect API
       ↓
garmin_fetch.py   ← runs daily at 8am automatically
       ↓
garmin_health_YYYY-MM-DD.xlsx
       ↓
Claude Health Coach Skill  ← reads the file, gives personalized advice
       ↓
Your daily coaching session
```

## Notes

- Uses the unofficial [`garminconnect`](https://github.com/cyberjunky/python-garminconnect) Python library
- Garmin does not provide an official public API; this library may break if Garmin changes their authentication
- Your credentials are stored locally only and never leave your machine except to authenticate with Garmin

## License

MIT — use it, modify it, share it freely.
