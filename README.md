# Telegram MCQ Bot Automation

This is a self-contained Flask application for importing, managing, and posting MCQ quiz polls to Telegram channels and groups.

## Features

- **Parse MCQs:** Import raw text MCQs from any source.
- **Batch Management:** Group questions into batches for easier organization.
- **Approval Workflow:** Review and approve questions before they go live.
- **Posting Queue:** Schedule or immediately post polls to your Telegram targets.
- **Detailed Logs:** Track the history of all posts and Telegram API responses.
- **Target Verification:** Multi-level verification ensures the bot has the correct permissions.

## Deployment

This bot is ready for deployment on platforms like Render or Railway.

### Cloud Configuration

Set the following environment variables on your cloud provider:

- `TELEGRAM_BOT_TOKEN`: Your official bot token from @BotFather.
- `DATABASE_URL`: URL for your managed PostgreSQL database (e.g., from Render).
- `FLASK_SECRET_KEY`: A strong, random string for session security.

### Local Setup (Windows UTM)

1. Clone this repository.
2. Create a virtual environment: `python -m venv .venv`
3. Activate it: `.venv\Scripts\activate`
4. Install dependencies: `pip install -r requirements.txt`
5. Set environment variables (see `app.py` for defaults).
6. Initialize the DB: `python -c "from app import create_app, db; app=create_app(); with app.app_context(): db.create_all()"`
7. Run the app: `flask run`

## License

MIT
