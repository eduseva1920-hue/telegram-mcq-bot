import os
from flask import Flask, redirect, url_for
from flask_sqlalchemy import SQLAlchemy
from flask_migrate import Migrate
import logging

# Basic logging setup
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
log = logging.getLogger(__name__)

db = SQLAlchemy()
migrate = Migrate()

def create_app():
    app = Flask(__name__)

    # Configuration
    app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get(
        "DATABASE_URL", "sqlite:///telegram_mcq_bot.db"
    )
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
    app.config["SECRET_KEY"] = os.environ.get("FLASK_SECRET_KEY", "a_very_secret_key_for_dev") # Use env var

    # Initialize extensions
    db.init_app(app)
    migrate.init_app(app, db)

    # Register blueprints
    from blueprints.telegram_bot import telegram_bot_bp
    app.register_blueprint(telegram_bot_bp, url_prefix="/telegram")

    @app.route("/")
    def index():
        return redirect(url_for("telegram_bot.index"))

    return app

if __name__ == "__main__":
    app = create_app()
    app.run(debug=os.environ.get("FLASK_ENV") == "development", host="0.0.0.0", port=5000)
