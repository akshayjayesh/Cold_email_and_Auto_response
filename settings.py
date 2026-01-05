from pydantic_settings import BaseSettings

class Settings(BaseSettings):
    OPENAI_API_KEY: str

    SMTP_HOST: str = "smtp.gmail.com"
    SMTP_PORT: int = 465
    SMTP_EMAIL: str
    SMTP_APP_PASSWORD: str
    SENDER_NAME: str = "Your Company"

    IMAP_HOST: str = "imap.gmail.com"
    IMAP_PORT: int = 993
    IMAP_EMAIL: str | None = None
    IMAP_APP_PASSWORD: str | None = None

    ENABLE_REPLY_AUTOFOLLOWUP: bool = False
    REPLY_POLL_SECONDS: int = 45
    MEET_LINK: str = "https://meet.google.com/new"

    AUTO_SEND_FROM_EXCEL: bool = False
    EXCEL_PATH: str | None = None
    EXCEL_SHEET: str | None = None
    THROTTLE_MS: int = 800
    STARTUP_DELAY_SEC: int = 3
    DB_PATH: str = "data/outreach.db"

    class Config:
        env_file = ".env"

settings = Settings()
