from logger_setup import setup_logging
from ui_app import LookupApp


def main() -> None:
    """Launch the desktop UI for image lookup."""
    setup_logging()
    app = LookupApp()
    app.run()


if __name__ == "__main__":
    main()
