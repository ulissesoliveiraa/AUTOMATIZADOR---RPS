import os
import sys
from app.interface import RPSApp

if __name__ == "__main__":

    app = RPSApp()

    base_path = getattr(
        sys,
        "_MEIPASS",
        os.path.abspath(".")
    )

    icon_path = os.path.join(
        base_path,
        "assets",
        "logo.ico"
    )

    try:
        app.iconbitmap(icon_path)
    except:
        pass

    app.mainloop()