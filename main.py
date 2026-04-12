import warnings

warnings.filterwarnings(
    "ignore",
    message=r"urllib3 v2 only supports OpenSSL 1\.1\.1\+.*",
    category=Warning,
)

from ui import run


if __name__ == "__main__":
    import multiprocessing

    multiprocessing.freeze_support()
    run()

##version 0.1.0
