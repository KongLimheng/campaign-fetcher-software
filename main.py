import os
import ujson as json
from multiprocessing import Pool, cpu_count
from concurrent.futures import ThreadPoolExecutor

# ---------------- CONFIG --------------------

INPUT_DIR = "6a76d8ba-3515-406d-becc-5329e68affb9"
OUTPUT_DIR = "CampaignConverted"
BATCH_SIZE = 200     # how many files per CPU batch
THREADS_PER_BATCH = 20  # threaded IO inside each batch

SUBJECT_LINES = [
    "Unlock Your Favorite Sounds: Convert Videos to MP3 in Seconds!",
    "Elevate Your Audio Game: Effortless Video to MP3 Conversions Await!",
    "Transform Your Videos into Sound: Discover Hassle-Free MP3 Conversions!",
    "Turn Videos into Music: Try MP3ify for Free Today!",
    "Unleash Your Music: Convert Videos to MP3 Effortlessly!",
]

DEFAULT_FIRST = "a"
DEFAULT_LAST = "b"

# --------------------------------------------


def process_file(filename):
    """Fast read → convert → write using ujson."""
    in_path = os.path.join(INPUT_DIR, filename)
    out_path = os.path.join(OUTPUT_DIR, filename)

    try:
        with open(in_path, "r", encoding="utf-8") as f:
            src = json.load(f)

        content_pre = src.get('content')
        subject = [src.get("subject")]

        base = {
            "account_id": src.get("account_id"),
            "email": src.get("email"),
            "status": src.get("status"),
            "proxy": src.get("proxy"),
            "security_answer": src.get("security_answer"),
            "id": src.get("id"),
            "scheduled_at": src.get("scheduled_at"),
            "recipients": []
        }

        recipients = src.get("recipients", [])

        for i, r in enumerate(recipients):
            base["recipients"].append({
                "id": r["id"],
                "email": r["email"],
                "first_name": "",
                "last_name": "",
                "status": r["status"],
                "address": None,
                "city": None,
                "state": None,
                "country": None,
                "postal_code": None,
                "phone": None,
                "company": None,
                "custom_field_1": None,
                "custom_field_2": None,
                "custom_field_3": None,
                "content": content_pre,
                "subject_lines": subject
            })

        # Ultra-fast write
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(json.dumps(base, indent=2))

    except Exception as e:
        print("ERROR:", filename, "=>", e)


def process_batch(batch_files):
    """Each CPU core processes a batch in parallel using threads for IO."""
    with ThreadPoolExecutor(max_workers=THREADS_PER_BATCH) as executor:
        executor.map(process_file, batch_files)


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    files = [f for f in os.listdir(INPUT_DIR) if f.endswith(".json")]
    total = len(files)

    print(f"Found {total} JSON files.")

    # Create batches
    batches = [files[i:i+BATCH_SIZE] for i in range(0, total, BATCH_SIZE)]
    workers = min(cpu_count()-1, len(batches))

    print(f"CPU Cores: {cpu_count()}")
    print(
        f"Using {workers} CPU workers, {THREADS_PER_BATCH} threads per worker.")
    print(f"Batch size: {BATCH_SIZE} files")

    with Pool(workers) as p:
        p.map(process_batch, batches)

    print("✓ All files processed successfully!")


if __name__ == "__main__":
    main()
