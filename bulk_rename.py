import re
from pathlib import Path

folder_path = Path(r"file path")
names_file = Path(r"path to filesNames.txt")

# Set to True to preview changes without renaming anything
DRY_RUN = True

# Read non-empty lines and strip trailing newlines/spaces
new_names = [
    line.strip()
    for line in names_file.read_text(encoding="utf-8").splitlines()
    if line.strip()
]

def natural_sort_key(path: Path):
    # Splits "file_10.jpg" into ["file_", 10, ".jpg"] so numbers compare as ints
    return [
        int(part) if part.isdigit() else part.lower()
        for part in re.split(r"(\d+)", path.name)
    ]

# Sort existing files so the order is predictable
existing_files = sorted(
    [f for f in folder_path.iterdir() if f.is_file()],
    key=natural_sort_key,
)

if len(existing_files) != len(new_names):
    raise ValueError(
        f"Count mismatch: {len(existing_files)} files in folder vs. "
        f"{len(new_names)} lines in text file."
    )

for old_file, raw_new_name in zip(existing_files, new_names):
    new_path = Path(raw_new_name)

    # Keep the original file extension if the line in the text file didn't include one
    if not new_path.suffix:
        new_path = new_path.with_suffix(old_file.suffix)

    target_file = folder_path / new_path.name

    if target_file.exists() and target_file != old_file:
        raise FileExistsError(f"Target already exists: {target_file}")

    print(f"{old_file.name}  -->  {target_file.name}")

    if not DRY_RUN:
        old_file.rename(target_file)

print("Dry run complete. Set DRY_RUN = False to apply renames." if DRY_RUN else "Renaming complete!")
