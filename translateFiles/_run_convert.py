import subprocess, sys

result = subprocess.run(
    [sys.executable, r"c:\Users\admin\Documents\trae_projects\My Project\AI Analysis\profit\convert_bsf_data.py"],
    capture_output=True, text=True, timeout=120
)

with open(r"c:\Users\admin\CodeBuddy\AI Analysis\translateFiles\_run_convert.log", "w", encoding="utf-8") as f:
    f.write("=== STDOUT ===\n")
    f.write(result.stdout)
    f.write("\n=== STDERR ===\n")
    f.write(result.stderr)
    f.write(f"\n=== exitcode={result.returncode} ===\n")

print("done, exit=", result.returncode)
