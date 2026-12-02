"""
End-to-end orchestrator: MARS -> ALP.

Give it a source Excel (with SHA256 values). It:

    1. Runs the MARS flow (you log into MARS when prompted), populating
       the Package column and saving to <input>_populated.xlsx.
    2. Then automatically runs the ALP flow on that same populated file
       (you log into ALP when prompted), filling the ALP result columns.
    3. Produces one final Excel with everything.

Two manual login pauses: MARS first, then ALP. Credentials are never
stored -- the browser opens and waits for you to sign in.

Usage:
    python src/run_all.py "C:\\path\\to\\mybatch.xlsx"
"""

import sys
from pathlib import Path

from main import run_mars
from alp_main import run_alp


def derive_output_path(input_file):
    """mybatch.xlsx -> mybatch_populated.xlsx (same folder)."""
    p = Path(input_file)
    return str(p.with_name(f"{p.stem}_populated{p.suffix}"))


def main():
    if len(sys.argv) < 2:
        print('Usage: python src/run_all.py "C:\\path\\to\\mybatch.xlsx"')
        return

    input_file = sys.argv[1]

    if not Path(input_file).exists():
        print(f"Input file not found: {input_file}")
        return

    output_file = derive_output_path(input_file)

    print("=" * 70)
    print("MARS -> ALP  END-TO-END RUN")
    print("=" * 70)
    print(f"Input      : {input_file}")
    print(f"Output      : {output_file}")
    print("=" * 70)
    print()
    print("PHASE 1 of 2: MARS. A browser will open -- log into MARS when")
    print("prompted. This phase fills the Package column.")
    print()

    # -----------------------------------------------------------------
    # PHASE 1 - MARS
    # -----------------------------------------------------------------
    mars_ran = run_mars(input_file, output_file, pause_at_end=False)

    if not mars_ran:
        print()
        print("MARS phase did not run (no records or failed to start).")
        print("Stopping before ALP.")
        return

    # -----------------------------------------------------------------
    # PHASE 2 - ALP (on the populated file)
    # -----------------------------------------------------------------
    print()
    print("=" * 70)
    print("PHASE 1 COMPLETE -> STARTING PHASE 2 (ALP)")
    print("=" * 70)
    print(f"ALP will now run on: {output_file}")
    print("A browser will open -- log into ALP when prompted.")
    print("=" * 70)

    run_alp(output_file)

    print()
    print("=" * 70)
    print("END-TO-END RUN COMPLETE")
    print("=" * 70)
    print(f"Final Excel: {output_file}")
    print("=" * 70)


if __name__ == "__main__":
    main()
