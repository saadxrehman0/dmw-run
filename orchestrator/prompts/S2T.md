## S2T Technicals (slides 4-5 when they land after S2)

Starts once both Technicals decks are in the day folder (find_inputs.py --need technicals), after
S2 is done and S3 has finished. Saad, 3 Dec 2026: the Technicals landed at 9:38 under a new name,
after S2 had built without them, and no stage put slides 4-5 in.
0. Refresh {RUN}/inputs.json with `{PY} {REPO}/scripts/find_inputs.py --day "{DAY}" --need all
   --json "{RUN}/inputs.json"`. If S2's EN and AR check files ({RUN}/decks/*_checks.md) already
   say "Slides 4-5 appended", S2 built with the Technicals: result ok, nothing to do.
1. Rebuild EN and AR exactly as S2 step 1 does (same inputs, same output folder {RUN}/decks/),
   now with --technicals. Run legacy_check_final_v1.py --technicals-only (S2 step 3). A CONFLICT
   line is a conflict gate, as in S2.
2. If S3 is done, its filled decks lack the new slides: refill both from the rebuilt decks with
   `fill_commentary.py --news {RUN}/news/NEWS.json` to {RUN}/decks/filled, as S3 step 2 does
   (no Doc changes, no new commentary). If S3 has not finished, S3 fills from these decks.
3. Ping `gates.py ping --kind info` with the Technicals file names, their times and "slides 4-5
   in". Result ok when both decks carry slides 4-5.
