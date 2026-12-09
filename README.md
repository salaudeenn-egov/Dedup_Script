# Nasarawa SMC 2026 - duplicate children and the cohort

Two ways to find the same child entered under more than one Individual ID, and what that does to the
cohort (children treated in Cycle 1 AND every later cycle). Both read the same data.

Contains child names and IDs: internal use only. Do not share outside the team.

## What is in this folder

| File | What it is |
|---|---|
| `data/Nasarawa_CHILDREN_TREATED_DEDUP_20261208_090513.zip` | The data: children-treated extract, Cycles 1-5 (15 Excel parts, 5,309,061 rows) |
| `data/Nasarawa Cohort Data.csv` | The team's cohort numbers (used only for the D&E Cross-check sheet) |
| `run_dne_dedup.py` | Approach 1: D&E method, start to end, one script |
| `run_ai_innovation_dedup.py` | Approach 2: AI Innovation method, start to end, one script |
| `output/` | The Excel results land here |
| `work/` | Saved parts of the data so a re-run is faster (safe to delete) |

## How to run

```
pip install pandas numpy python-calamine xlsxwriter metaphone jellyfish psutil

python run_dne_dedup.py              # about 6 min  -> output/Nasarawa_DnE_Cohort.xlsx
python run_ai_innovation_dedup.py    # about 12 min -> output/Nasarawa_AII_Cohort.xlsx
```

- Settings are at the top of each script (state, zip, cycles). Nothing else needs editing.
- Quick test on one LGA: set `TEST_LGA = "Toto"` at the top.
- RAM: the D&E script needs about 3 GB free, the AI Innovation script about 5 GB. Close browsers and other
  apps first. If RAM gets low the script stops cleanly; run it again and it continues from the saved parts.
- Another state: put its extract zip in `data/` and change `STATE` and `INPUT_ZIP` at the top.
- If the zip named in `INPUT_ZIP` is not there, the scripts use the newest `<STATE>_CHILDREN_TREATED*.zip` in `data/`.

## The two approaches in plain words

Treated = Administration Status `ADMINISTRATION_SUCCESS`; each ID counted once per cycle.

### Approach 1 - D&E

| Step | What happens |
|---|---|
| Child key | ward + full child name (given + family) + household head name + age + gender |
| Type 1 | same ID given the same product again in a cycle. One child, so **never merged** |
| Type 2 | a different ID with the same key, same CDD |
| Type 3 | a different ID with the same key, different CDD |
| Merge | IDs that share a key in any cycle count as one child |
| Kept ID | the ID dosed first (earliest treatment time) |

Strong: simple, catches a child re-registered in a later cycle in a new household.
Weak: names must be typed exactly the same; no birth-date check; age is "age at the visit", so the same child
can get a different key in a later cycle.

### Approach 2 - AI Innovation

| Step | What happens |
|---|---|
| Shortlist | pairs in the same household, within 100 m, or on the same phone, with a similar name key, birth dates at most 430 days apart |
| Name test | same name / same words in another order / spelled differently / sounds the same |
| Link | names match AND (same household OR same head name within 50 m) AND the birth dates agree |
| Merge | linked IDs form one group = one child |
| Kept ID | first come: the earliest timestamp (visit time on the phone) |

Strong: catches spelling differences; stricter place and birth-date checks, so fewer wrong merges.
Weak: misses a child re-registered in a new household in a later cycle; can merge twins with sound-alike
names (for example Hassan / Hussaini). Twins are marked yellow for information only.

## The output files

**`Nasarawa_DnE_Cohort.xlsx`**: Impact | With duplicates | Without duplicates | Cross-check | Merged IDs | Duplicates

**`Nasarawa_AII_Cohort.xlsx`**: Impact | With duplicates | Without duplicates | Duplicates found

| Column | Meaning |
|---|---|
| Merged ID (duplicate) / Kept ID | the ID counted as a duplicate / the ID that stays |
| Beneficiary ID (duplicate / kept) | the Beneficiary ID next to each Individual ID |
| LGA, Ward, CDD, Child, Gender, Date of birth, Head, Age (duplicate / kept) | both children side by side, from their first visit |
| Timestamp child 1 / child 2 (AI) | first-visit time of each child, Nigeria time |
| Merge type (D&E) | Type 2, Type 3, both, or "Matched across cycles only" (same key, never flagged together in one cycle) |
| Cycles compared (D&E) | duplicate vs kept: same cycles / some overlap / no overlap (split history) |
| Treated in Cycle 1..5 | was the duplicate ID treated in that cycle |
| Treated cycles (kept) | cycles the kept ID was treated in |
| Adds a cycle to the kept child | Yes = the duplicate was treated in a cycle the kept ID was not; merging fills that gap |
| Counted twice in Cycle k | 1 = both IDs were treated in that cycle, so the child was counted twice |
| Reason (AI) | why the two IDs were linked, in plain words |
| Likely twins / Twin level (AI) | dark yellow = different first name + same CDD + under 1 min apart; light yellow = different first name and same household + birth date, or same CDD within 30 min |

## Why "without duplicates" can be higher than "with duplicates" on the multi-cycle rows

Merging does two things:

1. **Removes a double count.** Two IDs of one child treated in the same cycles become one child, so the rows go down.
2. **Joins a split history.** ID A treated in Cycles 1-2 and ID B in Cycles 3-5 are one child treated in all
   5 cycles. Before the merge neither ID was in the "all 5 cycles" row; after it, the child is. That row goes up.

Cycle 1 can only go down. The multi-cycle rows go up when there are more joins than double counts.

## Checks built into the scripts

- Per cycle, the sum of "Counted twice" equals the drop in children treated (with minus without).
- D&E: every Type 2 / Type 3 ID sits in a merged group.
