# What aa-compare expects

S3 root: `s3://fbx-data-science/individual/priyanshu/comparsion_aa/incred_10k_cases/`

| Folder / file | Contents |
|---|---|
| `old_legacy/` | legacy outputs, one folder per case |
| `new_develop/` | new outputs, one folder per case |
| `manifest.tsv` | old → new mapping |
| `comparsion_output/` | final results, uploaded only by the run owner (`--upload`) |

- The tool picks up every insights `.json` and `account_report .xlsx` under those folders.
  File names don't matter, and anything else (`session.json`, `done`, xml) is ignored.
- `manifest.tsv` must keep the columns `old_session_id`, `new_session_id` and `status`.
  `new_session_id` must equal the `session_id` inside the new insights JSON.
  If the new run failed, leave `new_session_id` empty and put the reason in `status`.
- Output: one Excel per case in `<out>/sessions/`, plus `<out>/summary.xlsx`. It stays on your laptop;
  nothing goes to S3 unless `--upload` is passed.
