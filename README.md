# test
Testing

## Building the mapping dictionaries

`build_mapping_dicts.py` reads the archive of completed triage forms and their loss runs and writes the mapping
dictionaries the triage automation uses (raw loss run header -> triage template field label). It replaces
`create_mapping_dicts_v2.py` (WC / TTD / PTR) and `create_mapping_dict_liab.py` (LIAB).

```
python build_mapping_dicts.py "W:\TPA Triage Archive" --template Consultant_Triage_Template_New.xlsx --out mapping_out
python build_mapping_dicts.py "W:\TPA Triage Archive" --tpa Zurich --tpa CorVel      # only some TPA folders
python build_mapping_dicts.py "W:\TPA Triage Archive" --existing .                   # merge into the current dictionaries
```

Outputs (in `--out`): `All_TPA_Mapping_Dict.json`, `<TPA>_Mapping_Dict.json` per TPA, `Master_Mapping_Dict_LIAB.json`,
`TTD_master_dict.json`, `PTR_master_dict.json`, and `Mapping_Dict_Build_Report.xlsx`:

- **Folders**: files found per client folder and any problems (e.g. no loss run matching a filled triage sheet)
- **Rows**: every triage row with a column letter, the loss run header it points to, and whether it was used or why not
- **Conflicts**: headers mapped to different fields by different triages (majority wins), incl. existing entries
- **Unknown labels**: triage labels that don't match the current template; add them to `LABEL_ALIASES` in the script

Archive layout: `<archive>\<TPA>\<client folder>\` holding a file with "triage" in its name plus the loss run files
(in the same folder or a subfolder). Triage and loss run sheets are recognised by name ignoring case and punctuation
(`WC Loss Run`, `WC_Loss_Run`, `LIAB_Loss_Run`, `Liability Loss Run - ALGLPL`, `TTD`, `PTR`, `WC_PTR`, ...).
