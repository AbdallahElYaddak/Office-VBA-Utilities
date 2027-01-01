## Contributing

Issues and pull requests are welcome.

- **Report a bug** with the module and version (from its header), the Office
  application and its bitness, and the smallest code that shows the fault.
- **One module per pull request** where possible. In the module you change:
  bump `Version:` in the header and add a Change Log entry, keep the banner
  (`' Library: VBA-Utilities`) and the Dependencies section in their fixed format,
  and export it from the VBE (`VBComponent.Export`, CRLF line endings). Then run
  `python scripts/vbu.py changelog --write <Module>` and
  `python scripts/vbu.py readme`, and commit what they change.
- **Forms:** commit the `.frm`, the `.frx` and the layout twin
  (`scripts/Export-FormManifest.ps1 -Form <name>`).
- **Before you push:** `python scripts/vba_lint.py <file>` and
  `python scripts/test_vbu.py`. CI runs these, the Change Log archive check and
  the form-twin check on every pull request; it must be green before a merge.
- **Third-party code:** name its author, source and license in the header.
  Code without a license that allows reuse (forum posts without one, sites
  that do not say) cannot be accepted.
- **License:** contributions are accepted under this repository's license.
