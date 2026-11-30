NetOfficeFw/vbamc — MIT
https://github.com/NetOfficeFw/vbamc
Pinned source: 769a94f820e9baf1a2a6fb186ad9b1e242d5ed3b

Local changes: target net8.0 only; use Windows-1251 to preserve Russian source;
exclude the unused SDK-incompatible CLI analyzer; set MS-OVBA SysKind to Mac; add the registered Word object-library reference.
The tool creates source-only MS-OVBA containers. It does not execute or type-check
VBA. Microsoft Word compiles VBA when loading the template.
The .NET compiler is a development dependency only and is not installed with the add-in.

Unused upstream Icons8 images are excluded; code whitespace is normalized.
