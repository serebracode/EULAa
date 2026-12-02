NetOfficeFw/vbamc — MIT
https://github.com/NetOfficeFw/vbamc
Pinned source: 769a94f820e9baf1a2a6fb186ad9b1e242d5ed3b

Local changes: target net8.0 only; use Windows-1251 to preserve Russian source;
exclude the unused SDK-incompatible CLI analyzer; set MS-OVBA SysKind to Mac; add the registered Word object-library reference.
The tool creates source-only MS-OVBA containers. It does not execute or type-check
VBA. Microsoft Word compiles VBA when loading the template.
The .NET compiler is a development dependency only and is not installed with the add-in.

Unused upstream Icons8 images are excluded; code whitespace is normalized.

Word/Mac compatibility follow-up: enable the CLI document-module option and include
ThisDocument as a host module; emit CRLF source; replace Windows Office/stdole/Word
library locations with the macOS Word bundle paths. Office library version 2.8 and
Word version 8.7 match the native type libraries inspected on the development Mac.
These changes have structural regression coverage, but successful loading/compilation
in Word is not established by source extraction or Open XML validation.

Registered native library identifiers use LibidReferenceKind H (Macintosh), not G
(Windows); see MS-OVBA 2.1.1.8. Changing the pathname without changing this discriminator
left an invalid platform description in 2.0.2. Regression checks reject G references.

2.0.4 supersedes the library assumptions above using a Word-created native Mac probe:
only Normal (REFERENCEPROJECT, *\DNormal) and Office (registered *\H, version 2.0,
relative mso.tlb) are emitted. Word and VBA are host-provided. Unused MSForms control
references from the probe are not copied. Normal's observed version fields are
0x6D321524 / 4; compatibility with other Normal/Word builds remains unverified.
The sanitized native records are checked byte-for-byte in tests/fixtures; no user
VBA source, document text or user-specific paths are stored. The native probe uses
SysKind 3 even on this 64-bit Mac and omits optional PROJECTCOMPATVERSION; match that.
Keep codepage 1251 to preserve the product's Russian VBA source, not the probe's
codepage 10000. Correct the relative-LIBID size bug in ReferenceProjectRecord and
make its version fields explicit. Source extraction is not a Word compilation test.

2.0.5: emit Mac Cyrillic codepage 10007. CP1251 bytes were interpreted as Mac Cyrillic
by Word on the user's Mac, reproducing the observed uppercase/я corruption exactly.
Independent extraction checks the new codepage and complete source roundtrip.

2026-12-02: added source-built UserForm designer modules and Forms control references.
`FormDesignerStorage` emits an empty MS-OFORMS designer; runtime controls/events are
owned by License Builder sources. No third-party VBA payload or cached type library
is embedded. See docs/native-verification.md for Microsoft format references and
limits: actual Word host library binding/runtime is not validated by this compiler.
