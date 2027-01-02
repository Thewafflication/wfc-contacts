# Design

## Programs and libraries

| Part | What it is |
| --- | --- |
| `contacts.exe` | The address book with windows |
| `contactctl.exe` | The same address book on the command line: import, export, search, sync |
| `core/` | The sources both use: cards, books, accounts |
| `lib/wfc-dav` | The library [WFC DAV](../lib/wfc-dav/README.md), a submodule: HTTP, CardDAV, synchronization, content lines |
| `installer` | The setup program, with the library WFC Setup in `lib/wfc-setup` |

A calendar program would take `lib/wfc-dav` and nothing of this repository.

## Storage

Each contact is a vCard file, and the address book is a folder:

```
%APPDATA%\wfc-contacts\             or what WFC_CONTACTS_HOME names
  accounts\<id>.txt                 server, user, protected password
  books\<id>\book.txt               name, account, address, sync token
  books\<id>\journal.txt            what is known of each card (see below)
  books\<id>\cards\<id>.vcf         the cards
  books\<id>\base\<id>.vcf          the server's version of a card changed here
  books\<id>\conflicts\<id>.vcf     our version where the server's won
  books\<id>\removed\<id>.vcf       what was deleted, here or on the server
```

Why files and not SQLite: a card stays exactly the text that came from the
server, with all that this program does not understand; the data can be read,
copied and saved without this program; and no database driver is needed.

`journal.txt` has one line for each change of state: address on the server,
ETag, changed or not, and what the list and the search need (name, sort key,
organization, mail, phones). The last line of a card counts. So a start reads
one file instead of thousands, and a change adds one line. The journal is
written anew when it has many old lines.

The order of writing makes a crash harmless:

- A card from the server: journal line without ETag, the card file, journal
  line with ETag. After a crash in between the ETag is missing, and the next
  synchronization fetches the card again.
- A change here: the base file, journal line "changed", the card file.
- A file is written beside the old one and then put in its place.

Only one program has the address book open at a time (`lock`).

## Cards

A card is a list of lines, and the editor changes only the lines of the fields
that the user changed. All others stay, unknown properties and parameters too.

New cards are vCard 4.0 in local books. In books of a server they have the
newest version that the server says it takes (`supported-address-data`), which
is 3.0 when it says nothing. An existing card keeps its version as long as
the server takes it. vCard 2.1 is converted to 4.0 at import, and never
written.

Groups are cards of their own: `KIND:group` with `MEMBER` in 4.0, and
`X-ADDRESSBOOKSERVER-KIND` and `-MEMBER` in 3.0, as Apple and most servers do.

## Synchronization and conflicts

`contacts.exe` synchronizes after the start, every 15 minutes and 20 seconds
after the last change, but never while a contact is being edited. What goes
wrong then shows in the line below the list, never in a window: nobody asked.
Without a network it tries again after 2, 5 and then 15 minutes. After a
refused password it waits for the user, because some servers lock an account
after several wrong ones. A change that was not sent before the program ends
goes at the next start.

The rules are in the [design of WFC DAV](../lib/wfc-dav/docs/design.md#synchronization).
A conflict shows as a mark on the contact. The user sees both versions side by
side and takes the server's, their own, or both as two contacts. Until then
nothing of it is deleted.

## Setup program

`installer/Build-Installer.ps1` packs both programs into one. It installs in
`%LOCALAPPDATA%\Programs\WFC Contacts` or a folder you choose, and writes only below
`HKCU`: the entry in the list of installed apps, and a file type that Explorer
shows under **Open with** for `.vcf`. It never makes itself the standard program.

- It changes nothing while Contacts is open.
- It keeps a copy of itself as `setup.exe` for the removal. The removal deletes
  the files it has written, by name, and the folder only if it is empty then. A
  hidden `cmd.exe` deletes `setup.exe` after it has ended.
- The contacts in `%APPDATA%\wfc-contacts` stay, always.

Programs that the released WFC builds need the Visual C++ runtime, which a new
Windows does not have. `installer/Build-Wfc.ps1` builds the same version of WFC
with the runtime linked in, and programs made with that one do not need it.

## Releases

`installer/Build-WpmPackage.ps1` packs the setup program for WPM, and the
scripts of the package run it silently. So there is one Contacts on a PC,
whichever way it came. An update does not run the removal of the version before;
when that one is removed from WPM later, its script sees a newer version and
leaves it alone.

Raise the version in both projects, write `docs/releases/<version>.md`, and push
a tag with the version. The workflow Release builds and tests for each
processor, signs the packages with the key whose public half is in
`release_keys`, installs them on clean machines, publishes with `index.json` and
`SHA256SUMS`, and installs once more from the public address. Started by hand it
publishes nothing. The setup programs have no Authenticode signature: WFC up to
0.9.22 does not find its project any more in an .exe that something was appended
to.
