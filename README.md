# WFC Contacts

An address book for Windows. It works without a network, and keeps itself the
same as a CardDAV server when you have one (Nextcloud, Fastmail, Radicale and
others follow that standard). It is written in VB6 and built with
[WFC](https://github.com/Thewafflication/wfc).

![The main window, with made-up contacts](docs/images/contacts.png)

Two programs use the same address book:

- `contacts.exe` has windows.
- `contactctl.exe` works on the command line: `contactctl help` lists what it can do.

## Install

Run `wfc-contacts-setup-<x64, x86 or arm64>-<version>.exe` of the
[latest release](https://github.com/Thewafflication/wfc-contacts/releases/latest). It installs for you only, without administrator rights, and puts Contacts
in the start menu. Run a newer one to update. Windows lists it under **Installed
apps**, where you can remove it; your contacts stay.

Without a window: `/silent`, with `/folder:<path>`, `/desktop` for a shortcut
there, `/novcf` to leave `.vcf` files alone, `/log:<file>`, or `/remove`. The exit
code is 0 when all went well.

The setup program is not signed, so Windows may warn about it after a download.

Or let [WPM](https://github.com/Thewafflication/wpm) do it: each release is a
signed WPM repository. WPM runs the same setup program without a window, for the
user who runs WPM:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-contacts/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-contacts/releases/latest/download
wpm update
wpm install wfc-contacts
```

Later, `wpm update` and `wpm upgrade wfc-contacts`. To remove it:
`wpm remove wfc-contacts-<x64, x86 or arm64>-<version>`.

## What works

- People, companies and groups, with photos and any number of phones, mail
  addresses, postal addresses and web pages.
- Search while you type, in all fields. `muller` finds Müller, and a number is
  found without its spaces.
- Import of vCard 2.1, 3.0 and 4.0, export as 3.0 or 4.0. Properties that the
  program does not know stay as they are.
- CardDAV accounts: the server is found from an e-mail address, a domain or a
  web address. Several address books, changes in both directions.
- It synchronizes by itself: after the start, every 15 minutes, and 20 seconds
  after a change. **Account**, **Synchronize automatically** turns that off.
- When a contact was changed here and on the server, changes to different
  fields are put together. When they do not fit together you see both versions
  and choose. The other version is kept in a folder.

[docs/standards.md](docs/standards.md) has the details of each standard.

## What does not work yet

- **Google, Microsoft and others that sign in with OAuth.** Services with an
  app password, such as iCloud, should work. None was tried.
- The only real server it was tried with is Radicale 3.9.4, on the same PC.
- Importing is slow: 500 contacts took about 20 seconds on one PC. The first start
  after 0.2 writes all files once, 900 contacts in 18 seconds there.
- The mouse wheel does not move the lists.
- No printing, no CSV files, no search for duplicates.
- The password of a proxy cannot be set.
- It needs Windows 10 or later, and was not tried on Windows 10 itself. The
  programs for x86 and ARM64 were tried by the build service only.

## Safety

- The connection is always `https`, and the certificate is always checked.
  There is no switch to turn that off. Plain `http` works only to this PC.
- Your password goes only to the server you named. When that one sends the
  program to another server, you are asked first.
- Windows protects the saved password (DPAPI): only your Windows user on this
  PC can open it. The contacts themselves are plain files in your profile.

## Your contacts are files

Each contact is a vCard file in your Windows Contacts folder, usually
`C:\Users\<you>\Contacts\<address book>\Mary Smith.vcf`. You can add, edit,
rename, copy and delete them in Explorer; Contacts takes it over within seconds,
or at its next start, and sends it to the server of that address book.

- **Other programs can see this folder**, and so can backup and sync programs,
  such as OneDrive when it is set to copy it.
- When many files or the whole folder are gone, Contacts asks first. It
  deletes nothing here or on the server until you say so.
- Files that are not whole yet wait. A file with several cards stays as it is,
  and each of its contacts gets a file of its own.
- Contacts sees only the folders of its address books. It leaves `.contact`
  files, other files, and the icon of the Contacts folder itself alone.

`%APPDATA%\wfc-contacts` has the accounts, a copy of each card to notice and
merge changes, and what was deleted. Keep both folders for a full backup; the
password works on this PC only. Removing the program deletes neither.

## Build

You need WFC 0.9.20 or later on the `PATH`.

```powershell
git submodule update --init
./Build.ps1
```

The programs are in `bin` then. On a PC without the Visual C++ runtime they may
need its [installer](https://learn.microsoft.com/cpp/windows/latest-supported-vc-redist).

To give Contacts away, build it with a WFC that has the runtime linked in. This
writes the setup program to `out/installer`:

```powershell
./installer/Build-Wfc.ps1
./installer/Build-Installer.ps1 -Wfc out/wfc-0.9.22-x64/wfc.exe
```

GitHub builds and tests them for x64, x86 and ARM64 with each push to `master`.
[installer/art/draw.py](installer/art/draw.py) draws the icon.

## Test

```powershell
./tests/Run-Tests.ps1
```

It needs Python 3.9 and takes about a minute. It starts a CardDAV server on
127.0.0.1 and uses made-up contacts only. `-Real <address> -User -Password`
runs the programs against another server, for example Radicale. The setup
program is tested too when it is built.

## Folders

| Folder | What is in it |
| --- | --- |
| `app` | The program with windows |
| `cli` | The program for the command line |
| `core` | Cards, address books, accounts |
| `lib/wfc-dav` | [WFC DAV](lib/wfc-dav/README.md), the library for CardDAV and CalDAV |
| `lib/wfc-setup` | WFC Setup, the library for the setup program |
| `installer` | The setup program and its pictures |
| `docs` | [Design](docs/design.md) and [standards](docs/standards.md) |
| `tests` | The tests |

GPL 3, see [LICENSE](LICENSE).
