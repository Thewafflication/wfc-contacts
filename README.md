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

Run `wfc-contacts-setup-x64-<version>.exe`; [Build](#build) says how to make
it. It installs for you only, without administrator rights, and puts Contacts
in the start menu. Run a newer one to update. Windows lists it under **Installed
apps**, where you can remove it; your contacts stay.

Without a window: `/silent`, with `/folder:<path>`, `/desktop` for a shortcut
there, `/novcf` to leave `.vcf` files alone, `/log:<file>`, or `/remove`. The exit
code is 0 when all went well.

The setup program is not signed, so Windows may warn about it after a download.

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
- Importing is slow: 500 contacts took 6 to 10 seconds.
- The mouse wheel does not move the lists.
- No printing, no CSV files, no search for duplicates.
- The password of a proxy cannot be set.
- It needs 64-bit Windows 10 or later, and was tried on Windows 11 only.

## Safety

- The connection is always `https`, and the certificate is always checked.
  There is no switch to turn that off. Plain `http` works only to this PC.
- Your password goes only to the server you named. When that one sends the
  program to another server, you are asked first.
- Windows protects the saved password (DPAPI): only your Windows user on this
  PC can open it. The contacts themselves are plain files in your profile.

Your contacts are in `%APPDATA%\wfc-contacts`, one vCard file each. Copy that
folder and you have a backup; the password in it works on this PC only.

## Build

You need WFC 0.9.20 or later on the `PATH`.

```powershell
git submodule update --init
./Build.ps1
```

The programs are in `bin` then. On a PC without the Visual C++ runtime they may
need its [installer](https://learn.microsoft.com/cpp/windows/latest-supported-vc-redist).

The setup program, in `out/installer`:

```powershell
./installer/Build-Installer.ps1 -Wfc <wfc.exe with the runtime linked in>
```

[The design](docs/design.md#setup-program) says how to get such a `wfc.exe`.
Without `-Wfc` it takes the one on the `PATH`, for trying it on this PC.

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
