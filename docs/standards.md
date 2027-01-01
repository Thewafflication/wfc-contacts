# Standards

Read at the source (rfc-editor.org and the IANA registry of vCard elements) in
December 2026.

| Standard | What it is | State here |
| --- | --- | --- |
| RFC 6350 | vCard 4.0 | read and written |
| RFC 6868 | `^n`, `^'` and `^^` in parameters | read and written |
| RFC 2425, 2426 | vCard 3.0 | read and written |
| vCard 2.1 (versit) | the format of old phones | read only, becomes 4.0 |
| RFC 9554 | more parts of names and addresses, new properties | kept; the parts go when the user changes that name; no fields for them |
| RFC 6474, 6715, 6869, 7852, 8605 and the other registered properties | | kept, no fields for them |
| RFC 9555, 7095 | contacts as JSON (JSContact, jCard) | no |
| RFC 6352 | CardDAV | address books, `addressbook-multiget`, `supported-address-data`, UID conflicts; no search on the server (`addressbook-query`) |
| RFC 4918, 5689 | WebDAV, MKCOL with properties | what CardDAV needs; no locks |
| RFC 6578 | sync-collection | yes, and plain listing for servers without it |
| RFC 6764 | finding the server from an e-mail address | SRV, TXT and `/.well-known/carddav` |
| RFC 5397, 3744 | current user, privileges | to find the address books, and to see which are read only |
| RFC 7617, 7616 | Basic and Digest sign-in | yes; no OAuth |

"Kept" means: a property stays in the card, character for character, through
import, editing, synchronization and export. A server may still change it:
Radicale 3.9.4 puts a `\` before `;` and `,` in properties it does not know, and
writes names in capitals.

## What the editor shows

Names (five parts and the whole), organization and department, job title,
nickname, birthday, anniversary, categories, note, photo, phones, mail
addresses, postal addresses, web pages, messengers, company or person, and
groups.

## From one version to another

A card changes its version only when it is exported as another one, when a
server does not take its version, or when it is 2.1.

| 3.0 | 4.0 |
| --- | --- |
| `TYPE=pref` | `PREF=1` |
| `TYPE=internet`, `postal`, `parcel`, `intl`, `dom` | go |
| `PHOTO;ENCODING=b;TYPE=JPEG:...` (also `LOGO`, `SOUND`, `KEY`) | `PHOTO:data:image/jpeg;base64,...` |
| `BDAY:1985-04-12` | `BDAY:19850412` |
| `X-ANNIVERSARY` | `ANNIVERSARY` |
| `GEO:1.5;2.5` | `GEO:geo:1.5,2.5` |
| `SORT-STRING` | `N;SORT-AS=...` |
| `X-ADDRESSBOOKSERVER-KIND`, `-MEMBER` | `KIND`, `MEMBER` |
| `X-ABShowAs:COMPANY` | `KIND:org` |
| `UID:<uuid>` | `UID:urn:uuid:<uuid>` |
| `LABEL`, `MAILER`, `CLASS`, `NAME` | `X-LABEL` and so on |

From 4.0 to 3.0 the same table is read from right to left. Two things get lost
there: a `PREF` other than 1, and the parts of names and addresses that RFC
9554 adds (they repeat what is in the parts before).
