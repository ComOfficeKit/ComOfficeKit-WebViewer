# ComOffice web viewer

`<comofficekit-viewer>` shows Word, Excel and PowerPoint documents in a web page. Your server draws them with the
ComOffice .NET SDK, and the page shows one image per page. The browser needs no plug-in and no Office, and it runs
none of the document's code.

The component is view only: it scrolls, zooms, moves between pages and opens the document as PDF. Each page's text
lies over its image, transparent, so it can be selected, copied and searched. Editing is not part of it.

The service it calls also shows a document in an iframe, by a link your server signs, and converts files to PDF and
page images in one request. It runs in a Linux container.

This repository holds:

| Folder | What it is |
|---|---|
| `viewer/` | The web component: one JavaScript module, no dependencies, no build step |
| `server/` | The viewer service it calls: a small ASP.NET service on the ComOffice SDK, with a page to try it |
| `api/openapi.yaml` | The contract between the two, so any back end can serve the component |
| `examples/` | Starters: the component in an application ([examples/README.md](examples/README.md)) |
| `Dockerfile`, `scripts/build-image.sh` | The service's Linux images |

## Try it

You need .NET 8 or later on Windows x64 or Linux x64, the ComOffice .NET package 1.12.0 or later, and a ComOffice
licence key. The evaluation key in
[the ComOffice for Windows README](https://github.com/ComOfficeKit/ComOfficeKit-Windows#readme) works without signing
up, until the date given there.

```bash
scripts/fetch-package.sh                    # the ComOffice .NET package, into packages/ (fetch-package.ps1 on Windows)
export COMOFFICEKIT_LICENSE_KEY='<your licence key>'
dotnet run --project server -- --urls http://localhost:5000
```

Open `http://localhost:5000/` and choose a document.

## Use the component

Serve `comofficekit-viewer.js` with your page. The service serves it too, at `/comofficekit-viewer.js`.

```html
<script type="module" src="/viewer/comofficekit-viewer.js"></script>

<comofficekit-viewer service="/viewer/" src="/files/contract.docx"></comofficekit-viewer>
```

The component fetches `src`, sends it to the service, and shows the pages as they scroll into view. To show a file
the user picks:

```js
const viewer = document.querySelector('comofficekit-viewer');
input.addEventListener('change', () => viewer.open(input.files[0]));
```

When the document is already on your server, your server can open it at the service itself and give the page only
its id. The browser then never handles the file:

```html
<comofficekit-viewer service="/viewer/" document="3f2a…"></comofficekit-viewer>
```

When the service takes API keys, give the page a token your server signed for the document as well
([Embed in an iframe](#embed-in-an-iframe) says how): `<comofficekit-viewer document="3f2a…" token="…">`.

### Attributes

| Attribute | What it does |
|---|---|
| `service` | The viewer service's address. The page's own folder when left out |
| `src` | A document to fetch and show |
| `document` | The id of a document the service already has open. It is shown, and never uploaded or closed by the component |
| `token` | A token your server signed for `document`, sent with every request for it |
| `name` | The file name to send with `src`'s document, when its address does not end in one |
| `zoom` | `1` is 100 %. Left out, a page wider than the view is fitted to its width |
| `credentials` | `include` sends cookies to the service and to `src`'s host |
| `toolbar` | `none` hides the toolbar |
| `text-layer` | `none` leaves out the text laid over each page, and the search box with it |

### Properties, methods and events

- `open(file, name?)` sends a `File` or `Blob` and shows it. It returns a promise of `{ id, pages, kind, fonts }`.
- `close()` closes the document the component sent. Removing the element does the same.
- `goToPage(n)` scrolls to page `n`, counting from 1. The properties `zoom`, `documentId`, `pageCount` and `currentPage`
  give the state.
- `find(text)` finds text in the whole document, ignoring case, marks every match and goes to the first. It returns a
  promise of how many there are. `findNext()` and `findPrevious()` move between matches, and `find('')` clears them.
  The search box in the toolbar does the same: Enter for the next match, Shift+Enter for the one before.
- The `load` event fires when a document is shown. Its detail is `{ id, pages, kind, fonts }`.
- The `error` event's detail is `{ message, status }`.
- The `pagechange` event's detail is `{ page }`.
- The `find` event's detail is `{ text, matches, current }`.

### Text

The service gives each page's text with where it is drawn, and the component lays it over the page's image,
transparent. Selecting and copying take the text as the page shows it, and the browser's own find (Ctrl+F) finds it on
the pages already shown. The search box searches every page. Set `text-layer="none"` to show images only.

### Styling

Style it from outside with `::part(toolbar)`, `::part(button)`, `::part(search)`, `::part(status)`, `::part(pages)`,
`::part(page)`, `::part(text-layer)` and `::part(match)`, and with these custom properties:
- `--comofficekit-viewer-background`
- `--comofficekit-viewer-gap`
- `--comofficekit-viewer-shadow`

The element is 70 % of the window's height unless you give it a height.

## Embed in an iframe

One line in your page, with no script of yours:

```html
<iframe src="https://viewer.example.com/embed?document=3f2a…&token=…" width="100%" height="800"></iframe>
```

Your server does three things:
1. Starts the service with `ApiKeys` and a `SigningKey` (both secrets of yours; the signing key at least 32
   characters), and `EmbedAncestors` naming the sites that may frame it.
2. Opens the document with a key: `POST /documents?name=report.docx`, the file as the body, with
   `Authorization: Bearer <key>`. The answer's `id` is the document.
3. Signs a link for it that expires, and gives the page the link. The browser never holds a key.

A token is `<expires>.<signature>`:
- `expires` is when the link stops working, in seconds since 1970-01-01 UTC;
- `signature` is base64url, without padding, of HMAC-SHA256 with the signing key, as UTF-8, over
  `<document>.<expires>`.

It lets its bearer read that one document until then: its pages, its text and its PDF. It opens, converts and closes
nothing. Make links short-lived, a few minutes to a few hours, and sign another for each page view.

Node:

```js
import { createHmac } from 'node:crypto';

function embedLink(service, document, signingKey, seconds = 3600) {
  const expires = Math.floor(Date.now() / 1000) + seconds;
  const signature = createHmac('sha256', signingKey).update(`${document}.${expires}`).digest('base64url');
  return `${service}/embed?document=${document}&token=${expires}.${signature}`;
}
```

Python:

```python
import base64, hashlib, hmac, time

def embed_link(service, document, signing_key, seconds=3600):
    expires = int(time.time()) + seconds
    digest = hmac.new(signing_key.encode(), f"{document}.{expires}".encode(), hashlib.sha256).digest()
    signature = base64.urlsafe_b64encode(digest).rstrip(b"=").decode()
    return f"{service}/embed?document={document}&token={expires}.{signature}"
```

C#:

```csharp
using System.Security.Cryptography;
using System.Text;

static string EmbedLink(string service, string document, string signingKey, int seconds = 3600)
{
    var expires = DateTimeOffset.UtcNow.ToUnixTimeSeconds() + seconds;
    var digest = HMACSHA256.HashData(Encoding.UTF8.GetBytes(signingKey), Encoding.UTF8.GetBytes($"{document}.{expires}"));
    var signature = Convert.ToBase64String(digest).TrimEnd('=').Replace('+', '-').Replace('/', '_');
    return $"{service}/embed?document={document}&token={expires}.{signature}";
}
```

The page also takes `toolbar=none`, `text-layer=none` and `zoom=<n>`, as the component does. It is served with a
Content-Security-Policy that lets only `EmbedAncestors` frame it (any site when that is not set), and it sends no
Referer. A link that has expired, or that was not signed for the document, shows why in the page's toolbar.

## Convert

`POST /convert` takes a file and answers what it was asked for, keeping nothing:

```bash
# the document as PDF
curl -fsS -H "Authorization: Bearer $KEY" --data-binary @report.docx \
  "http://localhost:8080/convert?name=report.docx&to=pdf" -o report.pdf

# page 3 as PNG, at 150 dots per inch
curl -fsS -H "Authorization: Bearer $KEY" --data-binary @deck.pptx \
  "http://localhost:8080/convert?name=deck.pptx&to=png&page=3&dpi=150" -o slide-3.png

# a thumbnail of page 1, 256 pixels wide
curl -fsS -H "Authorization: Bearer $KEY" --data-binary @deck.pptx \
  "http://localhost:8080/convert?name=deck.pptx&to=png&page=1&width=256" -o thumbnail.png

# every page as PNG, in a ZIP: page-0001.png, page-0002.png, …
curl -fsS -H "Authorization: Bearer $KEY" --data-binary @book.xlsx \
  "http://localhost:8080/convert?name=book.xlsx&to=png" -o pages.zip
```

It takes Word (`.docx`, `.odt`), Excel (`.xlsx`, `.xlsm`, `.csv`, `.tsv`) and PowerPoint (`.pptx`). The answer says
how many pages the document has in `ComOfficeKit-Pages`. A document's own pages take `width` too:
`GET /documents/{id}/pages/1?width=256`.

## The service

`server/` answers the requests in `api/openapi.yaml`. It reads its settings from the command line, environment
variables or `appsettings.json`:

| Setting | What it does |
|---|---|
| `AllowedOrigins` | Other origins whose pages may call the service, comma-separated. None by default |
| `AllowCredentials` | `true` lets those pages send cookies |
| `ApiKeys` | Keys your servers call with, comma-separated, each at least 16 characters. With any, every request needs one, but a document's reads with a token signed for it. None by default: anyone who can reach the service may use it |
| `SigningKey` | The secret your server signs links with, at least 32 characters. Needs `ApiKeys` |
| `EmbedAncestors` | The sites that may show `/embed` in a frame, such as `https://app.example.com`, comma-separated. Any by default |
| `Workers` | Worker processes, each drawing one document at a time. One a processor by default |
| `MaxOpenDocuments` | Documents each worker keeps open, 8 by default. Past it, the one used longest ago is closed there, and opened again when it is next asked for |
| `MaxDocuments` | Documents the service holds, 1,000 by default. Past it, the one used longest ago is closed and deleted |
| `DocumentIdleMinutes` | A document nobody has asked for in this long is closed and deleted. 60 by default |
| `TimeLimitSeconds` | The longest one request may keep a worker. 60 by default |
| `MaxPages` | The most pages a document may have, 1,000 by default. One with more is refused |
| `FontDirectories` | On Linux, folders of fonts searched before the system's, comma-separated |
| `MaxDocumentBytes` | The largest document accepted, in bytes. 30,000,000 by default |
| `WorkingDirectory` | Where documents are kept while open. The temporary folder by default |

With no `ApiKeys` the service has no sign-in. Put it behind your own before it faces the internet, and keep
`AllowedOrigins` to your own sites.

### Workers

The engine lays documents out one at a time within a process, so the service runs worker processes, one a processor
unless `Workers` says otherwise, and keeps the web server to itself. Each worker is this same program, licensed as it
is. A document opens in one worker and its pages are drawn there; a conversion goes to the least busy worker. A worker
that gives no answer within the time limit is ended and another started in its place. The documents it had open are
opened again from the service's copy when next asked for, and so are those of a worker that stopped.

Each worker holds the engine and its open documents. Give a container about `Workers` processors, and memory for each
worker's documents: a long document can take tens of megabytes while it is open.

One service process with its workers is one machine's worth. To serve more, run more containers behind a load
balancer that sends each document's requests to the container that opened it (by the id in the path), or keep
`/convert`, which holds nothing, on containers of its own.

### Health

`GET /healthz` answers `ok` while the service runs. `GET /readyz` answers 200 once a worker has the licence active and
can take documents, and 503 before that, or when the licence is refused, with the reason. The image's health check
asks `/readyz`.

## In a Linux container

`scripts/build-image.sh` builds the service's two images from a release of the ComOffice .NET package, and pushes
nothing. It needs the .NET 8 SDK and Docker.

```bash
scripts/build-image.sh 1.19.1               # or with no version, the package already in packages/
docker run --rm -p 8080:8080 -e COMOFFICEKIT_LICENSE_KEY comofficekit-viewer:1.19.1
```

| Image | Fonts |
|---|---|
| `comofficekit-viewer:<version>` | Carlito and Caladea, which the package carries, with the widths of Calibri and Cambria |
| `comofficekit-viewer:<version>-cjk` | Those, and Noto Sans CJK and Noto Serif CJK, for Chinese, Japanese and Korean |

Both are Microsoft's .NET 8 runtime image for web services (Debian 12) with the distribution's libxml2, run as a user
that is not root, on port 8080. A document whose fonts the image lacks is drawn in others, and the service says which:
`fonts` in what `POST /documents` answers. Install a document's own fonts in an image of yours, or mount a folder of
them and name it:

```bash
docker run --rm -p 8080:8080 -e COMOFFICEKIT_LICENSE_KEY -e FontDirectories=/fonts -v /srv/fonts:/fonts:ro \
  comofficekit-viewer:1.19.1-cjk
```

Settings are environment variables: `-e Workers=4 -e ApiKeys=… -e SigningKey=…`. Give the container `--cpus` to
match `Workers`. The licence comes from `COMOFFICEKIT_LICENSE_KEY`, or `COMOFFICEKIT_LICENSE_FILE` naming a file you
mount; keep it in your platform's secrets.

To build by hand, as the `Dockerfile` says:

```bash
scripts/fetch-package.sh
dotnet publish server -c Release -r linux-x64 --self-contained false -o publish
docker build --platform linux/amd64 -t comofficekit-viewer .                       # FONTS=cjk for the other
```

## Sizing

How many pages a second the service converts, measured on 2026-12-26 with the `-cjk` image of ComOffice 1.19.1 on an
Intel i5-1335U, a laptop processor (10 cores, 12 threads), in Docker on Linux. The container had `--cpus` and
`Workers` set to 1, then to 4. Clients on the same machine sent `POST /convert` one after another for 15 seconds a
figure, after one conversion that was not counted. PNG is every page at 96 dpi, in a ZIP.

| Document | Pages | To | 1 processor | 4 processors | 4 processors, each |
|---|---:|---|---:|---:|---:|
| Word, English text in Calibri | 54 | PDF | 45.0 | 153.2 | 38.3 |
| | | PNG | 12.2 | 34.9 | 8.7 |
| Word, Chinese text in PMingLiU (drawn in Noto Serif CJK) | 48 | PDF | 17.7 | 55.7 | 13.9 |
| | | PNG | 11.5 | 43.9 | 11.0 |
| Excel, 3,000 rows by 8 columns | 63 | PDF | 57.7 | 164.5 | 41.1 |
| | | PNG | 5.8 | 16.0 | 4.0 |
| PowerPoint, a deck of text and pictures | 5 | PDF | 45.7 | 148.0 | 37.0 |
| | | PNG | 12.5 | 41.6 | 10.4 |

Pages a second. What they say:
- **To PDF**, a processor converts about 45 to 58 pages a second of Latin text, sheets and slides, and about 18 of
  Chinese text, whose fonts are drawn from large outline files.
- **To PNG**, about 6 to 12 pages a second at 96 dpi: drawing the pixels and compressing them is most of the work. A
  page a browser shows on a high-density screen is drawn at about 192 dpi, and takes longer.
- **Four processors** gave 2.8 to 3.8 times one. A laptop processor slows its cores as more of them work; a server's
  keep their speed better.
- **Memory**: the container held 330 to 480 MB with one worker and 1.1 to 1.7 GB with four. Plan about 400 MB a
  worker, and more for long documents and for Chinese, Japanese and Korean fonts.

These are text documents made for measuring and one small deck; documents with many pictures, large tables or charts
convert more slowly. Measure your own the same way: run the image with `--cpus` and `Workers` set alike, and count
the pages `ComOfficeKit-Pages` reports over a few minutes of conversions.

## Questions and support

Issues are not open on this repository yet. Write to support@comofficekit.com with questions, problems and
suggestions.

## Licence

This repository is under the MIT licence ([LICENSE](LICENSE)). The ComOffice SDK the service uses is not open source:
it is used under its own licence, with a licence key. A licence bound to one application must name the application
`comofficekit-viewer-service`. The Noto CJK fonts in the `-cjk` image are under the SIL Open Font Licence.
