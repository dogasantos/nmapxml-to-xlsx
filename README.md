<p align="center">
  <img src="assets/banner.svg" alt="nmapxml-to-xlsx: nmap reports as a spreadsheet you can filter, sort and share" width="100%">
</p>

<p align="center">
  <a href="https://github.com/dogasantos/nmapxml-to-xlsx/tags"><img src="https://img.shields.io/github/v/tag/dogasantos/nmapxml-to-xlsx?label=version&color=34d399" alt="Version"></a>
  <a href="go.mod"><img src="https://img.shields.io/github/go-mod/go-version/dogasantos/nmapxml-to-xlsx?color=00ADD8&logo=go&logoColor=white" alt="Go version"></a>
  <img src="https://img.shields.io/badge/dependencies-0-34d399" alt="Zero dependencies">
</p>

<p align="center">
  <a href="#install">Install</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="#the-workbook">Workbook</a> ·
  <a href="#options">Options</a> ·
  <a href="#merging-reports">Merging</a> ·
  <a href="#security">Security</a>
</p>

---

**nmapxml-to-xlsx** turns nmap XML reports into an Excel workbook, ready to filter, sort and hand over. It keeps what matters in a scan: hosts, open ports, service versions, OS guesses and the full output of every NSE script.

It writes the `.xlsx` file by itself, so neither Excel nor any library is needed.

<p align="center">
  <img src="assets/dashboard.png" alt="Dashboard with totals, points of attention and charts, built from sample data" width="720">
</p>

## Highlights

| | |
|---|---|
| 📊 **Dashboard** | Key figures, points of attention and native Excel charts, ready to print on one page |
| 🗂️ **Everything parsed** | HTTP titles, servers, URLs, certificates, SSH keys and CPEs in their own columns |
| 🧮 **Host and port matrix** | See at a glance which host exposes what |
| 🧬 **Merges many scans** | Several reports become one workbook, without repeated ports |
| 🔎 **Complete data** | TCP, UDP, IPv6, TLS, CPE, OS detection, MAC vendor, port and host scripts |
| 🛡️ **Safe to open** | Data sent by a scanned host is always stored as text and never runs as a formula |
| ⚡ **Fast** | Converts a report with 20,000 hosts and 160,000 script results in about 2 seconds |
| 🧯 **Tolerant** | Recovers what it can from interrupted scans |

## Install

You need [Go](https://go.dev/dl/) 1.24 or newer.

```sh
go install github.com/dogasantos/nmapxml-to-xlsx@latest
```

Check it:

```sh
nmapxml-to-xlsx -version
```

<details>
<summary><b><code>nmapxml-to-xlsx: command not found</code></b></summary>

<br>

Go installs binaries in `$(go env GOPATH)/bin`. Add that directory to your `PATH`:

```sh
export PATH="$PATH:$(go env GOPATH)/bin"
```

Put the line in `~/.zshrc` or `~/.bashrc` to make it permanent.

</details>

<details>
<summary><b>Build from source</b></summary>

<br>

```sh
git clone https://github.com/dogasantos/nmapxml-to-xlsx.git
cd nmapxml-to-xlsx
go build -trimpath -ldflags="-s -w" -o nmapxml-to-xlsx .
sudo install -m 755 nmapxml-to-xlsx /usr/local/bin/nmapxml-to-xlsx
```

</details>

<details>
<summary><b>Coming from the Python version</b></summary>

<br>

The command was `nmap-to-xlsx.py` and is now `nmapxml-to-xlsx`. `-x` and `-o` work as before. Closed and filtered ports are now left out, use `-all` to include them.

</details>

## Quick start

```sh
nmap -sV -sC -oX scan.xml example.com
nmapxml-to-xlsx scan.xml
```

This creates `scan.xlsx`.

**Several reports in one workbook**

```sh
nmapxml-to-xlsx -o network.xlsx monday.xml tuesday.xml dmz-*.xml
```

**From masscan to Excel**, with [masstomap](https://github.com/dogasantos/masstomap):

```sh
masstomap -m ports.txt -o scan
nmapxml-to-xlsx scan.nmap.xml
```

## The workbook

| Sheet | One row per | Content |
|---|---|---|
| **Dashboard** | | Totals, points of attention, charts and links to the other sheets |
| **Services** | port | Service, product, version, TLS, category, attention, URL, HTTP title and server, certificate and expiry date |
| **Matrix** | host | One column for each of the 30 most common ports, with TLS services in green |
| **Fingerprints** | port | Detection method and confidence, OS, device type, CPE, SSH host keys, certificate issuer and SHA-1, raw fingerprint |
| **Scripts** | script result | Full output of each NSE script |
| **Hosts** | host | Hostnames, open ports, OS guess and accuracy, MAC, vendor, last seen |
| **Data** | | Numbers behind the charts |
| **Reports** | report | nmap version, dates and command |

### Points of attention

The dashboard counts them, and the **Attention** column in Services shows which ports they are. Filter that column to get the list.

| Indicator | Condition |
|---|---|
| Clear-text logins | FTP, Telnet, rlogin, POP3 or IMAP without TLS |
| Remote access | RDP, VNC, WinRM, X11, Telnet and similar |
| Databases | Databases and caches reachable from the scanner |
| File sharing | SMB, NFS, FTP, rsync and similar |
| Web without TLS | HTTP served in clear text |
| Expired certificates | Expired when the host was scanned |
| Certificates near expiry | Expire within 30 days after the scan |
| Service not confirmed | nmap guessed the service from the port number or could not identify it |

They describe what the scan saw. Whether an exposure is a problem depends on your environment.

> [!TIP]
> Scan with `-sV -sC` to fill most columns, and add `-O` for operating systems. Certificates come from the `ssl-cert` script and SSH keys from `ssh-hostkey`.

### Good to know

- Rows are sorted by IP and port, and shaded by host.
- Script results that belong to the whole host have `host` in the protocol column.
- UDP ports in the `open|filtered` state are listed in Services and left out of the counts, charts and matrix.
- The dashboard counts each port once, even when a server was scanned under several names.
- Excel cells hold at most 32,767 characters. Longer outputs end with `[truncated]`.
- Excel sheets hold at most 1,048,576 rows. Larger scans continue in `Services (2)`, `Scripts (2)` and so on.

## Options

| Flag | Description | Default |
|---|---|---|
| `-x`, `-xml` | nmap XML report, repeatable, `-` for stdin. Reports can also be given without the flag | required |
| `-o`, `-xlsx` | output file | first report with the `.xlsx` extension |
| `-all` | include closed and filtered ports | off |
| `-version` | print the version | |

| Exit code | Meaning |
|:---:|---|
| `0` | Success |
| `1` | Error. With a truncated report, the workbook is still written with what could be read |
| `2` | Invalid usage |

An existing output file is replaced.

## Merging reports

When the same port of a host appears in more than one report:

- The most detailed service information wins, then the most recent.
- Script results are combined. The most recent output of each script is kept.
- The state comes from the most recent scan.

A host scanned under different names, such as two virtual hosts on one IP, keeps separate rows for each name.

## Security

Page titles, banners and headers come from the hosts you scan, so a hostile one can send text like `=HYPERLINK(...)`. Some converters store that as a live formula. nmapxml-to-xlsx stores all report data as text.

If you export a sheet to CSV, that protection is lost: Excel evaluates formulas when it opens CSV files.

## Development

```sh
go test -race ./...
go test -run xxx -fuzz FuzzText -fuzztime 30s
```
