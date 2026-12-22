package main

import (
	"archive/zip"
	"bufio"
	"bytes"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"unicode/utf16"
)

func hostXML(ip, names string, end int, ports string) string {
	return fmt.Sprintf(`<host endtime="%d"><status state="up"/><address addr="%s" addrtype="ipv4"/><address addr="AA:BB:CC:DD:EE:FF" addrtype="mac" vendor="ACME"/><hostnames>%s</hostnames><ports>%s</ports><os><osmatch name="Linux 6.1" accuracy="98"/></os><hostscript><script id="smb-os" output="x"/></hostscript></host>`, end, ip, names, ports)
}

func portXML(id int, proto, state, service, scripts string) string {
	return fmt.Sprintf(`<port protocol="%s" portid="%d"><state state="%s"/>%s%s</port>`, proto, id, state, service, scripts)
}

func reportXML(hosts ...string) string {
	return `<?xml version="1.0"?><!DOCTYPE nmaprun><nmaprun scanner="nmap" args="nmap -sV" start="1" version="7.95"><scaninfo/>` +
		strings.Join(hosts, "") + `<runstats><finished time="9"/></runstats></nmaprun>`
}

// convert writes the reports to disk, runs the tool and reads the workbook
// back as sheet name -> rows of cell text.
func convert(t testing.TB, all bool, reports ...string) (map[string][][]string, error) {
	t.Helper()
	dir := t.TempDir()
	var inputs []string
	for i, r := range reports {
		path := filepath.Join(dir, fmt.Sprintf("%d.xml", i))
		if err := os.WriteFile(path, []byte(r), 0o644); err != nil {
			t.Fatal(err)
		}
		inputs = append(inputs, path)
	}
	out := filepath.Join(dir, "out.xlsx")
	runErr := run(inputs, out, all)
	if _, err := os.Stat(out); err != nil {
		return nil, runErr
	}
	data, err := os.ReadFile(out)
	if err != nil {
		t.Fatal(err)
	}
	return readWorkbook(t, data), runErr
}

func readWorkbook(t testing.TB, data []byte) map[string][][]string {
	t.Helper()
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		t.Fatal(err)
	}
	decode := func(name string, v any) {
		f, err := zr.Open(name)
		if err != nil {
			t.Fatal(err)
		}
		defer f.Close()
		if err := xml.NewDecoder(f).Decode(v); err != nil {
			t.Fatalf("%s: %v", name, err)
		}
	}
	var book struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
		} `xml:"sheets>sheet"`
	}
	decode("xl/workbook.xml", &book)
	decode("xl/styles.xml", new(struct{}))
	decode("[Content_Types].xml", new(struct{}))
	for _, f := range zr.File {
		decode(f.Name, new(struct{}))
	}
	result := map[string][][]string{}
	for i, s := range book.Sheets {
		var ws struct {
			Rows []struct {
				Cells []struct {
					Formula *string `xml:"f"`
					Value   string  `xml:"v"`
					Text    string  `xml:"is>t"`
				} `xml:"c"`
			} `xml:"sheetData>row"`
		}
		decode(fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1), &ws)
		rows := [][]string{}
		for _, r := range ws.Rows {
			var cells []string
			for _, c := range r.Cells {
				if c.Formula != nil {
					t.Fatal("a formula was written")
				}
				cells = append(cells, c.Value+c.Text)
			}
			rows = append(rows, cells)
		}
		result[s.Name] = rows
	}
	return result
}

// wantRows compares the first ten columns, which identify the service.
func wantRows(t *testing.T, got [][]string, want ...string) {
	t.Helper()
	var lines []string
	for _, r := range got[1:] { // skip the header
		lines = append(lines, strings.Join(r[:min(10, len(r))], "|"))
	}
	if !slices.Equal(lines, want) {
		t.Errorf("got:\n%s\nwant:\n%s", strings.Join(lines, "\n"), strings.Join(want, "\n"))
	}
}

const nginx = `<service name="http" product="nginx" version="1.2" extrainfo="Ubuntu" tunnel="ssl"><cpe>cpe:/a:nginx:nginx:1.2</cpe></service>`

func TestConvert(t *testing.T) {
	got, err := convert(t, false, reportXML(
		hostXML("192.0.2.10", `<hostname name="ptr.example.net" type="PTR"/>`, 5, portXML(53, "udp", "open|filtered", `<service name="domain"/>`, "")),
		hostXML("192.0.2.2", `<hostname name="www.example.com" type="user"/>`, 5,
			portXML(443, "tcp", "open", nginx, `<script id="http-title" output="=1+1 &lt;b&gt;&#xa;_x0041_"/>`)+portXML(22, "tcp", "closed", "", "")),
	))
	if err != nil {
		t.Fatal(err)
	}
	wantRows(t, got["Services"],
		"192.0.2.2|www.example.com|443|tcp|open|http|yes|nginx|1.2|Ubuntu",
		"192.0.2.10|ptr.example.net|53|udp|open|filtered|domain||||")
	wantRows(t, got["Scripts"],
		"192.0.2.2|www.example.com|443|tcp|http|http-title|=1+1 <b>\n_x005F_x0041_",
		"192.0.2.2|www.example.com||host||smb-os|x",
		"192.0.2.10|ptr.example.net||host||smb-os|x")
	if h := got["Hosts"][1]; h[3] != "1" || h[4] != "443/tcp" || h[5] != "Linux 6.1" || h[6] != "98%" || h[8] != "ACME" {
		t.Errorf("host row = %q", h)
	}
	if h := got["Hosts"][2]; h[3] != "0" {
		t.Errorf("open|filtered was counted as open: %q", h)
	}
}

// columnOf returns the value under a header in the given data row.
func columnOf(t *testing.T, rows [][]string, n int, header string) string {
	t.Helper()
	i := slices.Index(rows[0], header)
	if i < 0 {
		t.Fatalf("no column %q", header)
	}
	return rows[n][i]
}

func TestParsedColumns(t *testing.T) {
	cert := func(notAfter string) string {
		return `<script id="ssl-cert" output="x"><table key="subject"><elem key="commonName">www.example.com</elem></table>` +
			`<table key="issuer"><elem key="organizationName">Example CA</elem></table>` +
			`<table key="validity"><elem key="notBefore">2020-01-01T00:00:00</elem><elem key="notAfter">` + notAfter + `</elem></table><elem key="sha1">abcd</elem></script>`
	}
	const scanned = 1767225600 // 2026-01-01
	got, err := convert(t, false, reportXML(hostXML("192.0.2.1", `<hostname name="www.example.com" type="user"/><hostname name="ptr.example.net" type="PTR"/>`, scanned,
		portXML(22, "tcp", "open", `<service name="ssh" product="OpenSSH" method="probed" conf="10" ostype="Linux"/>`,
			`<script id="ssh-hostkey" output="x"><table><elem key="type">ssh-rsa</elem><elem key="bits">3072</elem><elem key="fingerprint">aabb</elem></table></script>`)+
			portXML(80, "tcp", "open", `<service name="http" product="nginx" method="probed" conf="10"/>`,
				`<script id="http-title" output="My site&#xa;Requested resource was /x"/><script id="http-headers" output="&#xa;  Date: x&#xa;  Server: nginx/1.2&#xa;"/>`)+
			portXML(443, "tcp", "open", `<service name="http" tunnel="ssl" product="nginx" method="probed" conf="10"/>`, cert("2025-12-31T00:00:00"))+
			portXML(8443, "tcp", "open", `<service name="https-alt" method="table" conf="3" servicefp="SF-Port8443"/>`, cert("2026-01-15T00:00:00+00:00"))+
			portXML(23, "tcp", "open", `<service name="telnet" product="x" method="probed" conf="10"/>`, ""))))
	if err != nil {
		t.Fatal(err)
	}
	services, prints := got["Services"], got["Fingerprints"]
	for _, tt := range []struct {
		sheet  [][]string
		row    int
		column string
		want   string
	}{
		{services, 1, "Category", "SSH"},
		{services, 1, "Attention", ""},
		{prints, 1, "SSH host keys", "ssh-rsa 3072 aabb"},
		{prints, 1, "Detection", "confirmed"},
		{prints, 1, "OS", "Linux"},
		{services, 2, "Attention", "Clear-text logins, Remote access"},
		{services, 3, "URL", "http://www.example.com"},
		{services, 3, "HTTP title", "My site"},
		{services, 3, "HTTP server", "nginx/1.2"},
		{services, 3, "Attention", "Web without TLS"},
		{services, 4, "URL", "https://www.example.com"},
		{services, 4, "Certificate", "www.example.com"},
		{services, 4, "Attention", "Expired certificates"},
		{prints, 4, "Certificate issuer", "Example CA"},
		{prints, 4, "Certificate SHA-1", "abcd"},
		{services, 5, "URL", "https://www.example.com:8443"},
		{services, 5, "TLS", "yes"},
		{services, 5, "Attention", "Certificates near expiry, Service not confirmed"},
		{prints, 5, "Raw fingerprint", "SF-Port8443"},
		{prints, 5, "Confidence", "3"},
	} {
		if got := columnOf(t, tt.sheet, tt.row, tt.column); got != tt.want {
			t.Errorf("row %d, %s = %q, want %q", tt.row, tt.column, got, tt.want)
		}
	}
	if m := got["Matrix"]; strings.Join(m[0], "|") != "IP address|22/tcp|23/tcp|80/tcp|443/tcp|8443/tcp|Other open ports" ||
		strings.Join(m[1], "|") != "192.0.2.1|ssh|telnet|http|http|https-alt|" {
		t.Errorf("matrix = %q", m)
	}
	dashboard := fmt.Sprint(got["Dashboard"])
	for _, want := range []string{"[1  5  4  3  2  1 ]", "Expired certificates   1 1"} {
		if !strings.Contains(dashboard, want) {
			t.Errorf("dashboard has no %q:\n%s", want, dashboard)
		}
	}
}

func TestDashboardCountsEachPortOnce(t *testing.T) {
	vhost := func(name string) string {
		return hostXML("192.0.2.1", `<hostname name="`+name+`" type="user"/>`, 1, portXML(80, "tcp", "open", `<service name="http"/>`, ""))
	}
	got, err := convert(t, false, reportXML(vhost("a.example.com"), vhost("b.example.com")))
	if err != nil {
		t.Fatal(err)
	}
	if d := fmt.Sprint(got["Dashboard"]); !strings.Contains(d, "[1  1  1  1  0  0 ]") {
		t.Error(d)
	}
}

func TestMatrixKeepsUncommonPorts(t *testing.T) {
	var ports string
	for i := range matrixColumns + 2 {
		ports += portXML(1000+i, "tcp", "open", "", "")
	}
	got, err := convert(t, false, reportXML(hostXML("192.0.2.1", "", 1, ports)))
	if err != nil {
		t.Fatal(err)
	}
	if last := columnOf(t, got["Matrix"], 1, "Other open ports"); last != "1030/tcp, 1031/tcp" {
		t.Errorf("other ports = %q", last)
	}
}

func TestAllStates(t *testing.T) {
	report := reportXML(hostXML("192.0.2.1", "", 1, portXML(1, "tcp", "closed", "", "")+portXML(2, "tcp", "filtered", "", "")))
	for all, want := range map[bool]int{false: 1, true: 3} {
		got, err := convert(t, all, report)
		if err != nil || len(got["Services"]) != want {
			t.Errorf("all=%v: %d rows, %v", all, len(got["Services"]), err)
		}
	}
}

func TestMergeReports(t *testing.T) {
	title := func(s string) string { return `<script id="http-title" output="` + s + `"/>` }
	old := reportXML(hostXML("192.0.2.1", "", 1,
		portXML(443, "tcp", "open", nginx, title("old")+`<script id="ssl-cert" output="cert"/>`)+portXML(80, "tcp", "open", "", title("kept"))))
	recent := reportXML(hostXML("192.0.2.1", "", 2,
		portXML(443, "tcp", "open", `<service name="https"/>`, title("new"))+portXML(80, "tcp", "open", `<service name="http"/>`, "")))
	for _, order := range [][]string{{old, recent}, {recent, old}} {
		got, err := convert(t, false, order...)
		if err != nil {
			t.Fatal(err)
		}
		wantRows(t, got["Services"], "192.0.2.1||80|tcp|open|http||||", "192.0.2.1||443|tcp|open|http|yes|nginx|1.2|Ubuntu")
		var titles []string
		for _, r := range got["Scripts"] {
			titles = append(titles, r[len(r)-1])
		}
		slices.Sort(titles)
		if !slices.Equal(titles, []string{"Output", "cert", "kept", "new", "x"}) {
			t.Errorf("scripts = %q", titles)
		}
	}
}

func TestVirtualHostsStayApart(t *testing.T) {
	vhost := func(name string) string {
		return hostXML("192.0.2.1", `<hostname name="`+name+`" type="user"/>`, 1, portXML(80, "tcp", "open", "", ""))
	}
	got, err := convert(t, false, reportXML(vhost("b.example.com"), vhost("a.example.com")))
	if err != nil {
		t.Fatal(err)
	}
	wantRows(t, got["Services"], "192.0.2.1|a.example.com|80|tcp|open|||||", "192.0.2.1|b.example.com|80|tcp|open|||||")
}

func TestDamagedReports(t *testing.T) {
	whole := reportXML(hostXML("192.0.2.1", "", 1, portXML(80, "tcp", "open", "", "")), hostXML("192.0.2.2", "", 1, ""))
	got, err := convert(t, false, whole[:strings.LastIndex(whole, "<host ")+30])
	if !errors.Is(err, errPartial) || len(got["Services"]) != 2 {
		t.Errorf("truncated: %v, %v", got["Services"], err)
	}
	for _, in := range []string{"", "hello", "<html></html>", "PK\x03\x04"} {
		if got, err := convert(t, false, in); !errors.Is(err, errFormat) || got != nil {
			t.Errorf("%q: %v, %v", in, got, err)
		}
	}
}

func TestOutputNeverOverwritesInput(t *testing.T) {
	path := filepath.Join(t.TempDir(), "scan.xml")
	os.WriteFile(path, []byte(reportXML()), 0o644)
	if err := run([]string{path}, path, false); err == nil {
		t.Error("the report was overwritten")
	}
}

func TestLimitText(t *testing.T) {
	for _, s := range []string{strings.Repeat("a", 40000), strings.Repeat("é", 40000), strings.Repeat("😀", 20000), strings.Repeat("a", maxCellUnits), strings.Repeat("é", maxCellUnits)} {
		got := limitText(s)
		units := len(utf16.Encode([]rune(got)))
		fits := len(utf16.Encode([]rune(s))) <= maxCellUnits
		if units > maxCellUnits || fits && got != s || !fits && (!strings.HasSuffix(got, truncated) || units < maxCellUnits-2) {
			t.Errorf("%.4q: %d units", s, units)
		}
	}
}

func TestSplitSheets(t *testing.T) {
	s := sheet{name: "Services", rows: make([]row, 25)}
	var got []string
	for _, p := range s.split(10) {
		got = append(got, fmt.Sprint(p.name, len(p.rows)))
	}
	if !slices.Equal(got, []string{"Services10", "Services (2)10", "Services (3)5"}) {
		t.Error(got)
	}
}

func TestColumnName(t *testing.T) {
	for i, want := range map[int]string{0: "A", 25: "Z", 26: "AA", 701: "ZZ", 702: "AAA"} {
		if got := columnName(i); got != want {
			t.Errorf("columnName(%d) = %s, want %s", i, got, want)
		}
	}
}

// FuzzText checks that any text yields well-formed XML.
func FuzzText(f *testing.F) {
	f.Add("a<b>&\x00\x1b\n\r_x000D_\xff\uFFFE😀")
	f.Fuzz(func(t *testing.T, s string) {
		var buf bytes.Buffer
		bw := bufio.NewWriter(&buf)
		bw.WriteString("<t>")
		writeText(bw, limitText(s))
		bw.WriteString("</t>")
		bw.Flush()
		dec := xml.NewDecoder(&buf)
		for {
			if _, err := dec.Token(); err == io.EOF {
				return
			} else if err != nil {
				t.Fatalf("%q: %v", s, err)
			}
		}
	})
}
