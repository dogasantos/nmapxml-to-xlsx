package main

import (
	"cmp"
	"maps"
	"net/netip"
	"slices"
	"strconv"
	"strings"
	"time"
)

type totals struct{ hosts, ports, scripts int }

const (
	topRows       = 10 // bars per chart
	matrixColumns = 30
)

func itoa(n int) string { return strconv.Itoa(n) }

// tally counts distinct ports, so a server scanned under several names is
// counted once.
type tally struct {
	seen  map[string]struct{}
	count map[string]int
}

func newTally() *tally { return &tally{map[string]struct{}{}, map[string]int{}} }

func (t *tally) add(label, id string) {
	if label == "" {
		return
	}
	key := label + "\x00" + id
	if _, dup := t.seen[key]; !dup {
		t.seen[key] = struct{}{}
		t.count[label]++
	}
}

type count struct {
	name string
	n    int
}

// top returns the largest counts, ties in alphabetical order.
func (t *tally) top(limit int) []count {
	list := make([]count, 0, len(t.count))
	for _, name := range slices.Sorted(maps.Keys(t.count)) {
		list = append(list, count{name, t.count[name]})
	}
	slices.SortStableFunc(list, func(a, b count) int { return cmp.Compare(b.n, a.n) })
	return list[:min(limit, len(list))]
}

// facts is everything the dashboard shows.
type facts struct {
	hosts, ports, web, tls                              map[string]struct{}
	portCount, categories, products, busiest, os, names *tally
	flaggedPorts, flaggedHosts                          *tally
}

func buildSheets(s *scan) ([]sheet, totals) {
	hosts := s.sorted()
	services := sheet{name: "Services", tab: "FF2563EB", filter: true, frozen: 3, columns: []column{
		{"IP address", 17}, {"Hostname", 28}, {"Port", 8}, {"Protocol", 10}, {"State", 14}, {"Service", 16}, {"TLS", 7},
		{"Product", 28}, {"Version", 18}, {"Extra info", 28}, {"Category", 17}, {"Attention", 30}, {"URL", 36}, {"HTTP title", 36}, {"HTTP server", 24},
		{"Certificate", 28}, {"Certificate expires", 20}}}
	prints := sheet{name: "Fingerprints", tab: "FF7C3AED", filter: true, frozen: 3, columns: []column{
		{"IP address", 17}, {"Hostname", 28}, {"Port", 8}, {"Protocol", 10}, {"Service", 16}, {"Detection", 18}, {"Confidence", 12},
		{"Product", 28}, {"Version", 18}, {"OS", 14}, {"Device type", 16}, {"CPE", 40}, {"SSH host keys", 64},
		{"Certificate issuer", 28}, {"Certificate SHA-1", 44}, {"Raw fingerprint", 60}}}
	scripts := sheet{name: "Scripts", tab: "FF0891B2", filter: true, frozen: 3, columns: []column{
		{"IP address", 17}, {"Hostname", 28}, {"Port", 8}, {"Protocol", 10}, {"Service", 16}, {"Script", 26}, {"Output", 100}}}
	inventory := sheet{name: "Hosts", tab: "FF059669", filter: true, frozen: 1, columns: []column{
		{"IP address", 17}, {"Hostnames", 40}, {"Status", 9}, {"Open ports", 12}, {"Ports", 40}, {"OS guess", 40},
		{"OS accuracy", 13}, {"MAC address", 19}, {"Vendor", 24}, {"Last seen", 20}}}

	f := facts{
		hosts: map[string]struct{}{}, ports: map[string]struct{}{}, web: map[string]struct{}{}, tls: map[string]struct{}{},
		portCount: newTally(), categories: newTally(), products: newTally(), busiest: newTally(), os: newTally(), names: newTally(),
		flaggedPorts: newTally(), flaggedHosts: newTally(),
	}
	for i, h := range hosts {
		ip, name := h.addr.String(), ""
		if len(h.names) > 0 {
			name = h.names[0]
		}
		band, date := styleBandA, styleDateA
		if i%2 == 1 {
			band, date = styleBandB, styleDateB
		}
		f.hosts[ip] = struct{}{}
		f.os.add(h.os, ip)
		var open []string
		for _, p := range h.ports {
			tls := ""
			if isTLS(p) {
				tls = "yes"
			}
			cert, certSubject, certIssuer, certHash := certOf(p), "", "", ""
			expires := cell{nil, date}
			if cert != nil {
				certSubject, certIssuer, certHash = cert.subject, cert.issuer, cert.sha1
				if cert.notAfter != 0 {
					expires.value = timestamp(cert.notAfter)
				}
				if cert.expired(h.lastSeen) {
					expires.style = styleExpired
				}
			}
			services.add(band, ip, name, p.ID, p.Protocol, p.State.State, p.Service.Name, tls, p.Service.Product, p.Service.Version,
				p.Service.Extra, category(p), nil, serviceURL(h, p), httpTitle(p), httpServer(p), certSubject)
			line := services.last()
			line.cells = append(line.cells, expires)
			const categoryColumn, attentionColumn = 10, 11
			line.cells[categoryColumn].style = categoryStyle(category(p), i%2 == 1)
			warnings := attention(p, cert, h.lastSeen)
			if len(warnings) > 0 {
				line.cells[attentionColumn] = cell{strings.Join(warnings, ", "), styleFlag}
			}

			var confidence any
			if p.Service.Conf > 0 {
				confidence = p.Service.Conf
			}
			prints.add(band, ip, name, p.ID, p.Protocol, p.Service.Name, detection(p), confidence, p.Service.Product, p.Service.Version,
				p.Service.OS, p.Service.Device, strings.Join(p.Service.CPE, "\n"), sshKeys(p), certIssuer, certHash, p.Service.Raw)
			for _, sc := range p.Scripts {
				scripts.add(band, ip, name, p.ID, p.Protocol, p.Service.Name, sc.ID, cleanOutput(sc.Output))
			}
			if p.State.State != "open" {
				continue
			}
			label := itoa(p.ID) + "/" + p.Protocol
			id := ip + " " + label
			open = append(open, label)
			f.ports[id] = struct{}{}
			if isWeb(p) {
				f.web[id] = struct{}{}
			}
			if isTLS(p) {
				f.tls[id] = struct{}{}
			}
			f.portCount.add(label, id)
			f.categories.add(category(p), id)
			f.names.add(cmp.Or(p.Service.Name, "unknown"), id)
			f.products.add(p.Service.Product, id)
			f.busiest.add(ip, id)
			for _, warning := range warnings {
				f.flaggedPorts.add(warning, id)
				f.flaggedHosts.add(warning, ip)
			}
		}
		for _, sc := range h.scripts {
			scripts.add(band, ip, name, nil, "host", nil, sc.ID, cleanOutput(sc.Output))
		}
		accuracy := ""
		if h.osAccuracy > 0 {
			accuracy = itoa(h.osAccuracy) + "%"
		}
		inventory.add(band, ip, strings.Join(h.names, "\n"), h.status, len(open), strings.Join(open, ", "), h.os, accuracy, h.mac, h.vendor)
		inventory.last().cells = append(inventory.last().cells, cell{timestamp(h.lastSeen), date})
	}

	dashboard, data := buildDashboard(&f, s.reports)
	sheets := []sheet{dashboard, services, buildMatrix(hosts, f.portCount), prints, scripts, inventory, data, buildReports(s.reports)}
	return sheets, totals{hosts: len(f.hosts), ports: len(services.rows), scripts: len(scripts.rows)}
}

// attention lists the indicators that apply to an open port.
func attention(p port, c *certificate, seen int64) []string {
	if p.State.State != "open" {
		return nil
	}
	var names []string
	for _, ind := range indicators {
		if ind.match(p, c, seen) {
			names = append(names, ind.name)
		}
	}
	return names
}

func detection(p port) string {
	switch p.Service.Method {
	case "probed":
		return "confirmed"
	case "table":
		return "guessed from port"
	}
	return ""
}

// buildMatrix crosses hosts with the most common ports. The remaining ports
// of each host go to the last column.
func buildMatrix(hosts []*host, ports *tally) sheet {
	var common []string
	for _, c := range ports.top(matrixColumns) {
		common = append(common, c.name)
	}
	slices.SortFunc(common, func(a, b string) int {
		numberA, protoA, _ := strings.Cut(a, "/")
		numberB, protoB, _ := strings.Cut(b, "/")
		x, _ := strconv.Atoi(numberA)
		y, _ := strconv.Atoi(numberB)
		return cmp.Or(cmp.Compare(x, y), cmp.Compare(protoA, protoB))
	})
	m := sheet{name: "Matrix", tab: "FFD97706", filter: true, frozen: 1, columns: []column{{"IP address", 17}}}
	position := map[string]int{}
	for i, label := range common {
		position[label] = i + 1
		m.columns = append(m.columns, column{label, 13})
	}
	rest := len(m.columns)
	m.columns = append(m.columns, column{"Other open ports", 50})

	byAddr := map[netip.Addr]int{}
	for _, h := range hosts {
		for _, p := range h.ports {
			if p.State.State != "open" {
				continue
			}
			i, ok := byAddr[h.addr]
			if !ok {
				i = len(m.rows)
				byAddr[h.addr] = i
				cells := make([]cell, len(m.columns))
				for c := range cells {
					cells[c].style = styleBandA
				}
				cells[0].value = h.addr.String()
				m.rows = append(m.rows, row{cells: cells})
			}
			label := itoa(p.ID) + "/" + p.Protocol
			if c, ok := position[label]; ok {
				style := styleHit
				if isTLS(p) {
					style = styleHitTLS
				}
				m.rows[i].cells[c] = cell{cmp.Or(p.Service.Name, "open"), style}
				continue
			}
			others, _ := m.rows[i].cells[rest].value.(string)
			if !slices.Contains(strings.Split(others, ", "), label) {
				if others != "" {
					others += ", "
				}
				m.rows[i].cells[rest].value = others + label
			}
		}
	}
	return m
}

func buildReports(reports []report) sheet {
	s := sheet{name: "Reports", tab: "FF64748B", filter: true, columns: []column{
		{"File", 34}, {"nmap version", 14}, {"Started", 20}, {"Finished", 20}, {"Command", 120}}}
	for _, r := range reports {
		s.rows = append(s.rows, row{cells: []cell{{r.file, styleBandA}, {r.version, styleBandA},
			{timestamp(r.start), styleDateA}, {timestamp(r.end), styleDateA}, {r.args, styleBandA}}})
	}
	return s
}

// buildDashboard returns the dashboard and the sheet with its chart data.
func buildDashboard(f *facts, reports []report) (sheet, sheet) {
	d := sheet{name: "Dashboard", tab: "FF0F2A4A", columns: []column{{"", 2}}}
	const cols = 12
	for range cols {
		d.columns = append(d.columns, column{"", 13})
	}
	// put writes one row of merged blocks, each spanning some columns.
	type block struct {
		cell
		span int
	}
	put := func(height float64, blocks ...block) {
		r := row{height: height, cells: []cell{{}}}
		for _, b := range blocks {
			first := len(r.cells)
			r.cells = append(r.cells, b.cell)
			for range b.span - 1 {
				r.cells = append(r.cells, cell{nil, b.style})
			}
			if b.span > 1 {
				n := itoa(len(d.rows) + 1)
				d.merges = append(d.merges, columnName(first)+n+":"+columnName(first+b.span-1)+n)
			}
		}
		d.rows = append(d.rows, r)
	}

	put(8)
	put(42, block{cell{"Network scan dashboard", styleTitle}, cols})
	put(24, block{cell{period(reports), styleSubtitle}, cols})
	var links []block
	for _, name := range []string{"Services", "Matrix", "Fingerprints", "Scripts", "Hosts", "Reports"} {
		d.links = append(d.links, link{columnName(1+2*len(links)) + itoa(len(d.rows)+1), name})
		links = append(links, block{cell{name, styleLink}, 2})
	}
	put(22, links...)
	put(12)
	expired := f.flaggedPorts.count["Expired certificates"]
	cards := []struct {
		label string
		n     int
	}{{"Hosts", len(f.hosts)}, {"Open ports", len(f.ports)}, {"Distinct services", len(f.names.count)},
		{"Web services", len(f.web)}, {"TLS services", len(f.tls)}, {"Expired certificates", expired}}
	var values, labels []block
	for i, c := range cards {
		value := styleCard + style(2*i)
		label := value + 1
		values = append(values, block{cell{c.n, value}, 2})
		labels = append(labels, block{cell{c.label, label}, 2})
	}
	put(44, values...)
	put(22, labels...)
	put(14)

	put(22, block{cell{"Points of attention", styleHeader}, 3}, block{cell{"Ports", styleHeader}, 1},
		block{cell{"Hosts", styleHeader}, 1}, block{cell{"What it means", styleHeader}, 7})
	for _, ind := range indicators {
		n := f.flaggedPorts.count[ind.name]
		number := styleBandA
		if n > 0 {
			number = styleFlag
		}
		put(19, block{cell{ind.name, styleStrong}, 3}, block{cell{n, number}, 1},
			block{cell{f.flaggedHosts.count[ind.name], number}, 1}, block{cell{ind.meaning, styleBandA}, 7})
	}
	put(12)

	data := sheet{name: "Data", tab: "FF64748B"}
	const chartRows, chartCols = 16, cols / 2
	top := len(d.rows)
	for _, c := range []struct {
		title string
		kind  chartKind
		list  []count
	}{
		{"Most common open ports", chartBar, f.portCount.top(topRows)},
		{"Open ports by category", chartDoughnut, f.categories.top(len(categoryNames))},
		{"Most common products", chartBar, f.products.top(topRows)},
		{"Hosts with most open ports", chartBar, f.busiest.top(topRows)},
		{"Most common services", chartBar, f.names.top(topRows)},
		{"Operating systems", chartBar, f.os.top(topRows)},
	} {
		if len(c.list) == 0 {
			continue
		}
		n := len(d.charts)
		d.charts = append(d.charts, chart{
			title: c.title, kind: c.kind, color: palette[n%len(palette)], data: c.list, sheet: data.name, column: len(data.columns),
			fromCol: 1 + n%2*chartCols, toCol: 1 + (n%2+1)*chartCols,
			fromRow: top + n/2*(chartRows+1), toRow: top + n/2*(chartRows+1) + chartRows,
		})
		data.addTable(c.title, c.list)
	}
	return d, data
}

// addTable appends a name and count table to the right of the existing ones.
func (s *sheet) addTable(title string, list []count) {
	at := len(s.columns)
	s.columns = append(s.columns, column{"", 44}, column{"", 10}, column{"", 3})
	put := func(i int, a, b cell) {
		for len(s.rows) <= i {
			s.rows = append(s.rows, row{})
		}
		for len(s.rows[i].cells) < at {
			s.rows[i].cells = append(s.rows[i].cells, cell{})
		}
		s.rows[i].cells = append(s.rows[i].cells, a, b)
	}
	put(0, cell{title, styleHeader}, cell{"Count", styleHeader})
	for i, c := range list {
		put(i+1, cell{c.name, styleBandA}, cell{c.n, styleBandA})
	}
}

// period describes when the scans ran.
func period(reports []report) string {
	var start, end int64
	for _, r := range reports {
		if r.start != 0 && (start == 0 || r.start < start) {
			start = r.start
		}
		end = max(end, r.end)
	}
	text := itoa(len(reports)) + " nmap report"
	if len(reports) != 1 {
		text += "s"
	}
	if start == 0 {
		return text
	}
	const layout = "2006-01-02 15:04"
	return text + ", scanned from " + time.Unix(start, 0).Format(layout) + " to " + time.Unix(end, 0).Format(layout)
}

func cleanOutput(s string) string { return strings.Trim(s, "\r\n") }

func parseTime(s string) int64 {
	n, _ := strconv.ParseInt(s, 10, 64) // absent in some reports, 0 means unknown
	return n
}

// date is an Excel serial date in local time.
type date float64

func timestamp(unix int64) any {
	if unix == 0 {
		return nil
	}
	_, offset := time.Unix(unix, 0).Zone()
	const epoch = 25569 // 1970-01-01 counted from 1899-12-30
	return date(float64(unix+int64(offset))/86400 + epoch)
}
