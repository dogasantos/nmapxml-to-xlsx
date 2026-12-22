package main

import (
	"bufio"
	"cmp"
	"encoding/xml"
	"errors"
	"io"
	"net/netip"
	"slices"
	"strings"
)

var (
	errPartial = errors.New("report is truncated or damaged, the workbook only has what could be read")
	errFormat  = errors.New("not an nmap XML report")
)

// Shape of nmap's XML, limited to what the workbook shows.
type (
	xmlHost struct {
		EndTime int64 `xml:"endtime,attr"`
		Status  struct {
			State string `xml:"state,attr"`
		} `xml:"status"`
		Addresses []struct {
			Addr   string `xml:"addr,attr"`
			Type   string `xml:"addrtype,attr"`
			Vendor string `xml:"vendor,attr"`
		} `xml:"address"`
		Hostnames []struct {
			Name string `xml:"name,attr"`
			Type string `xml:"type,attr"`
		} `xml:"hostnames>hostname"`
		Ports []port `xml:"ports>port"`
		OS    []struct {
			Name     string `xml:"name,attr"`
			Accuracy int    `xml:"accuracy,attr"`
		} `xml:"os>osmatch"`
		Scripts []script `xml:"hostscript>script"`
	}

	port struct {
		Protocol string `xml:"protocol,attr"`
		ID       int    `xml:"portid,attr"`
		State    struct {
			State string `xml:"state,attr"`
		} `xml:"state"`
		Service struct {
			Name    string   `xml:"name,attr"`
			Product string   `xml:"product,attr"`
			Version string   `xml:"version,attr"`
			Extra   string   `xml:"extrainfo,attr"`
			Tunnel  string   `xml:"tunnel,attr"`
			CPE     []string `xml:"cpe"`
			Method  string   `xml:"method,attr"` // "probed" or "table"
			Conf    int      `xml:"conf,attr"`
			OS      string   `xml:"ostype,attr"`
			Device  string   `xml:"devicetype,attr"`
			Raw     string   `xml:"servicefp,attr"`
		} `xml:"service"`
		Scripts []script `xml:"script"`
	}

	script struct {
		ID     string `xml:"id,attr"`
		Output string `xml:"output,attr"`
		table
	}

	// table is the structured result some scripts add to their output.
	table struct {
		Key   string `xml:"key,attr"`
		Elems []struct {
			Key   string `xml:"key,attr"`
			Value string `xml:",chardata"`
		} `xml:"elem"`
		Tables []table `xml:"table"`
	}
)

// host is a scanned target, merged from every report that mentions it.
type host struct {
	addr        netip.Addr
	names       []string
	targets     []string // names given to nmap, a subset of names
	status      string
	mac, vendor string
	os          string
	osAccuracy  int
	lastSeen    int64
	ports       []port
	scripts     []script
}

type hostKey struct {
	addr   netip.Addr
	target string // name given to nmap: each virtual host is kept apart
}

type portKey struct {
	protocol string
	id       int
}

type report struct {
	file, version, args string
	start, end          int64
}

type scan struct {
	all     bool
	reports []report
	hosts   map[hostKey]*host
	ports   map[*host]map[portKey]int
}

func newScan(all bool) *scan {
	return &scan{all: all, hosts: map[hostKey]*host{}, ports: map[*host]map[portKey]int{}}
}

// read adds one report. Hosts are decoded one at a time, so the size of the
// file does not matter.
func (s *scan) read(r io.Reader, name string) error {
	dec := xml.NewDecoder(bufio.NewReaderSize(r, 256<<10))
	dec.CharsetReader = func(_ string, in io.Reader) (io.Reader, error) { return in, nil }
	rep := report{file: name}
	root := false
	fail := func(err error) error {
		if !root {
			return errFormat
		}
		s.reports = append(s.reports, rep)
		var syntax *xml.SyntaxError
		if err == io.EOF || errors.Is(err, io.ErrUnexpectedEOF) || errors.As(err, &syntax) {
			return errPartial
		}
		return err
	}
	for {
		tok, err := dec.Token()
		if err != nil {
			return fail(err)
		}
		if end, ok := tok.(xml.EndElement); ok && end.Name.Local == "nmaprun" {
			s.reports = append(s.reports, rep)
			return nil
		}
		start, ok := tok.(xml.StartElement)
		if !ok {
			continue
		}
		switch start.Name.Local {
		case "nmaprun":
			root = true
			rep.version, rep.args = attr(start, "version"), attr(start, "args")
			rep.start = parseTime(attr(start, "start"))
			rep.end = rep.start
		case "finished":
			rep.end = parseTime(attr(start, "time"))
		case "host":
			var h xmlHost
			if err := dec.DecodeElement(&h, &start); err != nil {
				return fail(err)
			}
			s.add(h)
		default:
			if !root {
				return errFormat
			}
		}
	}
}

func attr(e xml.StartElement, name string) string {
	for _, a := range e.Attr {
		if a.Name.Local == name {
			return a.Value
		}
	}
	return ""
}

// add merges a host. When a port repeats, the most detailed service wins, then
// the most recent one. Scripts are merged by name.
func (s *scan) add(x xmlHost) {
	var key hostKey
	var mac, vendor string
	for _, a := range x.Addresses {
		if a.Type == "mac" {
			mac, vendor = a.Addr, a.Vendor
		} else if addr, err := netip.ParseAddr(a.Addr); err == nil {
			key.addr = addr
		}
	}
	if !key.addr.IsValid() {
		return
	}
	for _, n := range x.Hostnames {
		if n.Type == "user" {
			key.target = strings.ToLower(n.Name)
			break
		}
	}
	h := s.hosts[key]
	if h == nil {
		h = &host{addr: key.addr}
		s.hosts[key] = h
		s.ports[h] = map[portKey]int{}
	}
	newer := x.EndTime >= h.lastSeen
	h.lastSeen = max(h.lastSeen, x.EndTime)
	if h.status == "" || newer && x.Status.State != "" {
		h.status = x.Status.State
	}
	if mac != "" {
		h.mac, h.vendor = mac, vendor
	}
	for _, n := range x.Hostnames {
		if !slices.Contains(h.names, n.Name) {
			h.names = append(h.names, n.Name)
			if n.Type == "user" {
				h.targets = append(h.targets, n.Name)
			}
		}
	}
	if len(x.OS) > 0 && (newer || h.os == "") {
		h.os, h.osAccuracy = x.OS[0].Name, x.OS[0].Accuracy
	}
	if len(x.Scripts) > 0 && (newer || len(h.scripts) == 0) {
		h.scripts = x.Scripts
	}
	for _, p := range x.Ports {
		if !s.all && !isOpen(p) {
			continue
		}
		k := portKey{p.Protocol, p.ID}
		i, known := s.ports[h][k]
		if !known {
			s.ports[h][k] = len(h.ports)
			h.ports = append(h.ports, p)
			continue
		}
		h.ports[i] = mergePort(h.ports[i], p, newer)
	}
}

// isOpen includes "open|filtered", the usual state of silent UDP ports.
func isOpen(p port) bool { return strings.HasPrefix(p.State.State, "open") }

func mergePort(old, p port, newer bool) port {
	if newer {
		old.State = p.State
	}
	raw := old.Service.Raw
	if detail(p) > detail(old) || newer && detail(p) == detail(old) {
		old.Service = p.Service
	}
	if old.Service.Raw == "" && old.Service.Product == "" {
		old.Service.Raw = cmp.Or(p.Service.Raw, raw)
	}
	for _, sc := range p.Scripts {
		i := slices.IndexFunc(old.Scripts, func(o script) bool { return o.ID == sc.ID })
		if i < 0 {
			old.Scripts = append(old.Scripts, sc)
		} else if newer {
			old.Scripts[i] = sc
		}
	}
	return old
}

// detail ranks how much a report says about a service.
func detail(p port) int {
	switch {
	case p.Service.Product != "":
		return 2
	case p.Service.Name != "":
		return 1
	}
	return 0
}

// sorted returns the hosts by address, each with its ports in order.
func (s *scan) sorted() []*host {
	hosts := make([]*host, 0, len(s.hosts))
	for _, h := range s.hosts {
		slices.SortFunc(h.ports, func(a, b port) int {
			if a.ID != b.ID {
				return a.ID - b.ID
			}
			return strings.Compare(a.Protocol, b.Protocol)
		})
		hosts = append(hosts, h)
	}
	slices.SortFunc(hosts, func(a, b *host) int {
		if c := a.addr.Compare(b.addr); c != 0 {
			return c
		}
		return slices.Compare(a.names, b.names)
	})
	return hosts
}
