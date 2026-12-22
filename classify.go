package main

import (
	"slices"
	"strings"
	"time"
)

// Service categories, in the order they are tested.
var categories = []struct {
	name     string
	services []string
	products []string // lower-case fragments of the product name
}{
	{"Database", []string{"mysql", "mysqlx", "minisql", "postgresql", "ms-sql-s", "ms-sql-m", "oracle", "oracle-tns", "mongodb", "mongod", "redis", "memcached", "memcache", "cassandra", "cassandra-native", "couchdb", "couchbase-tap", "elasticsearch", "firebird", "informix", "sybase-adaptive", "sybaseanywhere"},
		[]string{"elasticsearch", "mongodb", "couchdb", "influxdb", "clickhouse"}},
	{"Remote access", []string{"ms-wbt-server", "ms-wbt-server-proxy", "vnc", "vnc-http", "wsman", "wsmans", "x11", "telnet", "login", "shell", "exec", "radmin", "teamviewer", "pcanywheredata", "adb"}, nil},
	{"SSH", []string{"ssh"}, nil},
	{"File sharing", []string{"microsoft-ds", "netbios-ssn", "netbios-ns", "nfs", "nfs_acl", "mountd", "rsync", "afp", "ftp", "ftp-data", "ftp-proxy", "ftps", "tftp"}, nil},
	{"Mail", []string{"smtp", "smtps", "smtp-proxy", "submission", "pop3", "pop3s", "pop3-proxy", "imap", "imaps", "imap-proxy"}, nil},
	{"DNS", []string{"domain", "mdns"}, nil},
	{"Directory", []string{"ldap", "ldaps", "ldapssl", "kerberos-sec", "globalcatldap", "globalcatldapssl"}, nil},
}

// HTTP-based services whose nmap name does not contain "http".
var webNames = []string{"ipp", "soap", "upnp", "wbem", "webcache", "webdav", "websocket"}

func serviceName(p port) string { return strings.ToLower(p.Service.Name) }

func isWeb(p port) bool {
	name := serviceName(p)
	if p.Protocol != "tcp" || name == "http-rpc-epmap" || name == "ncacn_http" {
		return false
	}
	return strings.Contains(name, "http") || slices.Contains(webNames, name)
}

func isTLS(p port) bool {
	return p.Service.Tunnel == "ssl" || strings.Contains(serviceName(p), "https") || findScript(p, "ssl-cert") != nil && isWeb(p)
}

func category(p port) string {
	name, product := serviceName(p), strings.ToLower(p.Service.Product)
	for _, c := range categories {
		if slices.Contains(c.services, name) || slices.ContainsFunc(c.products, func(s string) bool { return strings.Contains(product, s) }) {
			return c.name
		}
	}
	switch {
	case isWeb(p):
		return "Web"
	case name == "" || name == "unknown" || name == "tcpwrapped":
		return "Unidentified"
	}
	return "Other"
}

// Services that send logins in clear text when they run without TLS.
var clearText = []string{"ftp", "ftp-proxy", "telnet", "login", "shell", "exec", "pop3", "pop3-proxy", "imap", "imap-proxy"}

const certWarning = 30 * 24 * time.Hour

// indicators are the conditions the dashboard counts. They describe what the
// scan saw: whether an exposure is a problem depends on the environment.
var indicators = []struct {
	name, meaning string
	match         func(p port, c *certificate, seen int64) bool
}{
	{"Clear-text logins", "FTP, Telnet, rlogin, POP3 or IMAP without TLS from the first byte. Some may still offer STARTTLS",
		func(p port, _ *certificate, _ int64) bool {
			return !isTLS(p) && slices.Contains(clearText, serviceName(p))
		}},
	{"Remote access", "RDP, VNC, WinRM, X11, Telnet and similar",
		func(p port, _ *certificate, _ int64) bool { return category(p) == "Remote access" }},
	{"Databases", "Database or cache reachable from the scanner",
		func(p port, _ *certificate, _ int64) bool { return category(p) == "Database" }},
	{"File sharing", "SMB, NFS, FTP, rsync and similar",
		func(p port, _ *certificate, _ int64) bool { return category(p) == "File sharing" }},
	{"Web without TLS", "HTTP served in clear text",
		func(p port, _ *certificate, _ int64) bool { return isWeb(p) && !isTLS(p) }},
	{"Expired certificates", "Expired when the host was scanned",
		func(_ port, c *certificate, seen int64) bool { return c.expired(seen) }},
	{"Certificates near expiry", "Expire within 30 days after the scan",
		func(_ port, c *certificate, seen int64) bool {
			return !c.expired(seen) && c.expired(seen+int64(certWarning/time.Second))
		}},
	{"Service not confirmed", "nmap guessed the service from the port number or could not identify it",
		func(p port, _ *certificate, _ int64) bool { return p.Service.Method != "probed" }},
}

// serviceURL returns the address of a web service, or "" for anything else.
func serviceURL(h *host, p port) string {
	if !isWeb(p) || !isOpen(p) {
		return ""
	}
	scheme, standard := "http", 80
	if isTLS(p) {
		scheme, standard = "https", 443
	}
	name := h.addr.String()
	if h.addr.Is6() {
		name = "[" + h.addr.WithZone("").String() + "]"
	}
	if len(h.targets) > 0 {
		name = h.targets[0]
	}
	if p.ID == standard {
		return scheme + "://" + name
	}
	return scheme + "://" + name + ":" + itoa(p.ID)
}

// ---- Data taken from script results ----

func findScript(p port, id string) *script {
	for i := range p.Scripts {
		if p.Scripts[i].ID == id {
			return &p.Scripts[i]
		}
	}
	return nil
}

func (t *table) elem(key string) string {
	if t == nil {
		return ""
	}
	for _, e := range t.Elems {
		if e.Key == key {
			return strings.TrimSpace(e.Value)
		}
	}
	return ""
}

func (t *table) child(key string) *table {
	for i := range t.Tables {
		if t.Tables[i].Key == key {
			return &t.Tables[i]
		}
	}
	return nil
}

type certificate struct {
	subject, issuer, sha1 string
	notAfter              int64 // 0 when unknown
}

func (c *certificate) expired(at int64) bool {
	return c != nil && c.notAfter != 0 && at != 0 && c.notAfter <= at
}

// certOf reads the certificate reported by the ssl-cert script.
func certOf(p port) *certificate {
	s := findScript(p, "ssl-cert")
	if s == nil {
		return nil
	}
	name := func(t *table) string {
		if cn := t.elem("commonName"); cn != "" {
			return cn
		}
		return t.elem("organizationName")
	}
	c := &certificate{subject: name(s.child("subject")), issuer: name(s.child("issuer")), sha1: s.elem("sha1")}
	if end := s.child("validity").elem("notAfter"); len(end) >= 19 {
		if t, err := time.Parse("2006-01-02T15:04:05", end[:19]); err == nil {
			c.notAfter = t.Unix()
		}
	}
	return c
}

func httpTitle(p port) string {
	s := findScript(p, "http-title")
	if s == nil {
		return ""
	}
	if title := s.elem("title"); title != "" {
		return title
	}
	first, _, _ := strings.Cut(strings.TrimSpace(s.Output), "\n")
	return first
}

func httpServer(p port) string {
	if s := findScript(p, "http-server-header"); s != nil {
		return joinLines(s.Output)
	}
	if s := findScript(p, "http-headers"); s != nil {
		for line := range strings.SplitSeq(s.Output, "\n") {
			key, value, _ := strings.Cut(strings.TrimSpace(line), ":")
			if strings.EqualFold(key, "server") {
				return strings.TrimSpace(value)
			}
		}
	}
	return ""
}

// sshKeys returns "ssh-ed25519 256 aa:bb:cc" for each host key.
func sshKeys(p port) string {
	s := findScript(p, "ssh-hostkey")
	if s == nil {
		return ""
	}
	var keys []string
	for i := range s.Tables {
		t := &s.Tables[i]
		if fp := t.elem("fingerprint"); fp != "" {
			keys = append(keys, strings.Join([]string{t.elem("type"), t.elem("bits"), fp}, " "))
		}
	}
	return strings.Join(keys, "\n")
}

func joinLines(s string) string {
	var parts []string
	for line := range strings.SplitSeq(s, "\n") {
		if line = strings.TrimSpace(line); line != "" {
			parts = append(parts, line)
		}
	}
	return strings.Join(parts, ", ")
}
