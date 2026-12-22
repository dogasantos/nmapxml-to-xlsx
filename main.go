// Command nmapxml-to-xlsx converts nmap XML reports into an Excel workbook.
package main

import (
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"
)

const version = "1.0.0"

func main() {
	var inputs []string
	var output string
	var all, showVersion bool
	addInput := func(path string) error { inputs = append(inputs, path); return nil }
	for _, name := range []string{"x", "xml"} {
		flag.Func(name, "nmap XML `report`, repeatable (\"-\" reads stdin)", addInput)
	}
	for _, name := range []string{"o", "xlsx"} {
		flag.StringVar(&output, name, "", "output `file` (default: first report with the .xlsx extension)")
	}
	flag.BoolVar(&all, "all", false, "include closed and filtered ports")
	flag.BoolVar(&showVersion, "version", false, "print version")
	flag.Usage = func() {
		fmt.Fprintln(os.Stderr, "Usage: nmapxml-to-xlsx [-o report.xlsx] [-all] scan.xml [more.xml ...]")
		flag.PrintDefaults()
	}
	// Reports and flags may come in any order.
	flag.Parse()
	for flag.NArg() > 0 {
		inputs = append(inputs, flag.Arg(0))
		flag.CommandLine.Parse(flag.Args()[1:])
	}

	if showVersion {
		fmt.Println("nmapxml-to-xlsx", version)
		return
	}
	if len(inputs) == 0 {
		flag.Usage()
		os.Exit(2)
	}
	if output == "" {
		output = defaultOutput(inputs[0])
	}
	if err := run(inputs, output, all); err != nil {
		fmt.Fprintln(os.Stderr, "nmapxml-to-xlsx:", err)
		os.Exit(1)
	}
}

func defaultOutput(input string) string {
	if input == "-" {
		return "nmap.xlsx"
	}
	return strings.TrimSuffix(input, filepath.Ext(input)) + ".xlsx"
}

// run writes the workbook with everything that could be read, and still
// returns an error when a report was damaged.
func run(inputs []string, output string, all bool) error {
	for _, input := range inputs {
		if input != "-" && sameFile(input, output) {
			return fmt.Errorf("output would overwrite the report %s", input)
		}
	}
	data := newScan(all)
	var damaged error
	for _, input := range inputs {
		if err := load(data, input); errors.Is(err, errPartial) {
			damaged = errors.Join(damaged, fmt.Errorf("%s: %w", input, err))
		} else if err != nil {
			return fmt.Errorf("%s: %w", input, err)
		}
	}

	sheets, stats := buildSheets(data)
	if err := writeAtomic(output, func(w io.Writer) error { return writeWorkbook(w, sheets) }); err != nil {
		return err
	}
	fmt.Fprintf(os.Stderr, "%d hosts, %d ports and %d script results saved to %s\n", stats.hosts, stats.ports, stats.scripts, output)
	return damaged
}

func load(data *scan, path string) error {
	if path == "-" {
		return data.read(os.Stdin, "stdin")
	}
	f, err := os.Open(path)
	if err != nil {
		return err
	}
	defer f.Close()
	return data.read(f, filepath.Base(path))
}

func sameFile(a, b string) bool {
	infoA, errA := os.Stat(a)
	infoB, errB := os.Stat(b)
	return errA == nil && errB == nil && os.SameFile(infoA, infoB)
}

// writeAtomic replaces path only after everything was written.
func writeAtomic(path string, write func(io.Writer) error) error {
	f, err := os.CreateTemp(filepath.Dir(path), "."+filepath.Base(path)+".*")
	if err != nil {
		return err
	}
	defer os.Remove(f.Name()) // no-op after the rename
	if err := errors.Join(write(f), f.Chmod(0o644), f.Close()); err != nil {
		return err
	}
	return os.Rename(f.Name(), path)
}
