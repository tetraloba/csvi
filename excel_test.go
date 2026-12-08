package csvi_test

import (
	"fmt"
	"path/filepath"
	"strings"
	"testing"

	"github.com/nyaosorg/go-readline-ny/keys"

	"github.com/hymkor/csvi/uncsv"
)

func testExcelCase(t *testing.T, source, op, result string, options ...string) {
	t.Helper()
	path := filepath.Join(t.TempDir(), "test.tsv")
	args := make([]string, 0, len(options)+4)
	args = append(args, "-excel")
	args = append(args, options...)
	args = append(args, "-auto")
	if op != "" {
		op = fmt.Sprintf("%s|%s|%s|%s|y", op, keys.CtrlS, path, keys.CtrlQ)
	} else {
		op = fmt.Sprintf("%s|%s|%s|y", keys.CtrlS, path, keys.CtrlQ)
	}
	args = append(args, op)
	testRun(t, strings.NewReader(source), args...)
	checkResult(t, op, path, result)
}

func TestExcelDirectInputTabAndEnter(t *testing.T) {
	src := "日付\t費目\t金額\n"
	op := strings.Join([]string{
		keys.Enter,
		"2026-11-29", keys.CtrlI,
		"食費", keys.CtrlI,
		"500", keys.Enter,
	}, "|")
	exp := "日付\t費目\t金額\n2026-11-29\t食費\t500\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelMultiRowTabOriginAndNewRows(t *testing.T) {
	src := "日付\t費目\t金額\n2026-11-28\t食費\t300\n"
	op := strings.Join([]string{
		keys.Down,
		keys.Enter,
		"2026-11-29", keys.CtrlI,
		"食費", keys.CtrlI,
		"500", keys.Enter,
		"2026-11-30", keys.CtrlI,
		"交通費", keys.CtrlI,
		"240", keys.Enter,
	}, "|")
	exp := "日付\t費目\t金額\n2026-11-28\t食費\t300\n2026-11-29\t食費\t500\n2026-11-30\t交通費\t240\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelNewEmptyFile(t *testing.T) {
	op := strings.Join([]string{
		"日付", keys.CtrlI,
		"費目", keys.CtrlI,
		"金額", keys.Enter,
		"2026-11-29", keys.CtrlI,
		"食費", keys.CtrlI,
		"500", keys.Enter,
	}, "|")
	nl := uncsv.OsNewline
	exp := "日付\t費目\t金額" + nl + "2026-11-29\t食費\t500" + nl
	testExcelCase(t, "", op, exp, "-t")
}

func TestExcelArrowAndShiftTabNavigation(t *testing.T) {
	src := "a\tb\tc\nd\te\tf\n"
	op := strings.Join([]string{
		"A", keys.Right,
		"B", keys.Down,
		"E", keys.ShiftTab,
		"D", keys.Up,
		keys.Right, keys.Right,
		"C", keys.Left,
		"B2", keys.Enter,
	}, "|")
	exp := "A\tB2\tC\nD\tE\tf\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelF2AndCancelAndUndo(t *testing.T) {
	src := "100\t200\n300\t400\n"
	op := strings.Join([]string{
		keys.F2, "150", keys.Enter,
		"999", keys.CtrlG,
		keys.CtrlI,
		"450", keys.Enter,
		keys.Up,
		keys.CtrlZ,
	}, "|")
	exp := "150\t200\n300\t400\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelDeleteBackspaceCopyCutPaste(t *testing.T) {
	src := "one\ttwo\tthree\n"
	op := strings.Join([]string{
		keys.CtrlC,
		keys.Right,
		keys.CtrlV,
		keys.Right,
		keys.Delete,
		keys.Left,
		keys.CtrlX,
		keys.Right,
		keys.CtrlV,
		keys.Left,
		"mid", keys.Enter,
		keys.Up,
		keys.Left,
		keys.Backspace,
	}, "|")
	exp := "\tmid\tone\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelReadOnlyAndProtectHeader(t *testing.T) {
	src := "h1\th2\nv1\tv2\n"
	op := strings.Join([]string{
		"X", keys.Enter,
		keys.Delete,
		keys.Down,
		"Y", keys.Enter,
	}, "|")
	testExcelCase(t, src, op, src, "-t", "-readonly")

	opProtected := strings.Join([]string{
		"X", keys.Down,
		"Z", keys.Enter,
	}, "|")
	expProtected := "h1\th2\nZ\tv2\n"
	testExcelCase(t, src, opProtected, expProtected, "-t", "-p", "-h", "1")
}

func TestExcelFixColumn(t *testing.T) {
	src := "a\tb\nc\td\n"
	op := strings.Join([]string{
		"\x1BI", // Meta+I blocked by -fixcol
		keys.Down,
		"C", keys.CtrlI,
		"D", keys.Enter,
		"E", keys.CtrlI,
		"F", keys.Enter,
	}, "|")
	exp := "a\tb\nC\tD\nE\tF\n"
	testExcelCase(t, src, op, exp, "-t", "-fixcol")
}

func TestExcelPruneAutoBlankRow(t *testing.T) {
	src := "a\tb\nc\td"
	op := strings.Join([]string{
		keys.Down,
		keys.Enter,
		keys.Up,
	}, "|")
	testExcelCase(t, src, op, src, "-t")
}

func TestExcelModeToggleWithMetaE(t *testing.T) {
	src := "a,b\nc,d\n"
	op := strings.Join([]string{
		"\x1Be", // switch to Excel mode
		"X", keys.CtrlI,
		"Y", keys.Enter,
		"\x1Be", // switch back to Vi mode
		"r", "Z",
	}, "|")
	exp := "X,Y\nZ,d\n"
	testCase(t, src, op, exp)
}
