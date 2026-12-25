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

func TestExcelTabAppendColumnAndPrune(t *testing.T) {
	src := "日付\t費目\t金額\n2026-11-28\t食費\t300\n"
	op := strings.Join([]string{
		keys.End,
		keys.CtrlI,
		"メモ", keys.Enter,
		keys.Home,
		keys.CtrlI, keys.CtrlI, keys.CtrlI,
		"コンビニ", keys.Enter,
	}, "|")
	exp := "日付\t費目\t金額\tメモ\n2026-11-28\t食費\t300\tコンビニ\n"
	testExcelCase(t, src, op, exp, "-t")

	// Trailing auto-blank cell created by Tab must be pruned if left empty.
	src2 := "a\tb\nc\td"
	opPrune := strings.Join([]string{
		keys.CtrlI,
		keys.CtrlI, // creates auto-blank col 2 on row 0
		keys.ShiftTab,
		keys.Down,
		keys.CtrlI, // creates auto-blank col 2 on row 1, then saved directly
	}, "|")
	testExcelCase(t, src2, opPrune, src2, "-t")

	// With -fixcol, Tab on rightmost column must not append a new column.
	opFixCol := strings.Join([]string{
		keys.CtrlI,
		keys.CtrlI,
		"B", keys.Enter,
	}, "|")
	expFixCol := "a\tB\nc\td"
	testExcelCase(t, src2, opFixCol, expFixCol, "-t", "-fixcol")
}

func TestExcelCtrlArrowMovement(t *testing.T) {
	src := "a\t\tb\tc\n\t\t\t\nd\te\t\tf\n"
	op := strings.Join([]string{
		keys.CtrlRight, "X1", keys.CtrlI, // a -> (1,0) empty, write X1, Tab -> (2,0) "b"
		keys.CtrlRight,                   // (2,0) "b" -> (3,0) "c" (edge)
		keys.CtrlDown, "X2", keys.Down,   // (3,0) "c" -> (3,1) empty, write X2, Down -> (3,2) "f"
		keys.CtrlLeft, "X3", keys.Left,   // (3,2) "f" -> (2,2) empty, write X3, Left -> (1,2) "e"
		keys.CtrlUp, "X4", keys.Up,       // (1,2) "e" -> (1,1) empty, write X4, Up -> (1,0) "X1"
		keys.CtrlLeft,                    // (1,0) "X1" -> (0,0) "a"
		keys.CtrlDown,                    // (0,0) "a" -> (0,1) empty
		keys.CtrlDown,                    // (0,1) empty -> (0,2) "d"
		"D2", keys.Enter,
	}, "|")
	exp := "a\tX1\tb\tc\n\tX4\t\tX2\nD2\te\tX3\tf\n"
	testExcelCase(t, src, op, exp, "-t")
}

func TestExcelBlankRowAndSkipBlankCol(t *testing.T) {
	// Press Enter twice on the bottom row to insert an intentional blank row.
	src := "日付\t費目\t金額\n2026-11-28\t食費\t300\n"
	opBlankRow := strings.Join([]string{
		keys.Down,
		keys.Enter, // creates pending blank row 2
		keys.Enter, // commits blank row 2 and creates pending blank row 3
		"2026-11-29", keys.CtrlI,
		"交通費", keys.CtrlI,
		"240", keys.Enter,
	}, "|")
	expBlankRow := "日付\t費目\t金額\n2026-11-28\t食費\t300\n\t\t\n2026-11-29\t交通費\t240\n"
	testExcelCase(t, src, opBlankRow, expBlankRow, "-t")

	// Existing empty bottom row: Enter should still append a new row below it.
	srcEmptyBottom := "a\tb\n\t\n"
	opEmptyBottom := strings.Join([]string{
		keys.Down,
		keys.Enter,
		"c", keys.Enter,
	}, "|")
	expEmptyBottom := "a\tb\n\t\nc\t\n"
	testExcelCase(t, srcEmptyBottom, opEmptyBottom, expEmptyBottom, "-t")

	// Skip a blank notes column (補足) by pressing Tab twice from 金額 to create 合計.
	srcCols := "日付\t費目\t金額\n2026-11-28\t食費\t300\n"
	opSkipCol := strings.Join([]string{
		keys.End,
		keys.CtrlI, // creates pending 補足 col 3
		keys.CtrlI, // commits blank 補足 col 3 and creates pending 合計 col 4
		"合計", keys.Enter,
		keys.Home,
		keys.CtrlI, keys.CtrlI, keys.CtrlI, keys.CtrlI,
		"300", keys.Enter,
	}, "|")
	expSkipCol := "日付\t費目\t金額\t\t合計\n2026-11-28\t食費\t300\t\t300\n"
	testExcelCase(t, srcCols, opSkipCol, expSkipCol, "-t")

	// Existing empty rightmost cell: Tab should still append a new column right of it.
	srcEmptyRight := "日付\t費目\t金額\t\n"
	opEmptyRight := strings.Join([]string{
		keys.End,
		keys.CtrlI,
		"合計", keys.Enter,
	}, "|")
	expEmptyRight := "日付\t費目\t金額\t\t合計\n"
	testExcelCase(t, srcEmptyRight, opEmptyRight, expEmptyRight, "-t")
}

func TestExcelF2Variants(t *testing.T) {
	src := "alpha\tbeta\tgamma\n"
	op := strings.Join([]string{
		keys.F2, "ALPHA", keys.CtrlI,
		"\x1BOQ", "BETA", keys.CtrlI,
		"\x1B[12~", "GAMMA", keys.Enter,
	}, "|")
	exp := "ALPHA\tBETA\tGAMMA\n"
	testExcelCase(t, src, op, exp, "-t")
}
