package csvi

import (
	"errors"
	"fmt"
	"io"
	"strings"

	"github.com/nyaosorg/go-readline-ny"
	"github.com/nyaosorg/go-readline-ny/keys"

	"github.com/hymkor/csvi/candidate"
	"github.com/hymkor/csvi/uncsv"
)

// ExcelReadLiner is an optional interface that a Pilot may implement to support
// Excel-like cell editing, where navigation keys (Enter, Tab, Shift+Tab, arrows)
// commit the input and return the pressed key so the editor can move the cursor.
type ExcelReadLiner interface {
	ReadLineExcel(out io.Writer, prompt, defaultText string, c candidate.Candidate, isDirect bool) (text string, exitKey string, err error)
}

func isPrintableInput(ch string) bool {
	if ch == "" || strings.HasPrefix(ch, "\x1B") {
		return false
	}
	for _, r := range ch {
		if r < 0x20 || r == 0x7F {
			return false
		}
	}
	return true
}

func isRowEmpty(row *uncsv.Row) bool {
	if row == nil {
		return true
	}
	for _, c := range row.Cell {
		if c.Text() != "" {
			return false
		}
	}
	return true
}

func (app *Application) headerColCount() int {
	if front := app.Front(); front != nil {
		return len(front.Cell)
	}
	return 1
}

func (app *Application) defaultTerm() string {
	if app.Mode.DefaultTerm != "" {
		return app.Mode.DefaultTerm
	}
	return uncsv.OsNewline
}

func (app *Application) commitAutoBlankRow() {
	if app.autoBlankRow != nil {
		app.autoBlankRow = nil
		app.prevLastTerm = ""
		app.setHardDirty()
	}
}

func (app *Application) pruneAutoBlankRow() {
	if app.autoBlankRow == nil {
		return
	}
	blank := app.autoBlankRow
	app.autoBlankRow = nil
	if !isRowEmpty(blank) {
		app.prevLastTerm = ""
		app.setHardDirty()
		return
	}
	back := app.Back()
	if back != nil && back.Row == blank && app.Len() > 1 {
		prev := back.Prev()
		back.Remove()
		if prev != nil {
			prev.Term = app.prevLastTerm
		}
		if app.cursorRow.Row == blank {
			app.cursorRow = app.Back()
		}
		if app.startRow.Row == blank {
			app.startRow = app.Back()
		}
		app.clearCache()
	}
	app.prevLastTerm = ""
}

func (app *Application) appendAutoBlankRow() {
	colCount := len(app.cursorRow.Cell)
	if hc := app.headerColCount(); hc > colCount {
		colCount = hc
	}
	app.prevLastTerm = app.cursorRow.Term
	newRow := uncsv.NewRow(app.Mode)
	newRow.Term = app.cursorRow.Term
	if app.cursorRow.Term == "" {
		app.cursorRow.Term = app.defaultTerm()
	}
	for len(newRow.Cell) < colCount {
		newRow.Insert(0, "", app.Mode)
	}
	app.cursorRow = app.cursorRow.InsertAfter(&newRow)
	app.autoBlankRow = &newRow
	app.clearCache()
}

func (app *Application) moveUpExcel() {
	if prev := app.cursorRow.Prev(); prev != nil {
		app.cursorRow = prev
		app.pruneAutoBlankRow()
	}
}

func (app *Application) moveDownExcel(cfg *Config, allowAppend bool) {
	if next := app.cursorRow.Next(); next != nil {
		app.cursorRow = next
	} else if allowAppend &&
		!cfg.ReadOnly &&
		!(cfg.ProtectHeader && app.cursorRow.lnum+1 < cfg.HeaderLines) &&
		!isRowEmpty(app.cursorRow.Row) {
		app.appendAutoBlankRow()
	}
	if allowAppend && app.tabOriginCol >= 0 {
		app.cursorCol = app.tabOriginCol
		app.tabOriginCol = -1
	}
}

func (app *Application) moveRightExcel(cfg *Config) {
	nextCol := app.cursorCol + 1
	if nextCol < len(app.cursorRow.Cell) {
		app.cursorCol = nextCol
		return
	}
	if nextCol < app.headerColCount() {
		for len(app.cursorRow.Cell) <= nextCol {
			app.cursorRow.Insert(len(app.cursorRow.Cell), "", app.Mode)
		}
		app.cursorCol = nextCol
		app.setHardDirty()
		app.clearCache()
		return
	}
	if app.Len() == 1 &&
		!cfg.FixColumn &&
		!cfg.ReadOnly &&
		!(cfg.ProtectHeader && app.cursorRow.lnum < cfg.HeaderLines) &&
		(app.IsDirty() || (len(app.cursorRow.Cell) == 1 && app.cursorRow.Cell[0].Text() == "")) {
		app.cursorRow.Insert(len(app.cursorRow.Cell), "", app.Mode)
		app.cursorCol = nextCol
		app.setHardDirty()
		app.clearCache()
	}
}

func (app *Application) moveAfterExcelEdit(exitKey string, cfg *Config) {
	switch exitKey {
	case keys.Enter, "\n":
		app.moveDownExcel(cfg, true)
	case keys.Down:
		app.tabOriginCol = -1
		app.moveDownExcel(cfg, false)
	case keys.Up:
		app.tabOriginCol = -1
		app.moveUpExcel()
	case keys.CtrlI:
		if app.tabOriginCol < 0 {
			app.tabOriginCol = app.cursorCol
		}
		app.moveRightExcel(cfg)
	case keys.ShiftTab:
		if app.cursorCol > 0 {
			app.cursorCol--
		}
	case keys.Right:
		app.tabOriginCol = -1
		app.moveRightExcel(cfg)
	case keys.Left:
		app.tabOriginCol = -1
		if app.cursorCol > 0 {
			app.cursorCol--
		}
	}
}

func (app *Application) readlineExcelAndValidate(prompt, text string, row *RowPtr, col int, isDirect bool) (string, string, error) {
	candidates := makeCandidate(row.lnum-1, col, row)
	for {
		var exitKey string
		var err error
		if ep, ok := app.Config.Pilot.(ExcelReadLiner); ok {
			text, exitKey, err = ep.ReadLineExcel(app.out, prompt, text, candidates, isDirect)
		} else {
			text, err = app.Config.Pilot.ReadLine(app.out, prompt, text, candidates)
		}
		if err != nil {
			return "", "", err
		}
		tx, err := app.Config.validate(row, col, text)
		if err == nil {
			return tx, exitKey, nil
		}
		prompt = fmt.Sprintf("%s: Re-enter>", err.Error())
		isDirect = false
	}
}

func (app *Application) editCellExcel(initialText string, isDirect bool, cfg *Config) string {
	if m := app.checkWriteProtect(app.cursorRow); m != "" {
		return m
	}
	cursor := &app.cursorRow.Cell[app.cursorCol]
	modifiedBefore := cursor.Modified()
	q := cursor.IsQuoted()
	app.clearCache()
	prompt := fmt.Sprintf("(%d,%d)> ", app.cursorCol+1, app.cursorRow.lnum+1)
	text, exitKey, err := app.readlineExcelAndValidate(prompt, initialText, app.cursorRow, app.cursorCol, isDirect)
	if err != nil {
		if errors.Is(err, io.EOF) || errors.Is(err, readline.CtrlC) {
			return errCanceled.Error()
		}
		return err.Error()
	}
	app.cursorRow.Replace(app.cursorCol, text, app.Mode)
	if q {
		*cursor = cursor.Quote(app.Mode)
	}
	modifiedAfter := cursor.Modified()
	if app.cursorRow.Row == app.autoBlankRow && !isRowEmpty(app.autoBlankRow) {
		app.commitAutoBlankRow()
	}
	app.updateSoftDirty(modifiedBefore, modifiedAfter)
	app.moveAfterExcelEdit(exitKey, cfg)
	return ""
}

func (app *Application) insertEmptyRowExcel(after bool, cfg *Config) string {
	if after {
		if cfg.ProtectHeader && app.cursorRow.lnum+1 < cfg.HeaderLines {
			return msgProtectHeader
		}
		if cfg.ReadOnly {
			return msgReadOnly
		}
	} else {
		if m := cfg.checkWriteProtect(app.cursorRow); m != "" {
			return m
		}
	}
	app.commitAutoBlankRow()
	colCount := len(app.cursorRow.Cell)
	if hc := app.headerColCount(); hc > colCount {
		colCount = hc
	}
	newRow := uncsv.NewRow(app.Mode)
	if after {
		newRow.Term = app.cursorRow.Term
		if app.cursorRow.Term == "" {
			app.cursorRow.Term = app.defaultTerm()
		}
		for len(newRow.Cell) < colCount {
			newRow.Insert(0, "", app.Mode)
		}
		app.cursorRow = app.cursorRow.InsertAfter(&newRow)
	} else {
		startPrevP := app.startRow.Prev()
		for len(newRow.Cell) < colCount {
			newRow.Insert(0, "", app.Mode)
		}
		app.cursorRow = app.cursorRow.InsertBefore(&newRow)
		if startPrevP != nil {
			app.startRow = startPrevP.Next()
		} else {
			app.startRow = app.Front()
		}
	}
	app.repaint()
	app.clearCache()
	app.setHardDirty()
	return ""
}

func (app *Application) handleExcelKey(ch string, cfg *Config, cellWidth *CellWidth) (*Result, string) {
	var message string
	switch ch {
	case keys.CtrlL:
		app.clearCache()
	case "\x1BL":
		message = app.cmdSwitchEncoding()
	case keys.CtrlQ, keys.AltQ:
		if rc, err := app.cmdQuit(); err != nil {
			message = err.Error()
		} else if rc != nil {
			return rc, ""
		}
	case keys.CtrlS, "\x1Bw":
		if msg, err := app.cmdSave(); err != nil {
			message = err.Error()
		} else {
			message = msg
		}
		app.clearCache()
	case keys.PageDown:
		app.tabOriginCol = -1
		app.pruneAutoBlankRow()
		app.pageDown()
	case keys.PageUp, keys.CtrlB:
		app.tabOriginCol = -1
		app.pruneAutoBlankRow()
		app.pageUp()
	case keys.Down, keys.CtrlN:
		app.tabOriginCol = -1
		app.moveDownExcel(cfg, false)
	case keys.Enter, "\n":
		app.moveDownExcel(cfg, true)
	case keys.Up, keys.CtrlP:
		app.tabOriginCol = -1
		app.moveUpExcel()
	case keys.Left:
		app.tabOriginCol = -1
		if app.cursorCol > 0 {
			app.cursorCol--
		}
	case keys.ShiftTab:
		if app.cursorCol > 0 {
			app.cursorCol--
		}
	case keys.Right:
		app.tabOriginCol = -1
		app.moveRightExcel(cfg)
	case keys.CtrlI:
		app.moveRightExcel(cfg)
	case keys.Home, keys.CtrlA:
		app.tabOriginCol = -1
		app.cursorCol = 0
	case keys.End, keys.CtrlE:
		app.tabOriginCol = -1
		app.cursorCol = len(app.cursorRow.Cell) - 1
	case "\x1B<", "\x1B[1;5H":
		app.tabOriginCol = -1
		app.pruneAutoBlankRow()
		app.cursorRow = app.Front()
		app.startRow = app.Front()
		app.cursorCol = 0
		app.startCol = 0
	case "\x1B>", "\x1B[1;5F":
		app.tabOriginCol = -1
		app.pruneAutoBlankRow()
		app.cursorRow = app.Back()
	case keys.F2, "\x1Br":
		message = app.editCellExcel(app.cursorRow.Cell[app.cursorCol].Text(), false, cfg)
	case "\x1BR":
		message = cmdEditCellExtEditor(app)
		if app.cursorRow.Row == app.autoBlankRow && !isRowEmpty(app.autoBlankRow) {
			app.commitAutoBlankRow()
		}
	case keys.Delete, keys.Backspace, keys.CtrlH:
		message = app.clearCurrentCell()
	case keys.CtrlZ, "\x1Bu":
		app.undoCurrentCell()
	case keys.CtrlC:
		app.killbuffer = app.yankCurrentCell(app.cursorRow, app.cursorCol)
		message = "Copied cell"
	case keys.CtrlX:
		if m := cfg.checkWriteProtect(app.cursorRow); m != "" {
			message = m
			break
		}
		yanked := app.yankCurrentCell(app.cursorRow, app.cursorCol)
		if errMsg := app.clearCurrentCell(); errMsg != "" {
			message = errMsg
			break
		}
		app.killbuffer = yanked
		message = "Cut cell"
	case keys.CtrlV, keys.AltP:
		message = app.cmdPaste(pasteOver)
	case "\x1BP":
		message = app.cmdPaste(pasteBefore)
	case "\x1By":
		message = app.cmdYankMenu()
	case "\x1Bd":
		app.pruneAutoBlankRow()
		message = app.cmdDeleteMenu(cfg)
	case "\x1Bo":
		message = app.insertEmptyRowExcel(true, cfg)
	case keys.CtrlO:
		message = app.insertEmptyRowExcel(false, cfg)
	case "\x1Bi":
		message = app.cmdInsertCell(false, cfg)
	case "\x1Ba":
		message = app.cmdInsertCell(true, cfg)
	case "\x1BI":
		app.pruneAutoBlankRow()
		message = app.cmdInsertColumn(false, cfg)
	case "\x1BA":
		app.pruneAutoBlankRow()
		message = app.cmdInsertColumn(true, cfg)
	case keys.CtrlF, "\x1B/":
		app.pruneAutoBlankRow()
		message = app.cmdSearchPrompt(true)
	case "\x1B?":
		app.pruneAutoBlankRow()
		message = app.cmdSearchPrompt(false)
	case "\x1Bn":
		app.pruneAutoBlankRow()
		message = app.cmdSearchNext(false)
	case "\x1BN":
		app.pruneAutoBlankRow()
		message = app.cmdSearchNext(true)
	case "\x1Bs", "\x1BS":
		app.pruneAutoBlankRow()
		message = app.cmdSort(cfg, ch == "\x1Bs")
	case "\x1B\"":
		app.toggleQuoteCurrentCell()
	case "\x1B=":
		app.fitWidthAll(cellWidth)
	default:
		if isPrintableInput(ch) {
			message = app.editCellExcel(ch, true, cfg)
		}
	}
	return nil, message
}
