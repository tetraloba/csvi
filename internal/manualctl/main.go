package manualctl

import (
	"context"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"sync"

	"github.com/nyaosorg/go-ttyadapter"
	"github.com/nyaosorg/go-ttyadapter/fav"

	"github.com/nyaosorg/go-readline-ny"
	"github.com/nyaosorg/go-readline-ny/completion"
	"github.com/nyaosorg/go-readline-ny/keys"
	"github.com/nyaosorg/go-readline-skk"

	"github.com/hymkor/csvi/candidate"

	"github.com/hymkor/csvi/internal/ansi"
)

type clipBoard struct {
	value string
}

func (c *clipBoard) Read() (string, error) {
	return c.value, nil
}

func (c *clipBoard) Write(text string) error {
	c.value = text
	return nil
}

type ss3Tty struct {
	ttyadapter.Tty
}

// GetKey normalizes SS3 escape sequences (e.g. "\x1BOQ" for F2 on xterm-like
// terminals) into the keys.* constants expected by csvi and go-readline-ny.
// tty10pe does not treat "\x1BO" as a prefix, so it returns "\x1BO" and "Q"
// separately; reassembling them here prevents "Q" from leaking into the cell.
func (t *ss3Tty) GetKey() (string, error) {
	k, err := t.Tty.GetKey()
	if err != nil {
		return k, err
	}
	if k == "\x1BO" {
		next, err := t.Tty.GetKey()
		if err != nil {
			return k, err
		}
		switch next {
		case "P":
			return keys.F1, nil
		case "Q":
			return keys.F2, nil
		case "R":
			return keys.F3, nil
		case "S":
			return keys.F4, nil
		case "A":
			return keys.Up, nil
		case "B":
			return keys.Down, nil
		case "C":
			return keys.Right, nil
		case "D":
			return keys.Left, nil
		case "H":
			return keys.Home, nil
		case "F":
			return keys.End, nil
		default:
			return k + next, nil
		}
	}
	switch k {
	case "\x1BOQ", "\x1B[12~":
		return keys.F2, nil
	}
	return k, nil
}

type ManualCtl struct {
	ttyadapter.Tty
	clipBoard
}

func New() (*ManualCtl, error) {
	mc := &ManualCtl{
		Tty: &ss3Tty{Tty: &fav.Tty{}},
	}
	return mc, mc.Open(nil)
}

var predictColor = [...]string{"\x1B[3;22;34m", "\x1B[23;39m"}

var skkInitOnce sync.Once

func skkInit() {
	skkInitOnce.Do(func() {
		env := os.Getenv("GOREADLINESKK")
		if env != "" {
			_, err := skk.Config{
				MiniBuffer: skk.MiniBufferOnCurrentLine{},
			}.SetupWithString(env)
			if err != nil {
				fmt.Fprintln(os.Stderr, err.Error())
			}
		}
	})
}

func (m *ManualCtl) newCellEditor(out io.Writer, prompt, defaultStr string, c candidate.Candidate) *readline.Editor {
	skkInit()
	editor := &readline.Editor{
		Tty:     m.Tty,
		Writer:  out,
		Default: defaultStr,
		History: c,
		Cursor:  65535,
		PromptWriter: func(w io.Writer) (int, error) {
			return fmt.Fprintf(w, "\r%s%s%s", ansi.YELLOW, prompt, ansi.ERASE_LINE)
		},
		LineFeedWriter: func(readline.Result, io.Writer) (int, error) {
			return 0, nil
		},
		Highlight: []readline.Highlight{
			skk.WhiteMarkerHighlight,
			skk.BlackMarkerHighlight,
		},
		ResetColor:   "\x1B[0m",
		DefaultColor: "\x1B[0m",
		PredictColor: predictColor,
		Clipboard:    &m.clipBoard,
	}
	editor.BindKey(keys.CtrlG, readline.CmdInterrupt)
	editor.BindKey(keys.Escape+keys.CtrlG, readline.CmdInterrupt)
	editor.BindKey(keys.CtrlL, readline.CmdRepaintLine)
	return editor
}

func (m *ManualCtl) ReadLine(out io.Writer, prompt, defaultStr string, c candidate.Candidate) (string, error) {
	editor := m.newCellEditor(out, prompt, defaultStr, c)
	if len(c) > 0 {
		editor.BindKey(keys.CtrlI, &completion.CmdCompletion2{
			Candidates: func([]string) ([]string, []string) {
				return []string(c), []string(c)
			},
		})
	}

	defer io.WriteString(out, ansi.CURSOR_OFF)
	return editor.ReadLine(context.Background())
}

// ReadLineExcel reads a cell value in Excel-like mode.
// When isDirect is true, arrow keys commit the input and return the pressed key
// so the caller can move to the adjacent cell. Pressing F2 toggles between
// direct-entry mode and in-cell cursor editing mode.
func (m *ManualCtl) ReadLineExcel(out io.Writer, prompt, defaultStr string, c candidate.Candidate, isDirect bool) (string, string, error) {
	editor := m.newCellEditor(out, prompt, defaultStr, c)
	if len(c) > 0 {
		editor.BindKey(keys.Escape+keys.CtrlI, &completion.CmdCompletion2{
			Candidates: func([]string) ([]string, []string) {
				return []string(c), []string(c)
			},
		})
	}

	var exitKey string
	editInside := !isDirect

	bindCommit := func(k keys.Code, resultKey string) {
		editor.BindKey(k, readline.NewGoCommand("EXCEL_COMMIT", func(ctx context.Context, buf *readline.Buffer) readline.Result {
			exitKey = resultKey
			return readline.ENTER
		}))
	}
	bindCommit(keys.Enter, keys.Enter)
	bindCommit("\n", keys.Enter)
	bindCommit(keys.CtrlI, keys.CtrlI)
	bindCommit(keys.ShiftTab, keys.ShiftTab)
	bindCommit(keys.Up, keys.Up)
	bindCommit(keys.Down, keys.Down)

	editor.BindKey(keys.Left, readline.NewGoCommand("EXCEL_LEFT", func(ctx context.Context, buf *readline.Buffer) readline.Result {
		if editInside {
			return readline.CmdBackwardChar.Call(ctx, buf)
		}
		exitKey = keys.Left
		return readline.ENTER
	}))
	editor.BindKey(keys.Right, readline.NewGoCommand("EXCEL_RIGHT", func(ctx context.Context, buf *readline.Buffer) readline.Result {
		if editInside {
			return readline.CmdForwardChar.Call(ctx, buf)
		}
		exitKey = keys.Right
		return readline.ENTER
	}))
	editor.BindKey(keys.F2, readline.NewGoCommand("EXCEL_TOGGLE_EDIT", func(ctx context.Context, buf *readline.Buffer) readline.Result {
		editInside = !editInside
		return readline.CONTINUE
	}))
	editor.BindKey(keys.Escape+keys.Escape, readline.CmdInterrupt)

	defer io.WriteString(out, ansi.CURSOR_OFF)
	text, err := editor.ReadLine(context.Background())
	return text, exitKey, err
}

func (m *ManualCtl) GetFilename(out io.Writer, prompt, defaultStr string) (string, error) {
	skkInit()
	editor := &readline.Editor{
		Tty:     m.Tty,
		Writer:  out,
		Default: defaultStr,
		Cursor:  len(defaultStr) - len(filepath.Ext(defaultStr)),
		PromptWriter: func(w io.Writer) (int, error) {
			return fmt.Fprintf(w, "\r\x1B[0;33;40;1m%s%s", prompt, ansi.ERASE_LINE)
		},
		LineFeedWriter: func(readline.Result, io.Writer) (int, error) {
			return 0, nil
		},
		Highlight: []readline.Highlight{
			skk.WhiteMarkerHighlight,
			skk.BlackMarkerHighlight,
		},
		ResetColor:   "\x1B[0m",
		DefaultColor: "\x1B[0m",
		PredictColor: predictColor,
	}
	editor.BindKey(keys.CtrlI, &completion.CmdCompletionOrList2{
		Candidates: completion.PathComplete,
	})

	defer io.WriteString(out, ansi.CURSOR_OFF)
	editor.BindKey(keys.CtrlG, readline.CmdInterrupt)
	editor.BindKey(keys.Escape+keys.CtrlG, readline.CmdInterrupt)
	editor.BindKey(keys.CtrlL, readline.CmdRepaintLine)
	return editor.ReadLine(context.Background())
}
