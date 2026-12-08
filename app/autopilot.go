package app

import (
	"errors"
	"io"
	"strings"

	"github.com/nyaosorg/go-readline-ny"
	"github.com/nyaosorg/go-readline-ny/keys"
	"github.com/nyaosorg/go-ttyadapter/auto"

	"github.com/hymkor/csvi/candidate"
)

type autoPilot struct {
	*auto.Pilot
	pushed []string
}

func newAutoPilot(script string) *autoPilot {
	text := strings.Split(script, "|")
	return &autoPilot{
		Pilot: &auto.Pilot{
			Text: text,
		},
	}
}

func (ap *autoPilot) GetKey() (string, error) {
	if n := len(ap.pushed); n > 0 {
		k := ap.pushed[n-1]
		ap.pushed = ap.pushed[:n-1]
		return k, nil
	}
	return ap.Pilot.GetKey()
}

func (ap *autoPilot) ReadLine(_ io.Writer, x string, y string, _ candidate.Candidate) (rc string, err error) {
	rc, err = ap.GetKey()
	return
}

func isExcelExitKey(k string) bool {
	switch k {
	case keys.Enter, "\n", keys.CtrlI, keys.ShiftTab, keys.Up, keys.Down, keys.Left, keys.Right:
		return true
	}
	return false
}

func (ap *autoPilot) ReadLineExcel(_ io.Writer, _ string, defaultText string, _ candidate.Candidate, isDirect bool) (string, string, error) {
	text := defaultText
	if !isDirect {
		var err error
		text, err = ap.GetKey()
		if err != nil {
			return "", "", err
		}
		if text == keys.CtrlG || text == keys.CtrlC {
			return "", "", readline.CtrlC
		}
	}
	next, err := ap.GetKey()
	if err != nil {
		if errors.Is(err, io.EOF) {
			return text, "", nil
		}
		return "", "", err
	}
	if next == keys.CtrlG || next == keys.CtrlC {
		return "", "", readline.CtrlC
	}
	if isExcelExitKey(next) {
		return text, next, nil
	}
	ap.pushed = append(ap.pushed, next)
	return text, "", nil
}

func (ap *autoPilot) GetFilename(out io.Writer, prompt string, defaultName string) (rc string, err error) {
	rc, err = ap.GetKey()
	return
}
