package excel

import (
	"path/filepath"
	"strconv"
	"sync"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestConcurrentOpenFileIsSerialized(t *testing.T) {
	t.Setenv("EXCEL_MCP_BACKEND", "excelize")
	path := filepath.Join(t.TempDir(), "concurrent.xlsx")

	workbook, release, err := CreateWorkbook(path, "Sheet1", false)
	if err != nil {
		t.Fatal(err)
	}
	worksheet, err := workbook.FindSheet("Sheet1")
	if err != nil {
		t.Fatal(err)
	}
	if err := worksheet.SetValue("A1", 0); err != nil {
		t.Fatal(err)
	}
	if err := workbook.Save(); err != nil {
		t.Fatal(err)
	}
	worksheet.Release()
	release()

	const workers = 12
	var wait sync.WaitGroup
	errs := make(chan error, workers)
	for i := 0; i < workers; i++ {
		wait.Add(1)
		go func() {
			defer wait.Done()
			workbook, release, err := OpenFile(path)
			if err != nil {
				errs <- err
				return
			}
			defer release()
			worksheet, err := workbook.FindSheet("Sheet1")
			if err != nil {
				errs <- err
				return
			}
			defer worksheet.Release()
			value, err := worksheet.GetValue("A1")
			if err != nil {
				errs <- err
				return
			}
			number, err := strconv.Atoi(value)
			if err != nil {
				errs <- err
				return
			}
			if err := worksheet.SetValue("A1", number+1); err != nil {
				errs <- err
				return
			}
			if err := workbook.Save(); err != nil {
				errs <- err
			}
		}()
	}
	wait.Wait()
	close(errs)
	for err := range errs {
		t.Fatal(err)
	}

	file, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer file.Close()
	value, err := file.GetCellValue("Sheet1", "A1")
	if err != nil {
		t.Fatal(err)
	}
	if value != "12" {
		t.Fatalf("concurrent updates were lost: got %q, want 12", value)
	}
}
