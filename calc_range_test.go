// Copyright 2016 - 2026 The excelize Authors. All rights reserved. Use of
// this source code is governed by a BSD-style license that can be found in
// the LICENSE file.

package excelize

import (
	"testing"
	"time"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

// TestCalcLargeRangeClamp verifies that a formula range far larger than the
// worksheet data does not materialise a dense matrix over the whole range,
// while ordinary ranges keep their exact dimensions and semantics.
func TestCalcLargeRangeClamp(t *testing.T) {
	f := NewFile()
	require.NoError(t, f.SetCellValue("Sheet1", "A2", 1))
	require.NoError(t, f.SetCellValue("Sheet1", "B2", 2))
	require.NoError(t, f.SetCellValue("Sheet1", "A3", 3))
	_, err := f.NewSheet("Sheet2")
	require.NoError(t, err)
	_, err = f.NewSheet("Sheet3")
	require.NoError(t, err)

	calc := func(formula string) string {
		t.Helper()
		require.NoError(t, f.SetCellFormula("Sheet2", "A1", formula))
		// CalcCellValue caches resolved cells; use a fresh file copy via
		// the formula cell only, data cells are unchanged between cases.
		value, err := f.CalcCellValue("Sheet2", "A1")
		require.NoError(t, err, formula)
		return value
	}

	// Near-whole-sheet range ending one column short of MaxColumns, and
	// the symmetric one-row-short form.
	start := time.Now()
	assert.Equal(t, "6", calc("SUM(Sheet1!A2:XFC102)"))
	assert.Less(t, time.Since(start), 2*time.Second)
	assert.Equal(t, "6", calc("SUM(Sheet1!A1:B1048575)"))
	assert.Equal(t, "3", calc("COUNT(Sheet1!A2:XFC102)"))
	assert.Equal(t, "3", calc("COUNTA(Sheet1!A2:XFC102)"))
	assert.Equal(t, "2", calc("AVERAGE(Sheet1!A2:XFC102)"))
	assert.Equal(t, "1", calc("INDEX(Sheet1!A2:XFC102,1,1)"))

	// Whole column/row and exact-maximum ranges keep working.
	assert.Equal(t, "4", calc("SUM(Sheet1!A:A)"))
	assert.Equal(t, "3", calc("SUM(Sheet1!2:2)"))
	assert.Equal(t, "6", calc("SUM(Sheet1!A2:XFD1048576)"))

	// Dimension functions read the reference, not the trimmed matrix.
	assert.Equal(t, "101", calc("ROWS(Sheet1!A2:XFC102)"))
	assert.Equal(t, "16383", calc("COLUMNS(Sheet1!A2:XFC102)"))
	assert.Equal(t, "2", calc("ROW(Sheet1!A2:XFC102)"))
	assert.Equal(t, "1", calc("COLUMN(Sheet1!A2:XFC102)"))

	// Empty worksheet with a large range.
	assert.Equal(t, "0", calc("SUM(Sheet3!A1:XFC102)"))

	// Ordinary ranges are not trimmed: empty-cell semantics are exact.
	assert.Equal(t, "6", calc("COUNTBLANK(Sheet1!A1:C3)"))
	assert.Equal(t, "2597", calc("COUNTBLANK(Sheet1!A1:Z100)"))
	assert.Equal(t, "", calc("INDEX(Sheet1!A1:Z100,100,26)"))
	assert.Equal(t, "2", calc("INDEX(Sheet1!A1:C3,2,2)"))
}
