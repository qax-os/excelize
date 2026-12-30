package excelize

import (
	"archive/zip"
	"bufio"
	"bytes"
	"crypto/sha256"
	"encoding/binary"
	"errors"
	"io"
	"io/fs"
	"math"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"sync"
	"testing"

	"github.com/stretchr/testify/assert"
	"github.com/stretchr/testify/require"
)

// errZipWriter is a mock ZipWriter with configurable Create and Close behavior.
type errZipWriter struct {
	createFunc func(string) (io.Writer, error)
	closeErr   error
}

func (m *errZipWriter) Create(name string) (io.Writer, error) {
	if m.createFunc != nil {
		return m.createFunc(name)
	}
	return &bytes.Buffer{}, nil
}

func (m *errZipWriter) AddFS(fs.FS) error { return nil }

func (m *errZipWriter) Close() error { return m.closeErr }

type errWriter struct {
	err       error
	writeN    int
	readFromN int64
}

func (e *errWriter) Write([]byte) (int, error) { return e.writeN, e.err }

func (e *errWriter) ReadFrom(io.Reader) (int64, error) { return e.readFromN, e.err }

func BenchmarkWrite(b *testing.B) {
	const s = "This is test data"
	for b.Loop() {
		f := NewFile()
		for row := 1; row <= 10000; row++ {
			for col := 1; col <= 20; col++ {
				val, err := CoordinatesToCellName(col, row)
				if err != nil {
					b.Error(err)
				}
				if err := f.SetCellValue("Sheet1", val, s); err != nil {
					b.Error(err)
				}
			}
		}
		// Save spreadsheet by the given path.
		if err := f.SaveAs("test.xlsx"); err != nil {
			b.Error(err)
		}
	}
}

func TestWriteTo(t *testing.T) {
	// Test WriteToBuffer err
	{
		f, buf := File{Pkg: sync.Map{}}, bytes.Buffer{}
		f.SetZipWriter(func(w io.Writer) ZipWriter { return zip.NewWriter(w) })
		f.Pkg.Store("/d/", []byte("s"))
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.EqualError(t, err, "zip: write to directory")
		f.Pkg.Delete("/d/")
	}
	// Test file path overflow
	{
		f, buf := File{Pkg: sync.Map{}}, bytes.Buffer{}
		f.SetZipWriter(func(w io.Writer) ZipWriter { return zip.NewWriter(w) })
		const maxUint16 = 1<<16 - 1
		f.Pkg.Store(strings.Repeat("s", maxUint16+1), nil)
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.EqualError(t, err, "zip: FileHeader.Name too long")
	}
	// Test StreamsWriter err
	{
		f, buf := File{Pkg: sync.Map{}}, bytes.Buffer{}
		f.SetZipWriter(func(w io.Writer) ZipWriter { return zip.NewWriter(w) })
		f.Pkg.Store("s", nil)
		f.streams = make(map[string]*StreamWriter)
		file, _ := os.Open("123")
		f.streams["s"] = &StreamWriter{rawData: bufferedWriter{tmp: file}}
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.Nil(t, err)
	}
	// Test write with temporary file
	{
		f, buf := File{tempFiles: sync.Map{}}, bytes.Buffer{}
		f.SetZipWriter(func(w io.Writer) ZipWriter { return zip.NewWriter(w) })
		const maxUint16 = 1<<16 - 1

		f.tempFiles.Store("s", tempPart{})
		f.tempFiles.Store(strings.Repeat("s", maxUint16+1), tempPart{})
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.EqualError(t, err, "zip: FileHeader.Name too long")
	}
	// Test write with unsupported workbook file format
	{
		f, buf := File{Pkg: sync.Map{}}, bytes.Buffer{}
		f.SetZipWriter(func(w io.Writer) ZipWriter { return zip.NewWriter(w) })
		f.Pkg.Store("/d", []byte("s"))
		f.Path = "Book1.xls"
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.EqualError(t, err, ErrWorkbookFileFormat.Error())
	}
	// Test write with unsupported charset content types.
	{
		f, buf := NewFile(), bytes.Buffer{}
		f.ContentTypes, f.Path = nil, filepath.Join("test", "TestWriteTo.xlsx")
		f.Pkg.Store(defaultXMLPathContentTypes, MacintoshCyrillicCharset)
		_, err := f.WriteTo(bufio.NewWriter(&buf))
		assert.EqualError(t, err, "XML syntax error on line 1: invalid UTF-8")
	}
	// Test WriteToBuffer with ZipWriter Close error
	{
		f := NewFile()
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{closeErr: errors.New("close error")}
		})
		_, err := f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "close error")
	}
	// Test writeToZip with stream Create error
	{
		f := NewFile()
		f.streams = make(map[string]*StreamWriter)
		f.streams["s"] = &StreamWriter{rawData: bufferedWriter{}}
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{
				createFunc: func(name string) (io.Writer, error) {
					if name == "s" {
						return nil, errors.New("create stream error")
					}
					return &bytes.Buffer{}, nil
				},
			}
		})
		_, err := f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "create stream error")
	}
	// Test writeToZip with stream rawData.Reader() error
	{
		f := NewFile()
		f.streams = make(map[string]*StreamWriter)
		tmp, err := os.CreateTemp("", "excelize-test-*")
		assert.NoError(t, err)
		assert.NoError(t, tmp.Close())
		f.streams["s"] = &StreamWriter{rawData: bufferedWriter{tmp: tmp}}
		_, err = f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.Error(t, err)
	}
	// Test writeToZip with io.Copy error on stream
	{
		f := NewFile()
		f.streams = make(map[string]*StreamWriter)
		sw := &StreamWriter{}
		sw.rawData.buf.WriteString("test data")
		f.streams["s"] = sw
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{
				createFunc: func(name string) (io.Writer, error) {
					if name == "s" {
						return &errWriter{err: errors.New("copy error")}, nil
					}
					return &bytes.Buffer{}, nil
				},
			}
		})
		_, err := f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "copy error")
	}
	// Test writeToZip returns a package part write error that is not the last part
	{
		f := NewFile()
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{
				createFunc: func(name string) (io.Writer, error) {
					if name == defaultXMLPathWorkbook {
						return &errWriter{err: errors.New("write part error")}, nil
					}
					return &bytes.Buffer{}, nil
				},
			}
		})
		_, err := f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "write part error")
	}
	// Test writeToZip returns a package part create error when temporary files follow
	{
		f := NewFile()
		tmp, err := os.CreateTemp("", "excelize-test-*")
		assert.NoError(t, err)
		assert.NoError(t, tmp.Close())
		f.tempFiles.Store("xl/worksheets/sheet2.xml", tempPart{path: tmp.Name()})
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{
				createFunc: func(name string) (io.Writer, error) {
					if name == defaultXMLPathWorkbook {
						return nil, errors.New("create part error")
					}
					return &bytes.Buffer{}, nil
				},
			}
		})
		_, err = f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "create part error")
		assert.NoError(t, os.Remove(tmp.Name()))
	}
	// Test writeToZip returns a temporary file write error that is not the last file
	{
		f := NewFile()
		for _, name := range []string{"xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"} {
			tmp, err := os.CreateTemp("", "excelize-test-*")
			assert.NoError(t, err)
			assert.NoError(t, tmp.Close())
			defer assert.NoError(t, os.Remove(tmp.Name()))

			f.tempFiles.Store(name, tempPart{path: tmp.Name()})
		}
		f.SetZipWriter(func(w io.Writer) ZipWriter {
			return &errZipWriter{
				createFunc: func(name string) (io.Writer, error) {
					if name == "xl/worksheets/sheet3.xml" {
						return &errWriter{err: errors.New("write temporary file error")}, nil
					}
					return &bytes.Buffer{}, nil
				},
			}
		})
		_, err := f.WriteTo(bufio.NewWriter(&bytes.Buffer{}))
		assert.EqualError(t, err, "write temporary file error")
	}
}

func TestWriteStreamsToZip(t *testing.T) {
	tmp, err := os.CreateTemp(t.TempDir(), "excelize-*")
	require.NoError(t, err)
	t.Cleanup(func() {
		assert.NoError(t, tmp.Close())
	})
	f := File{streams: map[string]*StreamWriter{
		"xl/worksheets/sheet1.xml": {rawData: bufferedWriter{tmp: tmp}},
	}}
	zw := &errZipWriter{
		createFunc: func(string) (io.Writer, error) {
			return &errWriter{readFromN: math.MaxUint32 + 1}, nil
		},
	}
	require.NoError(t, f.writeStreamsToZip(zw))
	assert.Equal(t, []string{"xl/worksheets/sheet1.xml"}, f.zip64Entries)
}

func TestWriteTempFilesToZip(t *testing.T) {
	const path = "xl/worksheets/sheet2.xml"
	tmp := filepath.Join(t.TempDir(), "sheet2.xml")
	require.NoError(t, os.WriteFile(tmp, []byte("test data"), 0o600))
	f := NewFile()
	f.tempFiles.Store(path, tempPart{path: tmp})
	t.Cleanup(func() {
		assert.NoError(t, f.Close())
	})
	zw := &errZipWriter{
		createFunc: func(string) (io.Writer, error) {
			return &errWriter{writeN: math.MaxUint32 + 1}, nil
		},
	}
	require.NoError(t, f.writeTempFilesToZip(zw, false))
	assert.Equal(t, []string{path}, f.zip64Entries)
}

func TestClose(t *testing.T) {
	f := NewFile()
	f.tempFiles.Store("/d/", tempPart{path: "/d/"})
	require.Error(t, f.Close())
}

func TestZip64(t *testing.T) {
	f := NewFile()
	_, err := f.NewSheet("Sheet2")
	assert.NoError(t, err)
	sw, err := f.NewStreamWriter("Sheet1")
	assert.NoError(t, err)
	for r := range 131 {
		rowData := make([]interface{}, 1000)
		for c := range 1000 {
			rowData[c] = strings.Repeat("c", TotalCellChars)
		}
		cell, err := CoordinatesToCellName(1, r+1)
		assert.NoError(t, err)
		assert.NoError(t, sw.SetRow(cell, rowData))
	}
	assert.NoError(t, sw.Flush())
	assert.NoError(t, f.SaveAs(filepath.Join("test", "TestZip64.xlsx")))
	assert.NoError(t, f.Close())

	// Test with filename length overflow
	f = NewFile()
	f.zip64Entries = append(f.zip64Entries, defaultXMLPathSharedStrings)
	buf := new(bytes.Buffer)
	buf.Write([]byte{0x50, 0x4b, 0x03, 0x04})
	buf.Write(make([]byte, 20))
	assert.NoError(t, f.writeZip64LFH(buf))

	// Test with file header less than the required 30 for the fixed header part
	f = NewFile()
	f.zip64Entries = append(f.zip64Entries, defaultXMLPathSharedStrings)
	buf.Reset()
	buf.Write([]byte{0x50, 0x4b, 0x03, 0x04})
	buf.Write(make([]byte, 22))
	assert.NoError(t, binary.Write(buf, binary.LittleEndian, uint16(10)))
	buf.Write(make([]byte, 2))
	buf.WriteString("test")
	assert.NoError(t, f.writeZip64LFH(buf))

	t.Run("for_save_zip64_with_in_memory_file_over_4GB", func(t *testing.T) {
		// Test save workbook in ZIP64 format with in memory file with size over 4GB.
		f := NewFile()
		f.Sheet.Delete("xl/worksheets/sheet1.xml")
		f.Pkg.Store("xl/worksheets/sheet1.xml", make([]byte, math.MaxUint32+1))
		_, err := f.WriteToBuffer()
		assert.NoError(t, err)
		assert.NoError(t, f.Close())
	})

	t.Run("for_save_zip64_with_in_temporary_file_over_4GB", func(t *testing.T) {
		// Test save workbook in ZIP64 format with temporary file with size over 4GB.
		if os.Getenv("GITHUB_ACTIONS") == "true" {
			t.Skip()
		}
		f := NewFile()
		f.Pkg.Delete("xl/worksheets/sheet1.xml")
		f.Sheet.Delete("xl/worksheets/sheet1.xml")
		tmp, err := os.CreateTemp(os.TempDir(), "excelize-")
		assert.NoError(t, err)
		assert.NoError(t, tmp.Truncate(math.MaxUint32+1))
		f.tempFiles.Store("xl/worksheets/sheet1.xml", tempPart{path: tmp.Name()})
		assert.NoError(t, tmp.Close())
		_, err = f.WriteToBuffer()
		assert.NoError(t, err)
		assert.NoError(t, f.Close())
	})
}

func TestRemoveTempFiles(t *testing.T) {
	tmp, err := os.CreateTemp("", "excelize-*")
	if err != nil {
		t.Fatal(err)
	}
	tmpName := tmp.Name()
	assert.NoError(t, tmp.Close())
	f := NewFile()
	// Fill the tempFiles map with non-existing files
	for i := range 1000 {
		f.tempFiles.Store(strconv.Itoa(i), tempPart{path: "/hopefully not existing"})
	}

	f.tempFiles.Store("existing", tempPart{path: tmpName})

	require.Error(t, f.Close())
	if _, err := os.Stat(tmpName); err == nil {
		t.Errorf("temp file %q still exist", tmpName)
		assert.NoError(t, os.Remove(tmpName))
	}
}

func workbookTempDir(t *testing.T) string {
	t.Helper()

	dir := t.TempDir()
	t.Cleanup(func() {
		entries, err := os.ReadDir(dir)
		require.NoError(t, err)
		require.Empty(t, entries)
	})

	return dir
}

func openTempWorkbook(t *testing.T) *File {
	t.Helper()

	data, err := os.ReadFile(filepath.Join("test", "Book1.xlsx"))
	require.NoError(t, err)

	before := sha256.Sum256(data)
	book, err := OpenBytes(data, Options{TmpDir: workbookTempDir(t), UnzipXMLSizeLimit: 1})
	require.NoError(t, err)
	require.Equal(t, before, sha256.Sum256(data))
	clear(data)
	require.NoError(t, book.SetDocProps(&DocProperties{Title: "updated"}))

	return book
}

func workbookParts(t *testing.T, data []byte) map[string][]byte {
	t.Helper()

	archive, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	require.NoError(t, err)

	parts := make(map[string][]byte, len(archive.File))
	for _, part := range archive.File {
		require.NotEqual(t, defaultTempFileSST, part.Name)
		require.NotContains(t, parts, part.Name)

		parts[part.Name], err = fs.ReadFile(archive, part.Name)
		require.NoError(t, err)
	}

	return parts
}

func TestWriteToBufferAndClose(t *testing.T) {
	t.Parallel()

	data, err := os.ReadFile(filepath.Join("test", "Book1.xlsx"))
	require.NoError(t, err)
	original := workbookParts(t, data)

	for _, test := range []struct {
		name         string
		want         string
		editsStrings bool
		prepare      func(*testing.T, *File)
	}{
		{name: "unchanged", want: "Monitor"},
		{name: "read", want: "Monitor", prepare: func(t *testing.T, book *File) {
			rows, err := book.GetRows("Sheet2")
			require.NoError(t, err)
			require.Equal(t, "Monitor", rows[0][0])
			require.NotNil(t, book.sharedStringTemp)
		}},
		{name: "edited", want: "edited", editsStrings: true, prepare: func(t *testing.T, book *File) {
			require.NoError(t, book.SetCellStr("Sheet2", "A1", "edited"))
		}},
		{name: "stream", want: "stream", prepare: func(t *testing.T, book *File) {
			stream, err := book.NewStreamWriter("Sheet2")
			require.NoError(t, err)
			require.NoError(t, stream.SetRow("A1", []any{"stream"}))
			require.NoError(t, stream.Flush())
			book.Pkg.Store("xl/worksheets/sheet2.xml", []byte("stale"))
		}},
	} {
		t.Run(test.name, func(t *testing.T) {
			t.Parallel()

			book := openTempWorkbook(t)
			book.Pkg.Store("z/report.xml", []byte("<report/>"))
			book.Pkg.Store("xl/zz"+strings.Repeat("x", 512), []byte("<extra/>"))

			if test.prepare != nil {
				test.prepare(t, book)
			}

			result, err := book.WriteToBufferAndClose()
			require.NoError(t, err)

			saved := workbookParts(t, result.Bytes())
			require.Contains(t, saved, "z/report.xml")
			require.True(t, bytes.HasPrefix(result.Bytes()[30:], []byte("xl/")))
			require.False(t, bytes.HasPrefix(result.Bytes()[30:], []byte("xl/zz")))

			for _, path := range []string{defaultXMLPathSheet, defaultXMLPathSharedStrings} {
				if path == defaultXMLPathSharedStrings && test.editsStrings {
					continue
				}

				require.Equal(t, original[path], saved[path])
				_, cached := book.Pkg.Load(path)
				require.False(t, cached, path)
			}

			checkSavedWorkbook(t, result, test.want)
		})
	}
}

func checkSavedWorkbook(t *testing.T, result *bytes.Buffer, want string) {
	t.Helper()

	book, err := OpenReader(result)
	require.NoError(t, err)

	defer func() { assert.NoError(t, book.Close()) }()

	props, err := book.GetDocProps()
	require.NoError(t, err)
	require.Equal(t, "updated", props.Title)

	value, err := book.GetCellValue("Sheet2", "A1")
	require.NoError(t, err)
	require.Equal(t, want, value)
}

func TestWriteToBufferKeepsCachedParts(t *testing.T) {
	t.Parallel()

	book := openTempWorkbook(t)
	_, err := book.GetRows("Sheet2")
	require.NoError(t, err)

	stringsPart, ok := book.tempFiles.Load(defaultXMLPathSharedStrings)
	require.True(t, ok)
	require.NotEmpty(t, book.readBytes(defaultXMLPathSharedStrings))
	require.NoError(t, os.Remove(stringsPart.(tempPart).path))

	first, err := book.WriteToBuffer()
	require.NoError(t, err)
	checkSavedWorkbook(t, first, "Monitor")

	sheet, ok := book.tempFiles.Load("xl/worksheets/sheet2.xml")
	require.True(t, ok)
	require.NoError(t, os.Remove(sheet.(tempPart).path))
	require.NoError(t, book.UngroupSheets())

	second, err := book.WriteToBufferAndClose()
	require.ErrorIs(t, err, os.ErrNotExist)
	require.NotNil(t, second)
	checkSavedWorkbook(t, second, "Monitor")
}

func TestWriteToBufferAndCloseErrors(t *testing.T) {
	t.Parallel()

	for _, test := range []struct {
		name   string
		path   string
		damage func(*testing.T, tempPart)
		want   error
	}{
		{name: "missing", path: defaultXMLPathSheet, want: os.ErrNotExist, damage: func(t *testing.T, part tempPart) {
			require.NoError(t, os.Remove(part.path))
		}},
		{name: "truncated", path: defaultXMLPathSharedStrings, want: io.ErrUnexpectedEOF, damage: func(t *testing.T, part tempPart) {
			require.NoError(t, os.Truncate(part.path, 1))
		}},
		{name: "grown", path: defaultXMLPathSheet, want: zip.ErrFormat, damage: func(t *testing.T, part tempPart) {
			require.NoError(t, os.Truncate(part.path, part.size+1024))

			var dst bytes.Buffer

			_, err := part.writeTo(&dst)
			require.ErrorIs(t, err, zip.ErrFormat)
			require.LessOrEqual(t, int64(dst.Len()), part.size+1)
		}},
		{name: "corrupt", path: defaultXMLPathSheet, want: zip.ErrChecksum, damage: func(t *testing.T, part tempPart) {
			require.NoError(t, os.WriteFile(part.path, make([]byte, part.size), 0o600))
		}},
	} {
		t.Run(test.name, func(t *testing.T) {
			t.Parallel()

			book := openTempWorkbook(t)
			entry, ok := book.tempFiles.Load(test.path)
			require.True(t, ok)
			test.damage(t, entry.(tempPart))

			result, err := book.WriteToBufferAndClose()
			require.ErrorIs(t, err, test.want)
			require.ErrorContains(t, err, test.path)
			require.Nil(t, result)
		})
	}
}

func TestWriteToBufferAndCloseShortWrite(t *testing.T) {
	t.Parallel()

	for _, part := range []string{defaultXMLPathWorkbook, defaultXMLPathSheet, defaultXMLPathSharedStrings} {
		t.Run(part, func(t *testing.T) {
			t.Parallel()

			book := openTempWorkbook(t)

			book.SetZipWriter(func(io.Writer) ZipWriter {
				return &errZipWriter{createFunc: func(name string) (io.Writer, error) {
					if name == part {
						return &errWriter{}, nil
					}

					return io.Discard, nil
				}}
			})

			result, err := book.WriteToBufferAndClose()
			require.ErrorIs(t, err, io.ErrShortWrite)
			require.Nil(t, result)
		})
	}
}

func TestWriteToBufferAndClosePanic(t *testing.T) {
	t.Parallel()

	book := openTempWorkbook(t)
	book.SetZipWriter(func(io.Writer) ZipWriter {
		panic("writer failed")
	})

	require.PanicsWithValue(t, "writer failed", func() {
		_, _ = book.WriteToBufferAndClose()
	})
}

func TestWriteToBufferAndCloseShrunkArchive(t *testing.T) {
	t.Parallel()

	book := NewFile()
	book.zipSizeHint = 1 << 20
	saved, err := book.WriteToBufferAndClose()
	require.NoError(t, err)
	require.Less(t, saved.Cap(), 2*saved.Len())
}

func TestRecordZip64Entry(t *testing.T) {
	t.Parallel()

	book := NewFile()
	book.recordZip64Entry("below", math.MaxUint32-1)
	book.recordZip64Entry("exact", math.MaxUint32)
	book.recordZip64Entry("above", math.MaxUint32+1)
	require.Equal(t, []string{"exact", "above"}, book.zip64Entries)

	_, err := book.WriteToBufferAndClose()
	require.NoError(t, err)
	require.Empty(t, book.zip64Entries)
}
