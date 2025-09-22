"use client"

import { useState, useCallback, useEffect } from 'react'
import { useDropzone } from 'react-dropzone'
import * as XLSX from 'xlsx'
import { Button } from '@/components/ui/button'
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from '@/components/ui/card'
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from '@/components/ui/table'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { Upload, FileText, AlertCircle, CheckCircle, X, Settings, Plus, Trash2 } from 'lucide-react'
import { Badge } from '@/components/ui/badge'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'

interface FieldConfig {
  id: string
  displayName: string
  excelColumn: string
}

interface ExcelData {
  [key: string]: string
}

export default function Home() {
  const [data, setData] = useState<ExcelData[]>([])
  const [fileName, setFileName] = useState<string>('')
  const [error, setError] = useState<string>('')
  const [isLoading, setIsLoading] = useState<boolean>(false)
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null)
  const [sheetNames, setSheetNames] = useState<string[]>([])
  const [selectedSheet, setSelectedSheet] = useState<string>('')
  const [showSheetSelector, setShowSheetSelector] = useState<boolean>(false)
  const [showFieldConfig, setShowFieldConfig] = useState<boolean>(false)
  
  // Field configuration state
  const [fieldConfigs, setFieldConfigs] = useState<FieldConfig[]>([
    { id: '1', displayName: 'NIK', excelColumn: 'NIK, Employee_ID, EMP_ID, ID_Karyawan' },
    { id: '2', displayName: 'Name', excelColumn: 'Name, Nama, Full_Name, Nama_Lengkap, Employee_Name' },
    { id: '3', displayName: 'Team', excelColumn: 'Team, Team_Name, Department, Departemen, Division, Divisi' },
    { id: '4', displayName: 'Status', excelColumn: 'Status, Employee_Status, Work_Status, Status_Kerja' }
  ])

  // Load field configuration from localStorage on component mount
  useEffect(() => {
    const savedConfig = localStorage.getItem('excelFieldConfig')
    if (savedConfig) {
      try {
        const parsedConfig = JSON.parse(savedConfig)
        setFieldConfigs(parsedConfig)
      } catch (error) {
        console.error('Error loading field config from localStorage:', error)
      }
    }
  }, [])

  // Save field configuration to localStorage whenever it changes
  useEffect(() => {
    localStorage.setItem('excelFieldConfig', JSON.stringify(fieldConfigs))
  }, [fieldConfigs])

  const addFieldConfig = () => {
    const newId = (Math.max(...fieldConfigs.map(f => parseInt(f.id))) + 1).toString()
    setFieldConfigs([...fieldConfigs, { 
      id: newId, 
      displayName: '', 
      excelColumn: '' 
    }])
  }

  const removeFieldConfig = (id: string) => {
    setFieldConfigs(fieldConfigs.filter(f => f.id !== id))
  }

  const updateFieldConfig = (id: string, field: 'displayName' | 'excelColumn', value: string) => {
    setFieldConfigs(fieldConfigs.map(f => 
      f.id === id ? { ...f, [field]: value } : f
    ))
  }

  const handleFileUpload = useCallback((file: File) => {
    setIsLoading(true)
    setError('')
    setData([])
    setShowSheetSelector(false)

    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const arrayBuffer = e.target?.result as ArrayBuffer
        
        // Read the workbook using SheetJS
        const wb = XLSX.read(arrayBuffer, { type: 'array' })
        
        setWorkbook(wb)
        setSheetNames(wb.SheetNames)
        setFileName(file.name)
        setShowSheetSelector(true)
        setIsLoading(false)
        
      } catch (err) {
        console.error('Error reading file:', err)
        setError('Gagal membaca file Excel. Pastikan file dalam format yang benar.')
        setIsLoading(false)
      }
    }

    reader.onerror = () => {
      setError('Gagal membaca file')
      setIsLoading(false)
    }

    reader.readAsArrayBuffer(file)
  }, [])

  const processSelectedSheet = useCallback((sheetName: string) => {
    if (!workbook) return

    // Clear data immediately and show loading
    setData([])
    setError('')
    setIsLoading(true)

    // Add a small delay to show loading state clearly
    setTimeout(() => {
      try {
        const worksheet = workbook.Sheets[sheetName]
        
        // Convert to JSON with header row
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][]
        
        if (jsonData.length === 0) {
          setError('Sheet kosong atau tidak dapat dibaca')
          setIsLoading(false)
          return
        }

        // Find columns based on field configuration
        const columnMapping: { [key: string]: number } = {}
        let headerRow = -1

        console.log('=== DEBUG: Field Configurations ===')
        fieldConfigs.forEach(config => {
          console.log(`Field ${config.displayName}: "${config.excelColumn}"`)
        })

        // Search for headers in first 10 rows
        for (let row = 0; row < Math.min(10, jsonData.length); row++) {
          const rowData = jsonData[row]
          if (!rowData) continue

          console.log(`=== DEBUG: Row ${row} ===`)
          console.log('Row data:', rowData)

          for (let col = 0; col < rowData.length; col++) {
            const cellValue = String(rowData[col] || '').toLowerCase().trim()
            console.log(`Cell [${row}][${col}]: "${cellValue}"`)
            
            // Check against each field configuration
            fieldConfigs.forEach(config => {
              if (config.excelColumn && !columnMapping[config.id]) {
                const configColumns = config.excelColumn.toLowerCase().split(',').map(c => c.trim())
                console.log(`Checking field ${config.displayName} with variations:`, configColumns)
                
                // Check for exact match or partial match (contains)
                // Skip empty cells to avoid false positives
                if (!cellValue.trim()) {
                  console.log(`  - Skipping empty cell`)
                  return false
                }
                
                const isMatch = configColumns.some(configCol => {
                  const exactMatch = cellValue === configCol
                  
                  console.log(`  - "${cellValue}" vs "${configCol}": exact=${exactMatch}`)
                  
                  return exactMatch
                })
                
                if (isMatch) {
                  console.log(`✓ MATCH FOUND: ${config.displayName} at column ${col}`)
                  columnMapping[config.id] = col
                  headerRow = row
                }
              }
            })
          }

          // If we found all configured columns, break
          const foundColumns = Object.keys(columnMapping).length
          const requiredColumns = fieldConfigs.filter(c => c.excelColumn.trim()).length
          console.log(`Found ${foundColumns}/${requiredColumns} columns`)
          if (foundColumns === requiredColumns) {
            break
          }
        }

        console.log('=== DEBUG: Final Column Mapping ===')
        console.log('Column mapping:', columnMapping)
        console.log('Header row:', headerRow)

        // Check if required columns are found
        const missingColumns = fieldConfigs
          .filter(config => config.excelColumn.trim() && !columnMapping[config.id])
          .map(config => config.displayName)

        if (missingColumns.length > 0) {
          setError(`Kolom berikut tidak ditemukan: ${missingColumns.join(', ')}. Pastikan file Excel memiliki header yang sesuai dengan konfigurasi field.`)
          setIsLoading(false)
          return
        }

        // Extract data starting from the row after headers
        const extractedData: ExcelData[] = []
        
        for (let row = headerRow + 1; row < jsonData.length; row++) {
          const rowData = jsonData[row]
          if (!rowData) continue

          const dataRow: ExcelData = {}
          let hasData = false

          fieldConfigs.forEach(config => {
            if (config.excelColumn.trim() && columnMapping[config.id] !== undefined) {
              const value = String(rowData[columnMapping[config.id]] || '').trim()
              dataRow[config.displayName] = value
              if (value) hasData = true
            }
          })

          // Only add rows that have at least some data
          if (hasData) {
            extractedData.push(dataRow)
          }
        }

        if (extractedData.length === 0) {
          setError('Tidak ada data yang valid ditemukan dalam sheet ini.')
          setIsLoading(false)
          return
        }

        setData(extractedData)
        setIsLoading(false)

      } catch (err) {
        console.error('Error processing sheet:', err)
        setError('Gagal memproses sheet Excel.')
        setIsLoading(false)
      }
    }, 300) // 300ms delay to show loading state clearly
  }, [workbook, fieldConfigs])

  const onDrop = useCallback((acceptedFiles: File[]) => {
    const file = acceptedFiles[0]
    if (file) {
      handleFileUpload(file)
    }
  }, [handleFileUpload])

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
      'application/vnd.ms-excel': ['.xls']
    },
    multiple: false
  })

  const clearData = () => {
    setData([])
    setFileName('')
    setError('')
    setWorkbook(null)
    setSheetNames([])
    setSelectedSheet('')
    setShowSheetSelector(false)
  }

  const downloadSampleFile = () => {
    // Create sample data
    const sampleData = [
      ['NIK', 'Name', 'Team', 'Status'],
      ['12345', 'John Doe', 'Development', 'Active'],
      ['67890', 'Jane Smith', 'Marketing', 'Inactive'],
      ['11111', 'Bob Johnson', 'Sales', 'Active']
    ]

    // Create workbook and worksheet
    const wb = XLSX.utils.book_new()
    const ws = XLSX.utils.aoa_to_sheet(sampleData)
    
    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, 'Sample')
    
    // Save file
    XLSX.writeFile(wb, 'sample-excel-file.xlsx')
  }

  const getStatusColor = (status: string) => {
    const normalizedStatus = status.toLowerCase()
    switch (normalizedStatus) {
      case 'active':
      case 'aktif':
      case 'billable':
        return 'bg-green-100 text-green-800 hover:bg-green-200'
      case 'inactive':
      case 'tidak aktif':
      case 'non billable':
        return 'bg-red-100 text-red-800 hover:bg-red-200'
      case 'pending':
      case 'menunggu':
      case 'support':
        return 'bg-yellow-100 text-yellow-800 hover:bg-yellow-200'
      case 'trainee':
        return 'bg-blue-100 text-blue-800 hover:bg-blue-200'
      default:
        return 'bg-gray-100 text-gray-800 hover:bg-gray-200'
    }
  }

  return (
    <div className="container mx-auto p-6 max-w-6xl">
      <div className="mb-8">
        <h1 className="text-3xl font-bold text-gray-900 mb-2">Excel Reader</h1>
        <p className="text-gray-600">Upload file Excel untuk mengekstrak data</p>
      </div>

      {/* Field Configuration */}
      <Card className="mb-6">
        <CardHeader>
          <CardTitle className="flex items-center gap-2">
            <Settings className="h-5 w-5" />
            Konfigurasi Field
            <Button
              onClick={() => setShowFieldConfig(!showFieldConfig)}
              variant="ghost"
              size="sm"
            >
              {showFieldConfig ? 'Sembunyikan' : 'Tampilkan'}
            </Button>
          </CardTitle>
          <CardDescription>
            Tentukan field apa saja yang ingin dicari dan diinclude dari file Excel. Konfigurasi akan tersimpan otomatis.
          </CardDescription>
        </CardHeader>
        {showFieldConfig && (
          <CardContent>
            <div className="space-y-4">
              {fieldConfigs.map((config, index) => (
                <div key={config.id} className="flex items-start gap-4 p-4 border rounded-lg">
                  <div className="flex-1 space-y-2">
                    <Label htmlFor={`display-${config.id}`} className="text-sm font-medium">
                      Nama Tampilan
                    </Label>
                    <Input
                      id={`display-${config.id}`}
                      value={config.displayName}
                      onChange={(e) => updateFieldConfig(config.id, 'displayName', e.target.value)}
                      placeholder="Contoh: NIK, Name/Nama"
                    />
                  </div>
                  <div className="flex-1 space-y-2">
                    <Label htmlFor={`column-${config.id}`} className="text-sm font-medium">
                      Nama Kolom Excel (Variasi)
                    </Label>
                    <Input
                      id={`column-${config.id}`}
                      value={config.excelColumn}
                      onChange={(e) => updateFieldConfig(config.id, 'excelColumn', e.target.value)}
                      placeholder="Contoh: Name, Nama, Full_Name, Employee_Name (pisahkan dengan koma)"
                    />
                    <p className="text-xs text-gray-500 mt-1">
                      Masukkan semua kemungkinan nama kolom yang dipisahkan dengan tanda koma (,)
                    </p>
                  </div>
                  <div className="flex items-start pt-6">
                    <Button
                      onClick={() => removeFieldConfig(config.id)}
                      variant="outline"
                      size="sm"
                      className="text-red-600 hover:text-red-700"
                      disabled={fieldConfigs.length <= 1}
                    >
                      <Trash2 className="h-4 w-4" />
                    </Button>
                  </div>
                </div>
              ))}
              <Button
                onClick={addFieldConfig}
                variant="outline"
                size="sm"
                className="w-full"
              >
                <Plus className="h-4 w-4 mr-2" />
                Tambah Field
              </Button>
            </div>
          </CardContent>
        )}
      </Card>

      {/* File Upload Area */}
      <Card className="mb-6">
        <CardHeader>
          <CardTitle className="flex items-center gap-2">
            <Upload className="h-5 w-5" />
            Upload File Excel
          </CardTitle>
          <CardDescription>
            Drag & drop file Excel atau klik untuk browse. Konfigurasi field akan menentukan kolom mana yang dicari.
          </CardDescription>
        </CardHeader>
        <CardContent>
          <div
            {...getRootProps()}
            className={`border-2 border-dashed rounded-lg p-8 text-center cursor-pointer transition-colors ${
              isDragActive
                ? 'border-blue-400 bg-blue-50'
                : 'border-gray-300 hover:border-gray-400'
            }`}
          >
            <input {...getInputProps()} />
            <FileText className="mx-auto h-12 w-12 text-gray-400 mb-4" />
            {isDragActive ? (
              <p className="text-blue-600">Drop file Excel di sini...</p>
            ) : (
              <div>
                <p className="text-gray-600 mb-2">
                  Drag & drop file Excel di sini, atau klik untuk memilih file
                </p>
                <p className="text-sm text-gray-500">
                  Mendukung format .xlsx dan .xls
                </p>
              </div>
            )}
          </div>

          <div className="mt-4 flex justify-between items-center">
            <Button
              onClick={downloadSampleFile}
              variant="outline"
              size="sm"
            >
              Download Sample File
            </Button>
            {fileName && (
              <Button
                onClick={clearData}
                variant="outline"
                size="sm"
                className="text-red-600 hover:text-red-700"
              >
                <X className="h-4 w-4 mr-1" />
                Clear
              </Button>
            )}
          </div>
        </CardContent>
      </Card>

      {/* Sheet Selection */}
       {showSheetSelector && sheetNames.length > 0 && (
         <Card className="mb-6">
           <CardHeader>
             <CardTitle>Pilih Sheet</CardTitle>
             <CardDescription>
               File Excel memiliki {sheetNames.length} sheet. {data.length > 0 ? `Sheet aktif: "${selectedSheet}"` : 'Pilih sheet yang ingin diproses.'}
             </CardDescription>
           </CardHeader>
           <CardContent>
             <div className="flex items-center gap-4">
               <Select value={selectedSheet} onValueChange={setSelectedSheet}>
                 <SelectTrigger className="w-64">
                   <SelectValue placeholder="Pilih sheet..." />
                 </SelectTrigger>
                 <SelectContent>
                   {sheetNames.map((sheetName) => (
                     <SelectItem key={sheetName} value={sheetName}>
                       {sheetName}
                     </SelectItem>
                   ))}
                 </SelectContent>
               </Select>
               <Button 
                 onClick={() => processSelectedSheet(selectedSheet)}
                 disabled={!selectedSheet || isLoading}
               >
                 {isLoading ? 'Memproses...' : data.length > 0 ? 'Ganti Sheet' : 'Proses Sheet'}
               </Button>
             </div>
           </CardContent>
         </Card>
       )}

      {/* Loading State */}
      {isLoading && (
        <Card className="mb-6">
          <CardContent className="pt-6">
            <div className="flex items-center justify-center">
              <div className="animate-spin rounded-full h-8 w-8 border-b-2 border-blue-600"></div>
              <span className="ml-2 text-gray-600">Memproses file Excel...</span>
            </div>
          </CardContent>
        </Card>
      )}

      {/* Error Alert */}
      {error && (
        <Alert className="mb-6 border-red-200 bg-red-50">
          <AlertCircle className="h-4 w-4 text-red-600" />
          <AlertDescription className="text-red-800">
            {error}
          </AlertDescription>
        </Alert>
      )}

      {/* Success Alert */}
      {data.length > 0 && (
        <Alert className="mb-6 border-green-200 bg-green-50">
          <CheckCircle className="h-4 w-4 text-green-600" />
          <AlertDescription className="text-green-800">
            Berhasil memproses {data.length} baris data dari file "{fileName}"
          </AlertDescription>
        </Alert>
      )}

      {/* Data Table */}
      {data.length > 0 && (
        <Card>
          <CardHeader>
            <CardTitle>Data Excel</CardTitle>
            <CardDescription>
              Menampilkan {data.length} baris data yang berhasil diekstrak
            </CardDescription>
          </CardHeader>
          <CardContent>
            <div className="rounded-md border">
              <Table>
                <TableHeader>
                  <TableRow>
                    {fieldConfigs
                      .filter(config => config.excelColumn.trim())
                      .map(config => (
                        <TableHead key={config.id}>{config.displayName}</TableHead>
                      ))
                    }
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {data.map((row, index) => (
                    <TableRow key={index}>
                      {fieldConfigs
                        .filter(config => config.excelColumn.trim())
                        .map(config => (
                          <TableCell key={config.id} className={config.displayName === 'NIK' ? 'font-medium' : ''}>
                            {config.displayName.toLowerCase().includes('status') ? (
                              <Badge className={getStatusColor(row[config.displayName] || '')}>
                                {row[config.displayName] || ''}
                              </Badge>
                            ) : (
                              row[config.displayName] || ''
                            )}
                          </TableCell>
                        ))
                      }
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            </div>
          </CardContent>
        </Card>
      )}
    </div>
  )
}