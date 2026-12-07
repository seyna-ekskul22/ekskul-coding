'========================================================================================
' SMARTABSENT - APLIKASI PENCATATAN KEHADIRAN
'========================================================================================
'Nama	:Seyna Pasang
'Kelas	:XII-1
'Tanggal:Kamis 15 Oktober 2026
'========================================================================================

Option Explicit

Dim namaSiswa
Dim tanggal
Dim pilihan
Dim status
Dim catatan
Dim idx
Dim baru 
Dim total
Dim k  

Dim daftarSiswa
Dim hadir(), izin(), sakit(), alpa() 

'========================================================================================
'Daftar Siswa Kelas XII-1
'========================================================================================
daftarSiswa = Array( _ 
"ADFRYANTI PAWARRANGAN", _ 
"AGNES TANDI SOSANG", _ 
"AMELSYA EMANUELA", _ 
"ANDIKA ILHAM PUTRA PRATAMA YUNUS", _ 
"ARNES GEOVANI TAULA'BI", _ 
"AUREL PUTRI JESSICA", _ 
"ESRA RIA SIRUMBA", _ 
"FIANKA VANESA BEDDU SYAM", _ 
"FRANSISKA AGE", _ 
"GRACYA NATALIA PAYUNG", _ 
"GUSTI AGUNG", _ 
"INTAN", _ 
"IRENSYA TASIK", _ 
"IRIANTI TIARA", _ 
"JEPRI", _ 
"JULITA GITA ARRUAN", _ 
"KIFLI PATABANG BUNGA'", _ 
"LARASSATI", _ 
"MUHAMMAD AL FAHRI", _ 
"NATALIA", _ 
"SELPI TE'DANGAN", _ 
"SEPRIDA SHELIA LITTA", _ 
"SEYNA PASANG", _ 
"SHELA RANDE LANGI'", _ 
"SRY AULIA SYAFANA", _ 
"TIARA EKA PRATIWI", _ 
"YALTIN ALTIN JULSIN", _ 
"YOHANI RATU LA'BI", _ 
"YULASTRI PINGKAN PATANDUNG")

'========================================================================================
'NILAI AWAL
'========================================================================================
 
 ReDim hadir(UBound(daftarSiswa))
 ReDim izin(UBound(daftarSiswa))
 ReDim sakit(UBound(daftarSiswa))
 ReDim alpa(UBound(daftarSiswa))
  
 for k = 0 To UBound(daftarSiswa)
 hadir(k) = 0
 izin(k) = 0
 sakit(k) = 0 
 alpa (k) = 0
Next
 
'Mengambil tanggal komputer secara otomatis
 tanggal = Date

'========================================================================================
'PILIH SISWA PERTAMA
'========================================================================================
idx = PilihSiswa()
If idx = -1 Then
MsgBox "Tidak ada siswa dipilih.", vbExclamation, "SMARTABSENT"
WScript.Quit
End If

'========================================================================================
'MENU UTAMA
'========================================================================================
Do 
namaSiswa = daftarSiswa(idx)
total = hadir(idx) + izin(idx) + sakit(idx) + alpa(idx) 

pilihan = InputBox(" SMATERABSENT " & vbCrLf & vbCrLf & _
"Nama		: " & namaSiswa & vbCrLf & _ 
"Tanggal		: " & tanggal & vbCrLf & _ 
"Total catatan	: " & total & vbCrLf & vbCrLf & _
"______________________________________________________________" & vbCrLf & _ 
"1. Catatan Kehadiran" & vbCrLf & _ 
"2. Lihat Rekap Kehadiran" & vbCrLf & _ 
"3. Ganti Siswa" & vbCrLf & _ 
"4. Cara Penggunaan" & vbCrLf & _ 
"5. Keluar" & vbCrLf & _ 
"6. Matikan Komputer" & vbCrLf & vbCrLf & _ 
"______________________________________________________________" & vbCrLf & _ 
"Masukkan pilihan:", "MENU UTAMA")
 
Select Case pilihan

Case "1"
CatatanKehadiran

Case "2"
LihatRekap

Case "3"
baru = PilihSiswa()
If baru <> -1 Then idx = baru 

Case "4"
CaraPenggunaan

Case "5"
MsgBox "Sampai Jumpa!", vbInformation, "Selesai"

Case "6"
MatikanKomputer

Case Else
If pilihan <> "" Then
MsgBox "Pilihan tidak tersedia.", vbExclamation, "Peringatan"
End If
End Select
Loop While pilihan <> "6" And Pilihan <> ""

'========================================================================================
'FUNGSI PILIHAN SISWA DARI Daftar
'========================================================================================
Function PilihSiswa()
Dim i, daftar, masukan, nomor
PilihSiswa = -1

daftar = ""
For i = 0 To UBound(daftarSiswa)
daftar = daftar & (i + 1) & ". " & daftarSiswa(i) & vbCrLf
Next

Do 
masukan = InputBox("  PILIH SISWA  " & vbCrLf & vbCrLf & _ 
daftar & vbCrLf & _ 
"Masukkan nomor siswa:", "DAFTAR SISWA")

If masukan = "" Then Exit Function

IF IsNumeric(masukan) Then
nomor = Cint(masukan)
PilihSiswa = nomor - 1
Exit Function
End If

MsgBox "Nomor siswa tidak valid.", vbExclamation, "Peringatan"
Loop
End Function

'========================================================================================
'SUB PROGRAM CATATAN KEHADRAN
'========================================================================================

Sub CatatanKehadiran()
status = InputBox(" CATAT KEHADIRAN " & vbCrLf & vbCrLf & _ 
"Nama	: " & namaSiswa & vbCrLf & _ 
"Tanggal: " & tanggal & vbCrLf & vbCrLf & _ 
"1. Hadir" & vbCrLf & _ 
"2. Izin" & vbCrLf & _ 
"3. Sakit" & vbCrLf & _ 
"4. Alpa" & vbCrLf & _ 
"Masukkan nomor status:", _
"STATUS KEHADIRAN")

Select Case status

Case "1"
hadir(idx) = hadir(idx) + 1
catatan = "Hadir"

Case "2"
izin(idx) = izin(idx) + 1
catatan = "Izin"

Case "3"
sakit(idx) = sakit(idx) + 1
catatan = "Sakit"

Case "4"
alpa(idx) = alpa(idx) + 1
catatan = "Alpa"

Case ""
Exit Sub

Case Else 
MsgBox "Status tidak valid!", vbExclamation, "Peringatan"
Exit Sub
End Select

MsgBox "Kehadiran berhadil dicatat!" & vbCrLf & vbCrLf & _ 
"Nama	: " & namaSiswa & vbCrLf & _ 
"Tanggal: " & tanggal & vbCrLf & _ 
"status	: " & catatan, vbInformation, "Berhasil"
End Sub

'========================================================================================
'SUB PROGRAM REKAP KEHADIRAN
'========================================================================================

Sub LihatRekap()
Dim i, isi, mulai,selesai, bagian

MsgBox "  REKAP SISWA TERPILIH  " & vbCrLf & vbCrLf & _ 
"Nama : " & namaSiswa & vbCrLf & _ 
"Tanggal : " & tanggal & vbCrLf & _  
"______________________________________________________________" & vbCrLf & _ 
"Hadir	: " & hadir(idx) &" kali" & vbCrLf & _ 
"Izin	: " & izin(idx) &" kali" & vbCrLf & _ 
"Sakit	: " & sakit(idx) &" kali" & vbCrLf & _ 
"Alpa	: " & alpa(idx) &" kali" & vbCrLf & _ 
"______________________________________________________________" & vbCrLf & _ 
"REKAP SEMUA SISWA (H / I / S / A)" & vbCrLf 

mulai = 0
bagian = 1 
DO While mulai <= UBound(daftarSiswa)
selesai = mulai + 14
If selesai > UBound(daftarSiswa) Then selesai = UBound(daftarSiswa)

isi = "(H / I / S / A)" & vbCrLf & vbCrLf 
For i = mulai To Selesai
isi = isi & (i + 1) &". " & daftarSiswa(i) &" : "& _ 
hadir(i) &" / "& izin(i) &" / "& sakit(i) &" / "& alpa(i) & vbCrLf 
Next 

MsgBox isi, vbInformation, " Rekap Semua Siswa - Bagian  " & bagian 
mulai = selesai + 1
bagian = bagian + 1
loop 
End Sub

'========================================================================================
'SUB PROGRAM CARA Penggunaan
'========================================================================================
Sub CaraPenggunaan()
MsgBox "  CARA PENGGUNAAN  " & vbCrLf & vbCrLf & _ 
"1. Saat aplikasi dibuka, pilih siswa dari daftar" & vbCrLf & _ 
"   dengan memasukkan nomornya." & vbCrLf & vbCrLf & _ 
"2. Pilih menu 1 untuk mencatat kehadiran." & vbCrLf & _ 
"3. Pilih menu 2 untuk melihat rekap." & vbCrLf & _ 
"4. Pilih menu 3 untuk ganti siswa." & vbCrLf & _ 
"5. Pilih menu 4 untuk melihat cara penggunaan." & vbCrLf & _ 
"6. Pilih menu 5 untuk keluar dari aplikasi" & vbCrLf & _ 
"  (menu ini bukan untuk mematikan komputer)." & vbCrLf & vbCrLf & _  
"7. Pilih menu 6 untuk mematikan komputer." & vbCrLf & vbCrLf & _ 
"   Data hilang saat program ditutup.", _ 
  vbInformation, "Cara Penggunaan"
End Sub 

'========================================================================================
'Mematikan komputer, dengan komfirmasi dulu supaya tidak sengaja
'========================================================================================
Sub MatikanKomputer()
Dim jawaban
jawaban = MsgBox("Yakin ingin mematikan komputer sekarang?", vbYesNo + vbQuestion, "Konfirmasi")
If jawaban = vbYes Then
Dim Shell
Set shell = Createobject("WScript.Shell")
shell.Run "shutdown /s /t 5", 0, True
MsgBox "Komputer akan mati dalam 5 detik.", vbInformation, "Mematikan..."
Else 
MsgBox "Dibatalkan.", vbInformation, "Batal"
End If
End Sub 
