'==========================================================
' SMARTABSENT - APLIKASI PENCATATAN KEHADIRAN
'==========================================================
' Nama    : Seyna Pasang
' Kelas   : XII-1
' Sekolah : SMAN 2 Makale
' Tanggal : Senin 07 Desember 2026
'==========================================================

Option Explicit

Dim namaSiswa, tanggal, pilihan, status, catatan
Dim idx, total, kelasAktif
Dim daftarKelas, daftarSiswa
Dim dHadir, dIzin, dSakit, dAlpa
Dim garis, garisTipis

garis = String(36, "=")
garisTipis = String(36, "-")

'==========================================================
' DAFTAR KELAS
'==========================================================
daftarKelas = Array("XII-1", "XII-2", "XII-3")

'==========================================================
' NILAI AWAL
'==========================================================
Set dHadir = CreateObject("Scripting.Dictionary")
Set dIzin = CreateObject("Scripting.Dictionary")
Set dSakit = CreateObject("Scripting.Dictionary")
Set dAlpa = CreateObject("Scripting.Dictionary")

'Mengambil tanggal komputer secara otomatis
tanggal = FormatDateTime(Date, vbLongDate)

'==========================================================
' PILIH KELAS DAN SISWA PERTAMA
'==========================================================
kelasAktif = PilihKelas()
If kelasAktif = "" Then
    MsgBox "Tidak ada kelas dipilih.", vbExclamation, "SMARTABSENT"
    WScript.Quit
End If

daftarSiswa = AmbilDaftarSiswa(kelasAktif)

idx = PilihSiswa()
If idx = -1 Then
    MsgBox "Tidak ada siswa dipilih.", vbExclamation, "SMARTABSENT"
    WScript.Quit
End If

'==========================================================
' MENU UTAMA
'==========================================================
Do
    namaSiswa = daftarSiswa(idx)
    total = Ambil(dHadir, KunciSiswa(idx)) + Ambil(dIzin, KunciSiswa(idx)) + _
            Ambil(dSakit, KunciSiswa(idx)) + Ambil(dAlpa, KunciSiswa(idx))

    pilihan = InputBox( _
        garis & vbCrLf & _
        "            S M A R T A B S E N T" & vbCrLf & _
        "     Aplikasi Pencatatan Kehadiran" & vbCrLf & _
        garis & vbCrLf & _
        " Kelas     : " & kelasAktif & vbCrLf & _
        " Nama      : " & namaSiswa & vbCrLf & _
        " Tanggal   : " & tanggal & vbCrLf & _
        " Total catatan : " & total & vbCrLf & _
        garisTipis & vbCrLf & _
        " 1  Catatan Kehadiran" & vbCrLf & _
        " 2  Lihat Rekap Kehadiran" & vbCrLf & _
        " 3  Ganti Kelas / Siswa" & vbCrLf & _
        " 4  Cara Penggunaan" & vbCrLf & _
        " 5  Tentang Pembuat" & vbCrLf & _
        " 6  Keluar" & vbCrLf & _
        " 7  Matikan Komputer" & vbCrLf & _
        garisTipis & vbCrLf & _
        "Masukkan nomor menu (1-7):", _
        "MENU UTAMA - SMARTABSENT")

    Select Case pilihan

        Case "1"
            CatatanKehadiran

        Case "2"
            LihatRekap

        Case "3"
            GantiSiswa

        Case "4"
            CaraPenggunaan

        Case "5"
            TentangPembuat

        Case "6"
            MsgBox "Terima kasih sudah memakai SMARTABSENT." & vbCrLf & "Sampai jumpa!", _
                   vbInformation, "Selesai"

        Case "7"
            MatikanKomputer

        Case Else
            If pilihan <> "" Then
                MsgBox "Pilihan tidak tersedia. Masukkan angka 1 sampai 7.", _
                       vbExclamation, "Peringatan"
            End If

    End Select

Loop While pilihan <> "6" And pilihan <> ""

'==========================================================
' FUNGSI BANTU DATA (DICTIONARY)
'==========================================================
Function KunciSiswa(nomorIdx)
    KunciSiswa = kelasAktif & "|" & daftarSiswa(nomorIdx)
End Function

Function Ambil(kamus, kunci)
    If kamus.Exists(kunci) Then
        Ambil = kamus(kunci)
    Else
        Ambil = 0
    End If
End Function

Sub Tambah(kamus, kunci)
    kamus(kunci) = Ambil(kamus, kunci) + 1
End Sub

'==========================================================
' DAFTAR SISWA PER KELAS
'==========================================================
Function AmbilDaftarSiswa(kelas)
    Select Case kelas

        Case "XII-1"
            AmbilDaftarSiswa = Array( _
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

        Case "XII-2"
            AmbilDaftarSiswa = Array( _
                "AFGAN FERDINAN ALLO LAYUK", _
				"ALAN SIRENDEN", _
				"ANDINI CECILIA MANGOPO", _
				"CRISYANZEN PITHER", _ 
				"EBEN SAE", _ 
				"ELVIRA SAMPE KUPANG", _ 
				"JUMITA LAMBE' LOSONG", _ 
				"KRISMAYANTI JELITA", _ 
				"LORENCIA LINGGI ALLO", _ 
				"MELVIN LALAN", _ 
				"MEYLIN JONASTASYA", _ 
				"MUHAMMAD ZIDAN IRWANSYA", _ 
				"NELSANTO SAMBO LANGI'", _ 
				"NENSI MELDIANA MANGALI", _ 
				"PERTIWI MISALANGI'", _
				"RAIHAN RIZQI PRATAMA", _ 
				"RASTIANA SESA", _ 
				"RICHARD ALFANDY MANGELO", _ 
				"SALPRINA ELSA", _
				"SHOFIYAHWATI LOMO SANGLISE", _
				"SHIREN LOLOALLO", _ 
				"SURYA VALENTINO BATARA", _
				"TASYA LAEN TOLAYUK", _
                "WAHYU RANTE KALUNDU")

        Case "XII-3"
            AmbilDaftarSiswa = Array( _
                "AGATA PUTRI BARANDANG", _
				"AGUSTINA JELITA MANGELO", _
				"ALDHIMANGNGA", _
				"ALFRIDA AGUS", _
				"ANGGI SALULILING", _
				"BIOLA SINTA", _
				"CHELSYAH OLIVIANA LANGI'", _
				"ENJEL KARIMBA", _
				"FEBIOLA DWI SAPUTRI", _
				"GITA MEDA NATALIA", _
				"IMEL KORI", _
				"IRMA KALUA'", _
				"JESLIN MARTHINUS", _
				"JESSICA TRINATALIA DELO'", _
				"KIRANA CLAUDY VANEZA", _
				"MEIKE MAYA TAULA'BI'", _
				"MELZY PIKABER LINGGI", _
				"MILA BIU'", _
				"MUHAMMAD AL-FARISY M.", _
				"MUHAMMAD FAREL ARIESTAS S.", _
				"MUHAMMAD NURHIDAYAT", _
				"NIKITA BANNE", _
				"PERA LAI' REMBON", _
				"RAHEL MANDASSANG", _
				"RISTA PALANGI", _
				"SARA BUA'LANGI", _
				"SARCE PASIMIN", _
				"SEROTINDRI OCTAPIA ETTONG", _
				"TASYA DUMA'", _
				"WINDA SARI KULLIN", _
                "YUNETRI RUNDE BARAPADANG")

        Case Else
            AmbilDaftarSiswa = Array("(belum ada data)")

    End Select
End Function

'==========================================================
' FUNGSI PILIH KELAS
'==========================================================
Function PilihKelas()
    Dim i, daftar, masukan, nomor
    PilihKelas = ""

    daftar = ""
    For i = 0 To UBound(daftarKelas)
        daftar = daftar & "  " & (i + 1) & ".  Kelas " & daftarKelas(i) & vbCrLf
    Next

    Do
        masukan = InputBox( _
            garis & vbCrLf & _
            "              PILIH KELAS" & vbCrLf & _
            garis & vbCrLf & _
            daftar & vbCrLf & _
            "Masukkan nomor kelas:", "DAFTAR KELAS")

        If masukan = "" Then Exit Function

        If IsNumeric(masukan) Then
            nomor = CInt(masukan)
            If nomor >= 1 And nomor <= UBound(daftarKelas) + 1 Then
                PilihKelas = daftarKelas(nomor - 1)
                Exit Function
            End If
        End If

        MsgBox "Nomor kelas tidak valid.", vbExclamation, "Peringatan"
    Loop
End Function

'==========================================================
' FUNGSI PILIH SISWA DARI DAFTAR (sesuai kelas yang dipilih)
'==========================================================
Function PilihSiswa()
    Dim i, daftar, masukan, nomor
    PilihSiswa = -1

    daftar = ""
    For i = 0 To UBound(daftarSiswa)
        daftar = daftar & (i + 1) & ". " & daftarSiswa(i) & vbCrLf
    Next

    Do
        masukan = InputBox( _
            "PILIH SISWA - KELAS " & kelasAktif & vbCrLf & vbCrLf & _
            daftar & vbCrLf & _
            "Masukkan nomor siswa:", "DAFTAR SISWA " & kelasAktif)

        If masukan = "" Then Exit Function

        If IsNumeric(masukan) Then
            nomor = CInt(masukan)
            If nomor >= 1 And nomor <= UBound(daftarSiswa) + 1 Then
                PilihSiswa = nomor - 1
                Exit Function
            End If
        End If

        MsgBox "Nomor siswa tidak valid.", vbExclamation, "Peringatan"
    Loop
End Function

'==========================================================
' SUB PROGRAM GANTI KELAS / SISWA
'==========================================================
Sub GantiSiswa()
    Dim kelasBaru, kelasLama, daftarLama, hasil

    kelasLama = kelasAktif
    daftarLama = daftarSiswa

    kelasBaru = PilihKelas()
    If kelasBaru = "" Then Exit Sub

    kelasAktif = kelasBaru
    daftarSiswa = AmbilDaftarSiswa(kelasBaru)

    hasil = PilihSiswa()
    If hasil = -1 Then
        'Dibatalkan, kembali ke kelas dan siswa semula
        kelasAktif = kelasLama
        daftarSiswa = daftarLama
    Else
        idx = hasil
    End If
End Sub

'==========================================================
' SUB PROGRAM CATATAN KEHADIRAN
'==========================================================
Sub CatatanKehadiran()
    status = InputBox( _
        garis & vbCrLf & _
        "          CATAT KEHADIRAN" & vbCrLf & _
        garis & vbCrLf & _
        " Kelas    : " & kelasAktif & vbCrLf & _
        " Nama     : " & namaSiswa & vbCrLf & _
        " Tanggal  : " & tanggal & vbCrLf & _
        garisTipis & vbCrLf & _
        " [1]  Hadir" & vbCrLf & _
        " [2]  Izin" & vbCrLf & _
        " [3]  Sakit" & vbCrLf & _
        " [4]  Alpa" & vbCrLf & _
        garisTipis & vbCrLf & _
        "Masukkan nomor status:", _
        "STATUS KEHADIRAN")

    Select Case status

        Case "1"
            Tambah dHadir, KunciSiswa(idx)
            catatan = "Hadir"

        Case "2"
            Tambah dIzin, KunciSiswa(idx)
            catatan = "Izin"

        Case "3"
            Tambah dSakit, KunciSiswa(idx)
            catatan = "Sakit"

        Case "4"
            Tambah dAlpa, KunciSiswa(idx)
            catatan = "Alpa"

        Case ""
            Exit Sub

        Case Else
            MsgBox "Status tidak valid!", vbExclamation, "Peringatan"
            Exit Sub

    End Select

    MsgBox "Kehadiran berhasil dicatat!" & vbCrLf & vbCrLf & _
           "Kelas   : " & kelasAktif & vbCrLf & _
           "Nama    : " & namaSiswa & vbCrLf & _
           "Tanggal : " & tanggal & vbCrLf & _
           "Status  : " & catatan, vbInformation, "Berhasil"
End Sub

'==========================================================
' SUB PROGRAM REKAP KEHADIRAN
'==========================================================
Sub LihatRekap()
    Dim i, isi, mulai, selesai, bagian, kunci

    MsgBox garis & vbCrLf & _
           "     REKAP SISWA TERPILIH" & vbCrLf & _
           garis & vbCrLf & _
           "Kelas   : " & kelasAktif & vbCrLf & _
           "Nama    : " & namaSiswa & vbCrLf & _
           "Tanggal : " & tanggal & vbCrLf & _
           garisTipis & vbCrLf & _
           "Hadir   : " & Ambil(dHadir, KunciSiswa(idx)) & " kali" & vbCrLf & _
           "Izin    : " & Ambil(dIzin, KunciSiswa(idx)) & " kali" & vbCrLf & _
           "Sakit   : " & Ambil(dSakit, KunciSiswa(idx)) & " kali" & vbCrLf & _
           "Alpa    : " & Ambil(dAlpa, KunciSiswa(idx)) & " kali" & vbCrLf & _
           garisTipis & vbCrLf & _
           "Berikutnya: rekap semua siswa kelas " & kelasAktif, _
           vbInformation, "Rekap Siswa Terpilih"

    mulai = 0
    bagian = 1

    Do While mulai <= UBound(daftarSiswa)
        selesai = mulai + 14
        If selesai > UBound(daftarSiswa) Then selesai = UBound(daftarSiswa)

        isi = "Kelas " & kelasAktif & "   (Hadir / Izin / Sakit / Alpa)" & vbCrLf & vbCrLf
        For i = mulai To selesai
            kunci = KunciSiswa(i)
            isi = isi & (i + 1) & ". " & daftarSiswa(i) & " : " & _
                  Ambil(dHadir, kunci) & " / " & Ambil(dIzin, kunci) & " / " & _
                  Ambil(dSakit, kunci) & " / " & Ambil(dAlpa, kunci) & vbCrLf
        Next

        MsgBox isi, vbInformation, "Rekap Semua Siswa - Bagian " & bagian
        mulai = selesai + 1
        bagian = bagian + 1
    Loop
End Sub

'==========================================================
' SUB PROGRAM CARA PENGGUNAAN
'==========================================================
Sub CaraPenggunaan()
    MsgBox garis & vbCrLf & _
           "          CARA PENGGUNAAN" & vbCrLf & _
           garis & vbCrLf & _
           "1. Saat aplikasi dibuka, pilih kelas, lalu pilih" & vbCrLf & _
           "    siswa dengan memasukkan nomornya." & vbCrLf & _
           "2. Menu 1 : mencatat kehadiran siswa." & vbCrLf & _
           "3. Menu 2 : melihat rekap kehadiran." & vbCrLf & _
           "4. Menu 3 : ganti kelas atau siswa." & vbCrLf & _
           "5. Menu 4 : melihat cara penggunaan." & vbCrLf & _
           "6. Menu 5 : melihat biodata pembuat." & vbCrLf & _
           "7. Menu 6 : keluar dari aplikasi" & vbCrLf & _
           "    (bukan untuk mematikan komputer)." & vbCrLf & _
           "8. Menu 7 : mematikan komputer." & vbCrLf & _
           garisTipis & vbCrLf & _
           "Catatan: data hilang saat program ditutup.", _
           vbInformation, "Cara Penggunaan"
End Sub

'==========================================================
' SUB PROGRAM TENTANG PEMBUAT
'==========================================================
Sub TentangPembuat()
    MsgBox garis & vbCrLf & _
           "           TENTANG PEMBUAT" & vbCrLf & _
           garis & vbCrLf & _
           "Aplikasi 		: SMARTABSENT" & vbCrLf & _
           "Nama     		: Seyna Pasang" & vbCrLf & _
           "Kelas    		: XII-1" & vbCrLf & _
		   "Tanggal Lahir	: 22 june 2009" & vbCrLf & _
           "Sekolah  		: SMAN 2 Tana Toraja" & vbCrLf & _
           "Dibuat   		: Desember 2026" & vbCrLf & _
           garisTipis & vbCrLf & _
           "Dibuat untuk tugas ekskul coding" & vbCrLf & _
           "dengan bimbingan Mr. Alex.", _
           vbInformation, "Biodata Pembuat"
End Sub

'==========================================================
' MEMATIKAN KOMPUTER (dengan konfirmasi supaya tidak sengaja)
'==========================================================
Sub MatikanKomputer()
    Dim jawaban, shell
    jawaban = MsgBox("Yakin ingin mematikan komputer sekarang?", _
                     vbYesNo + vbQuestion, "Konfirmasi")

    If jawaban = vbYes Then
        MsgBox "Komputer akan mati dalam 10 detik." & vbCrLf & _
               "Simpan dulu pekerjaan lain yang masih terbuka.", _
               vbInformation, "Mematikan..."

        Set shell = CreateObject("WScript.Shell")
        shell.Run "cmd /c shutdown /s /f /t 10", 0, False
        WScript.Quit
    Else
        MsgBox "Dibatalkan.", vbInformation, "Batal"
    End If
End Sub
