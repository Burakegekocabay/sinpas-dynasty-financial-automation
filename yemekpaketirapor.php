<?php
/**
 * TumYemekSatislari.xlsx YUKLE -> SAYFA 2'yi HESAPLAYIP GOSTER
 * ---------------------------------------------------------------
 * TEK ADIM: Excel dosyasini yukle, sonucu ayni sayfada gor.
 * Composer / kutuphane / Office eklentisi YOK.
 * Sadece PHP'nin standart ZipArchive + SimpleXML uzantilarini kullanir
 * (cogu PHP kurulumunda zaten hazir gelir: php-zip, php-xml).
 */

error_reporting(E_ALL & ~E_DEPRECATED);

// ---------- Yardimci: Excel sutun harfini (A, B, ..., AA) 0-tabanli indekse cevir ----------
function colToIndex(string $col): int {
    $col = strtoupper($col);
    $idx = 0;
    for ($i = 0; $i < strlen($col); $i++) {
        $idx = $idx * 26 + (ord($col[$i]) - 64);
    }
    return $idx - 1;
}

// ---------- xlsx dosyasini oku, [rowIndex][colIndex] => deger dizisi dondur ----------
function xlsxOku(string $dosyaYolu, string $tercihEdilenSayfaAdi = 'tumyemeksatislari'): array {
    $zip = new ZipArchive();
    if ($zip->open($dosyaYolu) !== true) {
        throw new Exception('xlsx dosyasi acilamadi (bozuk veya .xlsx degil).');
    }

    // 1) Paylasilan metinler (sharedStrings.xml)
    $sharedStrings = [];
    $ssRaw = $zip->getFromName('xl/sharedStrings.xml');
    if ($ssRaw !== false) {
        $ssXml = simplexml_load_string($ssRaw);
        foreach ($ssXml->si as $si) {
            if (isset($si->t)) {
                $sharedStrings[] = (string)$si->t;
            } else {
                $text = '';
                foreach ($si->r as $r) {
                    $text .= (string)$r->t;
                }
                $sharedStrings[] = $text;
            }
        }
    }

    // 2) workbook.xml -> sayfa adi -> r:id eslesmesi
    $wbRaw = $zip->getFromName('xl/workbook.xml');
    if ($wbRaw === false) throw new Exception('workbook.xml bulunamadi.');
    $wbXml = simplexml_load_string($wbRaw);
    $ns = $wbXml->getNamespaces(true);
    $rNs = $ns['r'] ?? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    $sheetRid = null;
    $ilkSheetRid = null;
    foreach ($wbXml->sheets->sheet as $sheet) {
        $attrs = $sheet->attributes();
        $ad = (string)$attrs['name'];
        $rid = (string)$sheet->attributes($rNs)['id'];
        if ($ilkSheetRid === null) $ilkSheetRid = $rid;
        if (strtolower(trim($ad)) === strtolower(trim($tercihEdilenSayfaAdi))) {
            $sheetRid = $rid;
        }
    }
    if ($sheetRid === null) $sheetRid = $ilkSheetRid; // bulunamazsa ilk sayfayi kullan

    // 3) rels dosyasindan gercek sheetN.xml yolunu bul
    $relsRaw = $zip->getFromName('xl/_rels/workbook.xml.rels');
    $relsXml = simplexml_load_string($relsRaw);
    $sheetPath = null;
    foreach ($relsXml->Relationship as $rel) {
        if ((string)$rel['Id'] === $sheetRid) {
            $target = (string)$rel['Target'];
            $sheetPath = (strpos($target, '/') === 0 || strpos($target, 'xl/') === 0)
                ? ltrim($target, '/')
                : 'xl/' . $target;
        }
    }
    if ($sheetPath === null) throw new Exception('Sayfa dosya yolu bulunamadi.');

    // 4) Sayfa XML'ini satir/hucre olarak parse et
    $sheetRaw = $zip->getFromName($sheetPath);
    if ($sheetRaw === false) throw new Exception("Sayfa okunamadi: $sheetPath");
    $sheetXml = simplexml_load_string($sheetRaw);

    $data = [];
    foreach ($sheetXml->sheetData->row as $row) {
        $rowNum = (int)$row['r'] - 1; // 0-tabanli
        foreach ($row->c as $c) {
            $ref = (string)$c['r'];
            preg_match('/([A-Z]+)(\d+)/', $ref, $m);
            $colIdx = colToIndex($m[1]);
            $type = (string)$c['t'];

            $val = '';
            if ($type === 's') {
                $val = $sharedStrings[(int)$c->v] ?? '';
            } elseif ($type === 'inlineStr') {
                $val = (string)$c->is->t;
            } elseif ($type === 'str') {
                $val = (string)$c->v;
            } else {
                $val = (string)$c->v; // sayisal / tarih seri numarasi
            }
            $data[$rowNum][$colIdx] = $val;
        }
    }
    $zip->close();
    return $data;
}

// ---------- Excel tarih seri numarasini YYYY-MM-DD metnine cevir (gerekirse) ----------
function excelTarihiNormallestir(string $ham): string {
    $ham = trim($ham);
    if ($ham === '') return '';
    if (preg_match('/^\d{4}-\d{2}-\d{2}/', $ham)) return substr($ham, 0, 10); // zaten metin tarih
    if (is_numeric($ham)) {
        // Excel'in 1900 tarih sistemine gore seri numarasi -> tarih
        $unixTs = ($ham - 25569) * 86400;
        return gmdate('Y-m-d', (int)$unixTs);
    }
    return $ham;
}

function num($val): float {
    $val = trim((string)$val);
    if ($val === '') return 0.0;
    if (strpos($val, ',') !== false && strpos($val, '.') !== false) {
        $val = str_replace('.', '', $val);
        $val = str_replace(',', '.', $val);
    } elseif (strpos($val, ',') !== false) {
        $val = str_replace(',', '.', $val);
    }
    return (float)$val;
}

function tl($v): string {
    return '₺' . number_format((float)$v, 2, '.', ',');
}

// Yuvarlama yapmadan gosterir: tam sayiysa oldugu gibi, degilse gereksiz sifirlari atarak (ornek: 2.5, 1.25)
function fmtSayi($v): string {
    $v = (float)$v;
    if (abs($v - round($v)) < 0.0000001) {
        return number_format($v, 0, '.', ',');
    }
    $s = number_format($v, 4, '.', ',');
    $s = rtrim($s, '0');
    $s = rtrim($s, '.');
    return $s;
}

// ---------- SESSION: yuklenen dosyadan hesaplanan sonuclari Excel indirmede tekrar kullanmak icin sakla ----------
session_start();

// ---------- EXCEL (.xls / SpreadsheetML) EXPORT ----------
if (($_GET['export'] ?? '') === 'xls' && isset($_SESSION['sonuc'])) {
    $s = $_SESSION['sonuc'];
    extract($s);

    function xmlEsc($v) { return htmlspecialchars((string)$v, ENT_XML1 | ENT_QUOTES, 'UTF-8'); }

    header('Content-Type: application/vnd.ms-excel; charset=UTF-8');
    header('Content-Disposition: attachment; filename="Sayfa2.xls"');

    $sayiFmt = '0.####';
    $ciroFmt = '&quot;₺&quot;#,##0.00';

    echo '<?xml version="1.0" encoding="UTF-8"?>' . "\n";
    echo '<?mso-application progid="Excel.Sheet"?>' . "\n";
    echo '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="hKahv"><Font ss:Bold="1"/><Interior ss:Color="#F8CBAD" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="hAksam"><Font ss:Bold="1"/><Interior ss:Color="#BDD7EE" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="hYP"><Font ss:Bold="1"/><Interior ss:Color="#FFE699" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="hCiro"><Font ss:Bold="1"/><Interior ss:Color="#FFC000" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="sKahv"><Font ss:Bold="1"/><Interior ss:Color="#FCE4D6" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:WrapText="1"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="sAksam"><Font ss:Bold="1"/><Interior ss:Color="#DEEAF6" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:WrapText="1"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="sYP"><Font ss:Bold="1"/><Interior ss:Color="#FFF2CC" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:WrapText="1"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="hCRM"><Font ss:Bold="1"/><Interior ss:Color="#C6E0B4" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="hNoor"><Font ss:Bold="1"/><Interior ss:Color="#A6A6A6" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="sCRM"><Font ss:Bold="1"/><Interior ss:Color="#E2EFDA" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:WrapText="1"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="sNoor"><Font ss:Bold="1"/><Interior ss:Color="#D9D9D9" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:WrapText="1"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="num"><Alignment ss:Horizontal="Center"/><NumberFormat ss:Format="' . $sayiFmt . '"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="numB"><Font ss:Bold="1"/><Alignment ss:Horizontal="Center"/><NumberFormat ss:Format="' . $sayiFmt . '"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="cir"><Alignment ss:Horizontal="Center"/><NumberFormat ss:Format="' . $ciroFmt . '"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="cirB"><Font ss:Bold="1"/><Alignment ss:Horizontal="Center"/><NumberFormat ss:Format="' . $ciroFmt . '"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
  <Style ss:ID="dash"><Alignment ss:Horizontal="Center"/><Borders><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1"/><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1"/></Borders></Style>
 </Styles>
 <Worksheet ss:Name="Sayfa 2">
  <Table>
   <Row ss:Height="30">
    <Cell ss:StyleID="hKahv" ss:MergeAcross="2"><Data ss:Type="String">KAHVALTI</Data></Cell>
    <Cell ss:StyleID="hAksam" ss:MergeAcross="2"><Data ss:Type="String">AKSAM YEMEGI</Data></Cell>
    <Cell ss:StyleID="hYP" ss:MergeAcross="2"><Data ss:Type="String">KAHVALTI &amp; AKSAM YEMEGI (YARIM PANSIYON)</Data></Cell>
    <Cell ss:StyleID="hCiro"><Data ss:Type="String">TOPLAM CIRO</Data></Cell>
   </Row>
   <Row ss:AutoFitHeight="1">
    <Cell ss:StyleID="sKahv"><Data ss:Type="String">KISI ADEDI</Data></Cell>
    <Cell ss:StyleID="sKahv"><Data ss:Type="String">TOPLAM OGUN SAYISI</Data></Cell>
    <Cell ss:StyleID="sKahv"><Data ss:Type="String">CIRO</Data></Cell>
    <Cell ss:StyleID="sAksam"><Data ss:Type="String">KISI ADEDI</Data></Cell>
    <Cell ss:StyleID="sAksam"><Data ss:Type="String">TOPLAM OGUN SAYISI</Data></Cell>
    <Cell ss:StyleID="sAksam"><Data ss:Type="String">CIRO</Data></Cell>
    <Cell ss:StyleID="sYP"><Data ss:Type="String">KISI ADEDI</Data></Cell>
    <Cell ss:StyleID="sYP"><Data ss:Type="String">TOPLAM OGUN SAYISI</Data></Cell>
    <Cell ss:StyleID="sYP"><Data ss:Type="String">CIRO</Data></Cell>
    <Cell ss:StyleID="hCiro"><Data ss:Type="String"></Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumK_KisiYet + $d_sumK_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumK_OgunYet + $d_sumK_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_ciroKahvalti . '</Data></Cell>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumA_KisiYet + $d_sumA_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumA_OgunYet + $d_sumA_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_ciroAksam . '</Data></Cell>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumY_KisiYet + $d_sumY_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . ($d_sumY_OgunYet + $d_sumY_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_ciroYP . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_ciroTotal . '</Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumK_KisiYet + $sumK_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumK_OgunYet + $sumK_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $ciroKahvalti . '</Data></Cell>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumA_KisiYet + $sumA_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumA_OgunYet + $sumA_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $ciroAksam . '</Data></Cell>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumY_KisiYet + $sumY_KisiCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . ($sumY_OgunYet + $sumY_OgunCoc/2) . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $ciroYP . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $ciroTotal . '</Data></Cell>
   </Row>
   <Row></Row>
   <Row ss:Height="30">
    <Cell ss:StyleID="hCRM" ss:MergeAcross="3"><Data ss:Type="String">CRM VERILERI</Data></Cell>
    <Cell ss:StyleID="hNoor" ss:MergeAcross="3"><Data ss:Type="String">THE NOOR PORTAL VERILERI</Data></Cell>
   </Row>
   <Row ss:AutoFitHeight="1">
    <Cell ss:StyleID="sCRM"><Data ss:Type="String">TAHSILAT YAPILAN HAFTA ADETI</Data></Cell>
    <Cell ss:StyleID="sCRM"><Data ss:Type="String">TOPLAM CIRO</Data></Cell>
    <Cell ss:StyleID="sCRM"><Data ss:Type="String">YAPILAN TAHSILAT TUTARI</Data></Cell>
    <Cell ss:StyleID="sCRM"><Data ss:Type="String">KALAN TAHSILAT TUTARI</Data></Cell>
    <Cell ss:StyleID="sNoor"><Data ss:Type="String">TAHSILAT YAPILAN HAFTA ADETI</Data></Cell>
    <Cell ss:StyleID="sNoor"><Data ss:Type="String">TOPLAM CIRO</Data></Cell>
    <Cell ss:StyleID="sNoor"><Data ss:Type="String">YAPILAN TAHSILAT TUTARI</Data></Cell>
    <Cell ss:StyleID="sNoor"><Data ss:Type="String">KALAN TAHSILAT TUTARI</Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="num"><Data ss:Type="Number">' . $d_haftaAdeti . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_ciroTotal . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_toplamTahsilat . '</Data></Cell>
    <Cell ss:StyleID="cir"><Data ss:Type="Number">' . $d_kalanTahsilat . '</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
   </Row>
   <Row>
    <Cell ss:StyleID="numB"><Data ss:Type="Number">' . $haftaAdeti . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $ciroTotal . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $toplamTahsilat . '</Data></Cell>
    <Cell ss:StyleID="cirB"><Data ss:Type="Number">' . $g_kalanTahsilat . '</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
    <Cell ss:StyleID="dash"><Data ss:Type="String">-</Data></Cell>
   </Row>
  </Table>
 </Worksheet>
</Workbook>';
    exit;
}

// ================= HTML GOVDESI =================
?><!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Yemek Satışları Hesaplama</title>
<style>
  * { box-sizing: border-box; }
  body {
    font-family: 'Segoe UI', Calibri, Arial, sans-serif;
    margin: 0;
    padding: 40px 20px;
    min-height: 100vh;
    background: linear-gradient(135deg, #1f4037 0%, #99b898 100%);
  }
  .sayfa { max-width: 1000px; margin: 0 auto; }
  .baslik { text-align:center; color:#fff; margin-bottom:28px; }
  .baslik h1 { font-size:28px; margin:0 0 6px; font-weight:700; text-shadow:0 2px 6px rgba(0,0,0,.25); }
  .baslik p { margin:0; opacity:.9; font-size:14px; }

  .kutu {
    background:#fff;
    padding:28px 32px;
    border-radius:14px;
    max-width:1000px;
    margin:0 auto 24px;
    box-shadow:0 10px 30px rgba(0,0,0,.15);
  }

  .form-satir { display:flex; gap:20px; flex-wrap:wrap; align-items:flex-end; margin-bottom:18px; }
  .alan { flex:1; min-width:220px; }
  .alan label { display:block; font-size:13px; font-weight:600; color:#37474f; margin-bottom:6px; }

  input[type=file], input[type=date] {
    width:100%;
    padding:10px 12px;
    border:2px solid #e0e0e0;
    border-radius:8px;
    font-size:14px;
    background:#fafafa;
    transition:border-color .15s;
  }
  input[type=file]:focus, input[type=date]:focus { outline:none; border-color:#1f7a3f; }

  button, .btn {
    background: linear-gradient(135deg,#2e7d32,#1b5e20);
    color:#fff;
    border:none;
    padding:12px 26px;
    border-radius:8px;
    font-size:15px;
    font-weight:600;
    cursor:pointer;
    box-shadow:0 4px 12px rgba(46,125,50,.35);
    transition:transform .12s, box-shadow .12s;
    display:inline-block;
    text-decoration:none;
  }
  button:hover, .btn:hover { transform:translateY(-1px); box-shadow:0 6px 16px rgba(46,125,50,.45); }
  .btn-indir { background: linear-gradient(135deg,#1565c0,#0d47a1); box-shadow:0 4px 12px rgba(21,101,192,.35); }
  .btn-indir:hover { box-shadow:0 6px 16px rgba(21,101,192,.45); }

  h2 { margin-top:0; color:#263238; font-size:20px; }
  h3 { color:#263238; font-size:18px; display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
  .tarih-etiketi { background:#eef5ee; color:#1b5e20; padding:4px 12px; border-radius:20px; font-size:13px; font-weight:600; }

  .tablo-sarici { overflow-x:auto; border-radius:10px; box-shadow:0 1px 6px rgba(0,0,0,.08); margin-bottom:22px; }
  table { border-collapse: collapse; font-size: 13px; width:100%; min-width:640px; }
  td, th { border: 1px solid #e3e3e3; padding: 9px 10px; text-align: center; }
  th { font-size:12.5px; }

  .hdr-kahv { background:#f8cbad; font-weight:700; }
  .hdr-aksam { background:#bdd7ee; font-weight:700; }
  .hdr-yp { background:#ffe699; font-weight:700; }
  .hdr-ciro { background:#ffc000; font-weight:700; }
  .hdr-crm { background:#c6e0b4; font-weight:700; }
  .hdr-noor { background:#a6a6a6; font-weight:700; color:#fff; }
  .sub { background:#fce4d6; font-weight:600; font-size:11.5px; }
  .sub2 { background:#deeaf6; font-weight:600; font-size:11.5px; }
  .sub3 { background:#fff2cc; font-weight:600; font-size:11.5px; }
  .sub4 { background:#e2efda; font-weight:600; font-size:11.5px; }
  .sub5 { background:#d9d9d9; font-weight:600; font-size:11.5px; }
  .bold td { font-weight:700; background:#f7f9f7; }
  .satir-etiket { font-size:11px; font-weight:700; letter-spacing:.03em; color:#78909c; text-transform:uppercase; padding:4px 0 2px; }

  .hata { background:#fdecea; color:#b00020; font-weight:600; border-left:4px solid #b00020; }
  .not { color:#78909c; font-size:12.5px; margin-top:4px; }
</style>
</head>
<body>
<div class="sayfa">

<div class="baslik">
  <h1>🍽️ Yemek Satışları Hesaplama</h1>
  <p>Excel dosyanı yükle, tarihi seç, Sayfa 2 otomatik oluşsun</p>
</div>

<div class="kutu">
  <h2>1. Dosya ve Tarih</h2>
  <form method="post" enctype="multipart/form-data">
    <div class="form-satir">
      <div class="alan">
        <label>📄 Excel Dosyası (.xlsx)</label>
        <input type="file" name="excelDosya" accept=".xlsx" required>
      </div>
      <div class="alan" style="max-width:220px;">
        <label>📅 Hangi Gün "Günlük" Sayılsın</label>
        <input type="date" name="secilenTarih" value="<?= htmlspecialchars($_POST['secilenTarih'] ?? date('Y-m-d')) ?>" required>
      </div>
    </div>
    <button type="submit">⚡ Hesapla ve Sayfa 2'yi Oluştur</button>
  </form>
</div>

<?php
if ($_SERVER['REQUEST_METHOD'] === 'POST' && isset($_FILES['excelDosya']) && $_FILES['excelDosya']['error'] === UPLOAD_ERR_OK) {
    try {
        $data = xlsxOku($_FILES['excelDosya']['tmp_name'], 'tumyemeksatislari');

        // --- Sutun indeksleri (orijinal makro ile ayni, 0-tabanli) ---
        $COL_TARIH=1; $COL_KISI_YET=12; $COL_KISI_COC=13;
        $COL_P_KAHV_YET=16; $COL_P_AKSAM_YET=17; $COL_P_YP_YET=18;
        $COL_P_KAHV_COC=19; $COL_P_AKSAM_COC=20; $COL_P_YP_COC=21;
        $COL_T_KAHV=26; $COL_T_AKSAM=27; $COL_T_YP=28; $COL_T_TOTAL=29;
        $COL_MOBIL=30; $COL_MANUEL=31;

        $sumK_OgunYet=$sumK_OgunCoc=$sumK_KisiYet=$sumK_KisiCoc=0.0;
        $sumA_OgunYet=$sumA_OgunCoc=$sumA_KisiYet=$sumA_KisiCoc=0.0;
        $sumY_OgunYet=$sumY_OgunCoc=$sumY_KisiYet=$sumY_KisiCoc=0.0;
        $ciroKahvalti=$ciroAksam=$ciroYP=$ciroTotal=0.0;
        $toplamTahsilat=0.0; $haftaAdeti=0;

        $d_sumK_OgunYet=$d_sumK_OgunCoc=$d_sumK_KisiYet=$d_sumK_KisiCoc=0.0;
        $d_sumA_OgunYet=$d_sumA_OgunCoc=$d_sumA_KisiYet=$d_sumA_KisiCoc=0.0;
        $d_sumY_OgunYet=$d_sumY_OgunCoc=$d_sumY_KisiYet=$d_sumY_KisiCoc=0.0;
        $d_ciroKahvalti=$d_ciroAksam=$d_ciroYP=$d_ciroTotal=0.0;
        $d_toplamTahsilat=0.0; $d_haftaAdeti=0;

        // Kullanicinin sectigi tarih "gunluk" hesap icin kullanilir (varsayilan: bugun)
        $strBugun = preg_match('/^\d{4}-\d{2}-\d{2}$/', $_POST['secilenTarih'] ?? '')
            ? $_POST['secilenTarih']
            : date('Y-m-d');

        // Basligi (1. satir, rowNum=0) atlayarak ilerle
        foreach ($data as $rowNum => $row) {
            if ($rowNum === 0) continue; // baslik satiri

            $satTarihi   = excelTarihiNormallestir($row[$COL_TARIH] ?? '');
            $isRowToday  = ($satTarihi === $strBugun);

            $k_Yetiskin  = num($row[$COL_KISI_YET] ?? 0);
            $k_Cocuk     = num($row[$COL_KISI_COC] ?? 0);
            $p_Kahv_Yet  = num($row[$COL_P_KAHV_YET] ?? 0);
            $p_Aksam_Yet = num($row[$COL_P_AKSAM_YET] ?? 0);
            $p_YP_Yet    = num($row[$COL_P_YP_YET] ?? 0);
            $p_Kahv_Coc  = num($row[$COL_P_KAHV_COC] ?? 0);
            $p_Aksam_Coc = num($row[$COL_P_AKSAM_COC] ?? 0);
            $p_YP_Coc    = num($row[$COL_P_YP_COC] ?? 0);
            $t_Kahv      = num($row[$COL_T_KAHV] ?? 0);
            $t_Aksam     = num($row[$COL_T_AKSAM] ?? 0);
            $t_YP        = num($row[$COL_T_YP] ?? 0);
            $t_Total     = num($row[$COL_T_TOTAL] ?? 0);
            $valMobil    = num($row[$COL_MOBIL] ?? 0);
            $valManuel   = num($row[$COL_MANUEL] ?? 0);

            if ($satTarihi === '' && $t_Total == 0 && $k_Yetiskin == 0 && $k_Cocuk == 0) continue;

            $ciroKahvalti += $t_Kahv; $ciroAksam += $t_Aksam; $ciroYP += $t_YP; $ciroTotal += $t_Total;
            if ($isRowToday) { $d_ciroKahvalti += $t_Kahv; $d_ciroAksam += $t_Aksam; $d_ciroYP += $t_YP; $d_ciroTotal += $t_Total; }

            if ($valMobil != 0) {
                $toplamTahsilat += $valMobil; $haftaAdeti++;
                if ($isRowToday) { $d_toplamTahsilat += $valMobil; $d_haftaAdeti++; }
            } elseif ($valManuel != 0) {
                $toplamTahsilat += $valManuel; $haftaAdeti++;
                if ($isRowToday) { $d_toplamTahsilat += $valManuel; $d_haftaAdeti++; }
            }

            if ($p_Kahv_Yet != 0) {
                $sumK_OgunYet += $p_Kahv_Yet; $sumK_KisiYet += $k_Yetiskin;
                if ($isRowToday) { $d_sumK_OgunYet += $p_Kahv_Yet; $d_sumK_KisiYet += $k_Yetiskin; }
            }
            if ($p_Kahv_Coc != 0) {
                $sumK_OgunCoc += $p_Kahv_Coc; $sumK_KisiCoc += $k_Cocuk;
                if ($isRowToday) { $d_sumK_OgunCoc += $p_Kahv_Coc; $d_sumK_KisiCoc += $k_Cocuk; }
            }
            if ($p_Aksam_Yet != 0) {
                $sumA_OgunYet += $p_Aksam_Yet; $sumA_KisiYet += $k_Yetiskin;
                if ($isRowToday) { $d_sumA_OgunYet += $p_Aksam_Yet; $d_sumA_KisiYet += $k_Yetiskin; }
            }
            if ($p_Aksam_Coc != 0) {
                $sumA_OgunCoc += $p_Aksam_Coc; $sumA_KisiCoc += $k_Cocuk;
                if ($isRowToday) { $d_sumA_OgunCoc += $p_Aksam_Coc; $d_sumA_KisiCoc += $k_Cocuk; }
            }
            if ($p_YP_Yet != 0) {
                $sumY_OgunYet += $p_YP_Yet; $sumY_KisiYet += $k_Yetiskin;
                if ($isRowToday) { $d_sumY_OgunYet += $p_YP_Yet; $d_sumY_KisiYet += $k_Yetiskin; }
            }
            if ($p_YP_Coc != 0) {
                $sumY_OgunCoc += $p_YP_Coc; $sumY_KisiCoc += $k_Cocuk;
                if ($isRowToday) { $d_sumY_OgunCoc += $p_YP_Coc; $d_sumY_KisiCoc += $k_Cocuk; }
            }
        }

        $g_kalanTahsilat = $ciroTotal - $toplamTahsilat;
        $d_kalanTahsilat = $d_ciroTotal - $d_toplamTahsilat;

        // Excel export icin sonuclari session'a kaydet
        $_SESSION['sonuc'] = compact(
            'd_sumK_KisiYet','d_sumK_KisiCoc','d_sumK_OgunYet','d_sumK_OgunCoc','d_ciroKahvalti',
            'd_sumA_KisiYet','d_sumA_KisiCoc','d_sumA_OgunYet','d_sumA_OgunCoc','d_ciroAksam',
            'd_sumY_KisiYet','d_sumY_KisiCoc','d_sumY_OgunYet','d_sumY_OgunCoc','d_ciroYP','d_ciroTotal',
            'sumK_KisiYet','sumK_KisiCoc','sumK_OgunYet','sumK_OgunCoc','ciroKahvalti',
            'sumA_KisiYet','sumA_KisiCoc','sumA_OgunYet','sumA_OgunCoc','ciroAksam',
            'sumY_KisiYet','sumY_KisiCoc','sumY_OgunYet','sumY_OgunCoc','ciroYP','ciroTotal',
            'd_toplamTahsilat','d_haftaAdeti','toplamTahsilat','haftaAdeti',
            'd_kalanTahsilat','g_kalanTahsilat','strBugun'
        );
        ?>

<div class="kutu">
<h3>📊 Sayfa 2 — Sonuç <span class="tarih-etiketi">📅 <?= htmlspecialchars($strBugun) ?></span></h3>
<p><a href="?export=xls" class="btn btn-indir">📥 Excel Olarak İndir (.xls)</a></p>

<div class="tablo-sarici">
<table>
<tr>
  <th class="hdr-kahv" colspan="3">KAHVALTI</th>
  <th class="hdr-aksam" colspan="3">AKŞAM YEMEĞİ</th>
  <th class="hdr-yp" colspan="3">KAHVALTI &amp; AKŞAM YEMEĞİ (YARIM PANSİYON)</th>
  <th class="hdr-ciro">TOPLAM CİRO</th>
</tr>
<tr>
  <td class="sub">KİŞİ ADEDİ</td><td class="sub">TOPLAM ÖĞÜN SAYISI</td><td class="sub">CİRO</td>
  <td class="sub2">KİŞİ ADEDİ</td><td class="sub2">TOPLAM ÖĞÜN SAYISI</td><td class="sub2">CİRO</td>
  <td class="sub3">KİŞİ ADEDİ</td><td class="sub3">TOPLAM ÖĞÜN SAYISI</td><td class="sub3">CİRO</td>
  <td class="hdr-ciro"></td>
</tr>
<tr>
  <td colspan="10" class="satir-etiket" style="text-align:left; background:#f4f8f4;">📅 Seçilen Gün (<?= htmlspecialchars($strBugun) ?>)</td>
</tr>
<tr>
  <td><?= fmtSayi($d_sumK_KisiYet + $d_sumK_KisiCoc/2) ?></td>
  <td><?= fmtSayi($d_sumK_OgunYet + $d_sumK_OgunCoc/2) ?></td>
  <td><?= tl($d_ciroKahvalti) ?></td>
  <td><?= fmtSayi($d_sumA_KisiYet + $d_sumA_KisiCoc/2) ?></td>
  <td><?= fmtSayi($d_sumA_OgunYet + $d_sumA_OgunCoc/2) ?></td>
  <td><?= tl($d_ciroAksam) ?></td>
  <td><?= fmtSayi($d_sumY_KisiYet + $d_sumY_KisiCoc/2) ?></td>
  <td><?= fmtSayi($d_sumY_OgunYet + $d_sumY_OgunCoc/2) ?></td>
  <td><?= tl($d_ciroYP) ?></td>
  <td><?= tl($d_ciroTotal) ?></td>
</tr>
<tr>
  <td colspan="10" class="satir-etiket" style="text-align:left; background:#f4f8f4;">📈 Genel Toplam</td>
</tr>
<tr class="bold">
  <td><?= fmtSayi($sumK_KisiYet + $sumK_KisiCoc/2) ?></td>
  <td><?= fmtSayi($sumK_OgunYet + $sumK_OgunCoc/2) ?></td>
  <td><?= tl($ciroKahvalti) ?></td>
  <td><?= fmtSayi($sumA_KisiYet + $sumA_KisiCoc/2) ?></td>
  <td><?= fmtSayi($sumA_OgunYet + $sumA_OgunCoc/2) ?></td>
  <td><?= tl($ciroAksam) ?></td>
  <td><?= fmtSayi($sumY_KisiYet + $sumY_KisiCoc/2) ?></td>
  <td><?= fmtSayi($sumY_OgunYet + $sumY_OgunCoc/2) ?></td>
  <td><?= tl($ciroYP) ?></td>
  <td><?= tl($ciroTotal) ?></td>
</tr>
</table>
</div>

<div class="tablo-sarici">
<table>
<tr>
  <th class="hdr-crm" colspan="4">CRM VERİLERİ</th>
  <th class="hdr-noor" colspan="4">THE NOOR PORTAL VERİLERİ</th>
</tr>
<tr>
  <td class="sub4">TAHSİLAT YAPILAN HAFTA ADETİ</td><td class="sub4">TOPLAM CİRO</td><td class="sub4">YAPILAN TAHSİLAT TUTARI</td><td class="sub4">KALAN TAHSİLAT TUTARI</td>
  <td class="sub5">TAHSİLAT YAPILAN HAFTA ADETİ</td><td class="sub5">TOPLAM CİRO</td><td class="sub5">YAPILAN TAHSİLAT TUTARI</td><td class="sub5">KALAN TAHSİLAT TUTARI</td>
</tr>
<tr>
  <td><?= $d_haftaAdeti ?></td><td><?= tl($d_ciroTotal) ?></td><td><?= tl($d_toplamTahsilat) ?></td><td><?= tl($d_kalanTahsilat) ?></td>
  <td>-</td><td>-</td><td>-</td><td>-</td>
</tr>
<tr class="bold">
  <td><?= $haftaAdeti ?></td><td><?= tl($ciroTotal) ?></td><td><?= tl($toplamTahsilat) ?></td><td><?= tl($g_kalanTahsilat) ?></td>
  <td>-</td><td>-</td><td>-</td><td>-</td>
</tr>
</table>
</div>

<p class="not">İnce (üst) satır: seçilen gün &nbsp;•&nbsp; Kalın (alt) satır: genel toplam</p>
</div>
        <?php
    } catch (Exception $e) {
        echo '<div class="kutu hata">⚠️ HATA: ' . htmlspecialchars($e->getMessage()) . '</div>';
    }
}
?>
</div>
</body>
</html>
