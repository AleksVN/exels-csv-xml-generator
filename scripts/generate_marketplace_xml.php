<?php

declare(strict_types=1);

$baseDir = 'C:/data-logic';

$csvFile = $baseDir . '/export/products.csv';
$xmlFile = $baseDir . '/export/products.xml';

if (!file_exists($csvFile)) {
    exit("CSV not found: {$csvFile}\n");
}

$xml = new XMLWriter();

$xml->openURI($xmlFile);
$xml->startDocument('1.0', 'UTF-8');
$xml->setIndent(true);

$xml->startElement('offers');

$handle = fopen($csvFile, 'r');

if (!$handle) {
    exit("Cannot open CSV\n");
}

$headers = fgetcsv($handle);

if (!$headers) {
    exit("CSV is empty\n");
}

$headers = array_map(
    fn($v) => trim((string)$v),
    $headers
);

$count = 0;

while (($row = fgetcsv($handle)) !== false) {

    $item = array_combine($headers, $row);

    $sku = trim((string)($item['Артикул'] ?? ''));

    if ($sku === '') {
        continue;
    }

    $xml->startElement('offer');

    $xml->writeAttribute(
        'id',
        (string)($item['ID'] ?? $sku)
    );

    $xml->writeElement(
        'sku',
        $sku
    );

    $xml->writeElement(
        'name',
        (string)($item['Название'] ?? '')
    );

    $xml->writeElement(
        'description',
        (string)($item['Описание'] ?? '')
    );

    $xml->writeElement(
        'price',
        (string)($item['Цена'] ?? '')
    );

    $xml->writeElement(
        'old_price',
        (string)($item['Старая цена'] ?? '')
    );

    $xml->writeElement(
        'vendor',
        (string)($item['Бренд'] ?? '')
    );

    $xml->writeElement(
        'category',
        (string)($item['Категория'] ?? '')
    );

    $xml->writeElement(
        'image',
        (string)($item['Изображение'] ?? '')
    );

    $xml->endElement();

    $count++;
}

fclose($handle);

$xml->endElement();
$xml->endDocument();
$xml->flush();

echo "Items: {$count}\n";
echo "Saved: {$xmlFile}\n";