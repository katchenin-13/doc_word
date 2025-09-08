<?php

namespace App\Controller;

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Color;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;
use Symfony\Bundle\FrameworkBundle\Controller\AbstractController;
use Symfony\Component\HttpFoundation\Response;
use Symfony\Component\HttpFoundation\StreamedResponse;
use Symfony\Component\Routing\Annotation\Route;

class ProformaController extends AbstractController
{
    #[Route('/proforma', name: 'app_proforma')]
    public function generate(): Response
    {
        // Données de proforma
        $proforma = [
            'numero'      => '1911243',
            'date'        => new \DateTime('2024-11-19'),
            'nomSite'     => 'AEROPORT DE KORHOGO - CONTROLE SECURITE',
            'codeSite'    => 'IVC/AKH/018',
            'dimensions'  => '1,5 m x 3 m',
            'prixMensuel' => 314197,
            'dureeMois'   => 12,
        ];

        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle('Proforma');

        // --- Logo ---
        $logo = new Drawing();
        $logo->setName('Logo');
        $logo->setDescription('Logo de l\'entreprise');
        $logo->setPath($this->getParameter('kernel.project_dir') . '/public/logo.png');
        $logo->setHeight(60);
        $logo->setCoordinates('A1');
        $logo->setWorksheet($sheet);

        // --- Texte à côté du logo ---
        $sheet->mergeCells('A1:F1');
        $sheet->setCellValue('A1', "CÔTE D'IVOIRE Tél : (+225) 27 21 34 05 38");
        $sheet->getStyle('A1')->getFont()->setBold(true)->setSize(12);
        $sheet->getStyle('A1')->getAlignment()
            ->setHorizontal(Alignment::HORIZONTAL_LEFT)
            ->setVertical(Alignment::VERTICAL_BOTTOM)
            ->setWrapText(true);
        $sheet->getRowDimension(1)->setRowHeight(80);
        // $sheet->getStyle('A1:F1')->getBorders()->getAllBorders()
        //     ->setBorderStyle(Border::BORDER_THIN)
        //     ->setColor(new Color('000000'));

        // --- Titre principal ---
        $sheet->mergeCells('A2:F2');
        $sheet->setCellValue('A2', 'PROFORMA LOCATION DE SITE AEROPORT DE KORHOGO');

        // Alignement
        $sheet->getStyle('A2')->getAlignment()
            ->setHorizontal(Alignment::HORIZONTAL_CENTER)
            ->setVertical(Alignment::VERTICAL_CENTER);



        // Police : bleu et italique
        $sheet->getStyle('A2')->getFont()
            ->setBold(true)
            ->setSize(14)
            ->setItalic(true)
            ->getColor()->setARGB('0000FF'); // Bleu

        // Hauteur de ligne
        $sheet->getRowDimension(2)->setRowHeight(60);

        // Bordures
        $sheet->getStyle('A2:F2')->getBorders()->getAllBorders()
            ->setBorderStyle(Border::BORDER_THIN)
            ->setColor(new Color('000000'));

        // --- Titre secondaire ---
        $sheet->mergeCells('A3:F3');
        $sheet->setCellValue('A3', 'Proforma N°' . $proforma['numero'] . ' / LOCATION');
        $sheet->getStyle('A3')->getFont()->setBold(true)->setSize(11);
        $sheet->getStyle('A3')->getAlignment()
            ->setHorizontal(Alignment::HORIZONTAL_CENTER)
            ->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getRowDimension(3)->setRowHeight(40);
        // $sheet->getStyle('A3:F3')->getBorders()->getAllBorders()
        //     ->setBorderStyle(Border::BORDER_THIN)
        //     ->setColor(new \PhpOffice\PhpSpreadsheet\Style\Color('000000'));

        // --- Infos client ---
        $sheet->setCellValue('B4', 'To');
        $sheet->setCellValue('C4', 'HOTEL LES SAVANES KORHOGO');
        $sheet->mergeCells('D4:E4');
        $sheet->setCellValue('D4', 'Claire MALTHET');


        $sheet->setCellValue('B5', 'Attn');
        $sheet->setCellValue('C5', 'Elody DARGA');
        $sheet->mergeCells('D5:E5');
        $sheet->setCellValue('D5', '');

        $sheet->setCellValue('B6', 'Date');
        $sheet->setCellValue('C6', $proforma['date']->format('d/m/Y'));
        $sheet->mergeCells('D6:E6');
        $sheet->setCellValue('D6', '');

        $sheet->getStyle('B4:E6')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getStyle('B4:E6')->getBorders()->getAllBorders()
            ->setBorderStyle(Border::BORDER_THIN)
            ->setColor(new Color('000000'));

        // --- Tableau des sites ---
        $sheet->mergeCells('A7:F7');
        $sheet->setCellValue('A7', 'LOCATION DE SITE 12 MOIS : du 01/01 au 31/12/2025');
        $sheet->mergeCells('A7:E7');
        $sheet->getStyle('A7:E7')->getFont()->setBold(true);
        $sheet->getStyle('A7:E7')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getRowDimension(7)->setRowHeight(30);

        $sheet->setCellValue('C8', 'Descriptif de sites');
        $sheet->mergeCells('D8:E8');
        $sheet->setCellValue('D8', 'F CFA ');
        $sheet->getStyle('C8:E8')->getFont()->setBold(true);
        $sheet->getStyle('D8:E8')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);


        $sheet->mergeCells('C9:E9');
        $sheet->setCellValue('C9', 'LOCATION DE SITE 12 MOIS : du 01/01 au 31/12/2025');
        $sheet->setCellValue('E9', 'F CFA ');
        $sheet->getStyle('C9:E9')->getFont()->setBold(true);
        // Couleur gris
        $sheet->getStyle('C9:E9')->getFill()->setFillType(Fill::FILL_SOLID)
            ->getStartColor()->setARGB('808080');

        $sheet->setCellValue('C10', $proforma['nomSite'] . "\n" . $proforma['codeSite'] . "\nDimensions : " . $proforma['dimensions']);
        $sheet->getStyle('C10')->getAlignment()->setWrapText(true);
        $sheet->mergeCells('D10:E10');
        $sheet->setCellValue('E10', number_format($proforma['prixMensuel'], 0, ',', ' ') . ' F CFA / mois');
        $sheet->getStyle('E10')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getStyle('C10:E10')->getFont()->setSize(10);

        // --- Calculs ---
        $sheet->setCellValue('C11', 'TOTAL HT LOCATION 12 MOIS');
        $sheet->mergeCells('D11:E11');
        $sheet->setCellValue('E11', '= ' . $proforma['prixMensuel'] . '*' . $proforma['dureeMois']);
        $sheet->getStyle('D11:E11')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->setCellValue('C12', 'Remise commerciale de 18%');
        $sheet->mergeCells('D12:E12');
        $sheet->setCellValue('E12', '=D11*0.18');
        $sheet->getStyle('D12:E12')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->setCellValue('C13', 'TOTAL HT Après remise commerciale de 18%');
        $sheet->mergeCells('D13:E13');
        $sheet->setCellValue('E13', '=E11-D12');
        $sheet->getStyle('D13:E13')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->setCellValue('C14', 'TVA 18%');
        $sheet->mergeCells('D14:E14');
        $sheet->setCellValue('E14', '=E13*0.18');
        $sheet->getStyle('D14:E14')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->setCellValue('C15', 'TSP 3%');
        $sheet->mergeCells('D15:E15');
        $sheet->setCellValue('E15', '=E13*0.03');
        $sheet->getStyle('D15:E15')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->setCellValue('C16', 'GRAND TOTAL TTC');
        $sheet->mergeCells('D16:E16');
        $sheet->setCellValue('D16', '=E13+E14+E15');
        $sheet->getStyle('D16:E16')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_RIGHT)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getStyle('C16:E16')->getFont()->setBold(true);
        // Couleur gris
        $sheet->getStyle('C16:E16')->getFill()->setFillType(Fill::FILL_SOLID)
            ->getStartColor()->setARGB('808080');

        // --- Règlement et conditions ---


        $sheet->setCellValue('C17', 'Règlement :');
        $sheet->mergeCells('D17:E17');
        $sheet->setCellValue('D17', 'Par chèque ou virement bancaire');
        $sheet->getStyle('C17')->getFont()->setBold(true)->setSize(10);

        $sheet->getStyle('E17')->getFont()->setSize(10);

        $sheet->mergeCells('C18:E18');
        $sheet->setCellValue('C18', "Adresser svp votre BDC à l'ordre de GLOBAL OUTDOOR SYSTEMS COTE D'IVOIRE SA");
        $sheet->getStyle('C18')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_CENTER)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getStyle('C18')->getFont()->setBold(true)->setSize(10);
        $sheet->mergeCells('B20:E20');
        $sheet->getStyle('B20')->getFont()->setBold(true)->setSize(10);
        $sheet->setCellValue('B20', 'Conditions de règlement : Janvier : 1.91.108F, Avril : 377.036F, Juillet : 377.036F, Novembre : 377.036F');

        // --- Bordures tableau ---
        $sheet->getStyle('C8:E18')->applyFromArray([
            'borders' => [
                'allBorders' => [
                    'borderStyle' => Border::BORDER_THIN,
                    'color' => ['argb' => '000000'],
                ],
            ],
        ]);


        // --- Signature image ---
        $signature = new Drawing();
        $signature->setName('Signature DG');
        $signature->setDescription('Signature de la Directrice Générale');
        $signature->setPath($this->getParameter('kernel.project_dir') . '/public/signature.png'); // chemin vers ton PNG
        $signature->setHeight(50); // hauteur de l'image
        $signature->setCoordinates('B21'); // position au-dessus des cellules C22-C24
        $signature->setOffsetX(10); // optionnel : décalage horizontal
        $signature->setOffsetY(10); // optionnel : décalage vertical
        $signature->setWorksheet($sheet);

        // --- Texte signature ---
        $sheet->setCellValue('B22', 'Claire MALTHET');
        $sheet->setCellValue('B23', 'Directrice Générale');
        $sheet->setCellValue('B24', 'Global Outdoor Systems CI');

        // Alignement centré pour le texte
        $sheet->getStyle('B22:B24')->getAlignment()->setHorizontal(Alignment::HORIZONTAL_LEFT)->setVertical(Alignment::VERTICAL_TOP);

        // --- Pied de page ---
        $sheet->mergeCells('A36:F36');
        $sheet->setCellValue('A36', "GLOBAL OUTDOOR SYSTEMS COTE D'IVOIRE SA\nImmeuble les Elfes, rue du Canal, Bietry, Abidjan - Côte d'Ivoire\nTél : (+225) 27 21 34 05 38\nRCCM 256760 – CC 0040848X");
        $sheet->getStyle('A36')->getAlignment()->setWrapText(true)->setHorizontal(Alignment::HORIZONTAL_CENTER)->setVertical(Alignment::VERTICAL_CENTER);
        $sheet->getRowDimension(36)->setRowHeight(60);
        $sheet->getStyle('A36')->getFont()->setSize(11);

        // Largeur auto des colonnes
        foreach (range('A', 'F') as $col) {
            $sheet->getColumnDimension($col)->setAutoSize(true);
        }

        // Export Excel
        $writer = new Xlsx($spreadsheet);
        $response = new StreamedResponse(function () use ($writer) {
            $writer->save('php://output');
        });

        $filename = 'proforma_' . $proforma['numero'] . '.xlsx';
        $response->headers->set('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        $response->headers->set('Content-Disposition', 'attachment;filename="' . $filename . '"');
        $response->headers->set('Cache-Control', 'max-age=0');

        return $response;
    }
}
