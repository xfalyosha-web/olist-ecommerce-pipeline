const fs = require('fs');
const csv = require('csv-parser');
const ExcelJS = require('exceljs');

// Helper function to load product categories into memory first
function loadProductsMap() {
    return new Promise((resolve) => {
        const productMap = new Map();
        fs.createReadStream('olist_products_dataset.csv')
            .pipe(csv())
            .on('data', (row) => {
                if (row.product_id && row.product_category_name) {
                    productMap.set(row.product_id, row.product_category_name);
                }
            })
            .on('end', () => {
                console.log(`📦 Loaded ${productMap.size} unique products from Olist catalog.`);
                resolve(productMap);
            });
    });
}

async function processOlistDataset() {
    // 1. Load the category lookup map
    const productCategories = await loadProductsMap();

    // 2. Initialize Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Olist Sales Audit');

    // Define columns based on real Olist fields
    worksheet.columns = [
        { header: 'Order ID', key: 'orderId', width: 25 },
        { header: 'Product ID', key: 'productId', width: 25 },
        { header: 'Category Name', key: 'category', width: 25 },
        { header: 'Item Price (BRL)', key: 'price', width: 18 },
        { header: 'Freight Cost (BRL)', key: 'freight', width: 18 },
        { header: 'Total Order Cost', key: 'total', width: 20 },
        { header: 'Shipping Tier', key: 'tier', width: 15 }
    ];

    // Corporate style header (Dark Slate Slate)
    const headerRow = worksheet.getRow(1);
    headerRow.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
    headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '23272A' } };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };
    headerRow.height = 28;

    console.log('⏳ Streaming and joining Olist order items...');
    let processedLines = 0;

    // 3. Stream order items and calculate metrics
    fs.createReadStream('olist_order_items_dataset.csv')
        .pipe(csv())
        .on('data', (row) => {
            processedLines++;

            const orderId = row.order_id;
            const productId = row.product_id;
            
            // Perform relational join in memory
            let category = productCategories.get(productId) || 'Uncategorized';
            category = category.replace(/_/g, ' ').toUpperCase(); // Clean the string

            const price = parseFloat(row.price) || 0.00;
            const freight = parseFloat(row.freight_value) || 0.00;
            const totalCost = price + freight;

            // Operational logistics logic
            let shippingTier = 'STANDARD';
            if (freight > 50.00) shippingTier = 'HEAVY / EXPENSIVE';
            if (freight === 0) shippingTier = 'FREE SHIPPING';

            const newRow = worksheet.addRow({
                orderId: orderId,
                productId: productId,
                category: category,
                price: price,
                freight: freight,
                total: totalCost,
                tier: shippingTier
            });

            // Color-code heavy shipping alerts for operational audits
            if (shippingTier === 'HEAVY / EXPENSIVE') {
                const tierCell = newRow.getCell('tier');
                tierCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2CC' } }; // Soft Yellow
                tierCell.font = { color: { argb: '7F6000' }, bold: true };
            }

            // Apply currency formatting (BRL / General Currency structure)
            newRow.getCell('price').numFmt = 'R$#,##0.00';
            newRow.getCell('freight').numFmt = 'R$#,##0.00';
            newRow.getCell('total').numFmt = 'R$#,##0.00';
            
            // Every 20,000 rows, log progress so you know the script is alive
            if (processedLines % 20000 === 0) {
                console.log(`   Processed ${processedLines} entries...`);
            }
        })
        .on('end', async () => {
            console.log(`✅ Success! Formatted ${processedLines} transactional rows.`);
            console.log('💾 Generating binary Excel workbook layout...');
            await workbook.xlsx.writeFile('Olist_ECommerce_Audit.xlsx');
            console.log('🚀 Project completed successfully! Check "Olist_ECommerce_Audit.xlsx"');
        });
}

processOlistDataset();