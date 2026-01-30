const express = require('express');
const SiteVisit = require('../models/SiteVisit');
const auth = require('../middleware/auth');
const ExcelJS = require('exceljs');

const router = express.Router();

// Create site visit
router.post('/', auth, async (req, res) => {
  try {
    const {
      dateOfVisit,
      clientName,
      leadId,
      purposeOfVisit,
      kmsTravelled,
      pricePerKm,
      fromLocation,
      toLocation,
      foodBillAmount,
      foodBillPurpose,
      otherExpenseAmount,
      otherExpensePurpose
    } = req.body;

    const totalAllowance = (kmsTravelled || 0) * (pricePerKm || 4) +
      (foodBillAmount || 0) +
      (otherExpenseAmount || 0);

    const siteVisit = new SiteVisit({
      userId: req.userId,
      dateOfVisit,
      clientName,
      leadId,
      purposeOfVisit,
      kmsTravelled: kmsTravelled || 0,
      pricePerKm: pricePerKm || 4,
      fromLocation,
      toLocation,
      foodBillAmount: foodBillAmount || 0,
      foodBillPurpose: foodBillPurpose || '',
      otherExpenseAmount: otherExpenseAmount || 0,
      otherExpensePurpose: otherExpensePurpose || '',
      totalAllowance
    });

    await siteVisit.save();

    res.status(201).json({
      message: 'Site visit created successfully',
      siteVisit
    });
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

// Get all site visits for user
router.get('/', auth, async (req, res) => {
  try {
    const siteVisits = await SiteVisit.find({ userId: req.userId }).sort({ dateOfVisit: -1 });
    res.json(siteVisits);
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

// Get site visit by id
router.get('/:id', auth, async (req, res) => {
  try {
    const siteVisit = await SiteVisit.findById(req.params.id);
    if (!siteVisit) {
      return res.status(404).json({ message: 'Site visit not found' });
    }
    if (siteVisit.userId.toString() !== req.userId) {
      return res.status(403).json({ message: 'Unauthorized' });
    }
    res.json(siteVisit);
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

// Update site visit
router.put('/:id', auth, async (req, res) => {
  try {
    let siteVisit = await SiteVisit.findById(req.params.id);
    if (!siteVisit) {
      return res.status(404).json({ message: 'Site visit not found' });
    }
    if (siteVisit.userId.toString() !== req.userId) {
      return res.status(403).json({ message: 'Unauthorized' });
    }

    const {
      dateOfVisit,
      clientName,
      leadId,
      purposeOfVisit,
      kmsTravelled,
      pricePerKm,
      fromLocation,
      toLocation,
      foodBillAmount,
      foodBillPurpose,
      otherExpenseAmount,
      otherExpensePurpose,
      totalAllowance
    } = req.body;

    // Use provided totalAllowance or calculate it
    const calculatedTotal = totalAllowance || (
      (kmsTravelled || 0) * (pricePerKm || 4) +
      (foodBillAmount || 0) +
      (otherExpenseAmount || 0)
    );

    siteVisit = await SiteVisit.findByIdAndUpdate(
      req.params.id,
      {
        dateOfVisit,
        clientName,
        leadId,
        purposeOfVisit,
        kmsTravelled,
        pricePerKm: pricePerKm || 4,
        fromLocation,
        toLocation,
        foodBillAmount: foodBillAmount || 0,
        foodBillPurpose: foodBillPurpose || '',
        otherExpenseAmount: otherExpenseAmount || 0,
        otherExpensePurpose: otherExpensePurpose || '',
        totalAllowance: calculatedTotal,
        updatedAt: Date.now()
      },
      { new: true }
    );

    res.json({
      message: 'Site visit updated successfully',
      siteVisit
    });
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

// Delete site visit
router.delete('/:id', auth, async (req, res) => {
  try {
    const siteVisit = await SiteVisit.findById(req.params.id);
    if (!siteVisit) {
      return res.status(404).json({ message: 'Site visit not found' });
    }
    if (siteVisit.userId.toString() !== req.userId) {
      return res.status(403).json({ message: 'Unauthorized' });
    }

    await SiteVisit.findByIdAndDelete(req.params.id);
    res.json({ message: 'Site visit deleted successfully' });
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

// Export to Excel - Date range
router.post('/export', auth, async (req, res) => {
  try {
    const { fromDate, toDate } = req.body;
    
    let startDate, endDate;
    if (fromDate && toDate) {
      startDate = new Date(fromDate);
      startDate.setHours(0, 0, 0, 0);
      endDate = new Date(toDate);
      endDate.setHours(23, 59, 59, 999);
    } else {
      // Default to current month if no dates provided
      const now = new Date();
      startDate = new Date(now.getFullYear(), now.getMonth(), 1);
      endDate = new Date(now.getFullYear(), now.getMonth() + 1, 0);
    }

    const siteVisits = await SiteVisit.find({
      userId: req.userId,
      dateOfVisit: { $gte: startDate, $lte: endDate }
    }).sort({ dateOfVisit: 1 });

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Site Visits');

    // Format dates for display
    const fromDateStr = new Date(startDate).toLocaleDateString('en-IN');
    const toDateStr = new Date(endDate).toLocaleDateString('en-IN');

    // Row 1: Date range header
    worksheet.addRow([`From: ${fromDateStr}`, '', `To: ${toDateStr}`]);
    worksheet.getRow(1).font = { bold: true, size: 12 };
    worksheet.mergeCells('A1:B1');

    // Row 2: Empty row for spacing
    worksheet.addRow([]);

    // Row 3: Column headers
    const headerRow = worksheet.addRow([
      'Date of Visit', 'Client Name', 'Lead ID', 'Purpose', 'From', 'To',
      'KMs Travelled', 'Travel Allowance', 'Food Bill', 'Members',
      'Other Expenses', 'Other Purpose', 'Total Claimed'
    ]);
    headerRow.font = { bold: true, color: { argb: 'FFFFFF' } };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: '3B82F6' }
    };

    // Set column widths
    worksheet.columns = [
      { width: 15 }, { width: 20 }, { width: 12 }, { width: 25 }, { width: 15 }, { width: 15 },
      { width: 14 }, { width: 16 }, { width: 12 }, { width: 20 },
      { width: 14 }, { width: 20 }, { width: 15 }
    ];

    let totalTravelAllowance = 0;
    let totalFood = 0;
    let totalOther = 0;
    let totalClaimed = 0;

    siteVisits.forEach(visit => {
      const travelAllowance = (visit.kmsTravelled || 0) * (visit.pricePerKm || 4);
      const foodAmount = visit.foodBillAmount || 0;
      const otherAmount = visit.otherExpenseAmount || 0;
      const totalAmount = travelAllowance + foodAmount + otherAmount;

      worksheet.addRow([
        new Date(visit.dateOfVisit).toLocaleDateString('en-IN'),
        visit.clientName,
        visit.leadId,
        visit.purposeOfVisit,
        visit.fromLocation || '',
        visit.toLocation || '',
        visit.kmsTravelled,
        travelAllowance,
        foodAmount,
        visit.foodBillPurpose || '',
        otherAmount,
        visit.otherExpensePurpose || '',
        totalAmount
      ]);

      totalTravelAllowance += travelAllowance;
      totalFood += foodAmount;
      totalOther += otherAmount;
      totalClaimed += totalAmount;
    });

    // Add totals row
    worksheet.addRow([]);
    const totalsRow = worksheet.addRow([
      '', '', '', 'TOTAL', '', '', '',
      totalTravelAllowance, totalFood, '', totalOther, '', totalClaimed
    ]);
    totalsRow.font = { bold: true };
    totalsRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'E5E7EB' }
    };

    const filename = `SiteVisits_${fromDateStr}_to_${toDateStr}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);

    await workbook.xlsx.write(res);
    res.end();
  } catch (error) {
    res.status(500).json({ message: error.message });
  }
});

module.exports = router;
