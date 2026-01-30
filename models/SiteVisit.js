const mongoose = require('mongoose');

const siteVisitSchema = new mongoose.Schema({
  userId: {
    type: mongoose.Schema.Types.ObjectId,
    ref: 'User',
    required: true
  },
  dateOfVisit: {
    type: Date,
    required: true
  },
  clientName: {
    type: String,
    required: true
  },
  leadId: {
    type: String,
    required: true
  },
  purposeOfVisit: {
    type: String,
    required: true
  },
  fromLocation: {
    type: String
  },
  toLocation: {
    type: String
  },
  kmsTravelled: {
    type: Number,
    required: true
  },
  pricePerKm: {
    type: Number,
    default: 4
  },
  foodBillAmount: {
    type: Number,
    default: 0
  },
  foodBillPurpose: {
    type: String
  },
  otherExpenseAmount: {
    type: Number,
    default: 0
  },
  otherExpensePurpose: {
    type: String
  },
  totalAllowance: {
    type: Number,
    required: true
  },
  createdAt: {
    type: Date,
    default: Date.now
  },
  updatedAt: {
    type: Date,
    default: Date.now
  }
});

module.exports = mongoose.model('SiteVisit', siteVisitSchema);
