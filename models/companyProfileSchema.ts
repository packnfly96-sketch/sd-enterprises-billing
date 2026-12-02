import { Schema } from "mongoose";

const companyProfileSchema = new Schema(
  {
    companyName: { type: String, default: "AGC BILLING" },
    gstin: { type: String, default: "07AAAAA0000A1Z5" },
    address: { type: String, default: "" },
    city: { type: String, default: "Delhi" },
    state: { type: String, default: "Delhi" },
    pincode: { type: String, default: "" },
    phone: { type: String, default: "" },
    email: { type: String, default: "" },
    logo: { type: String, default: "" },
    signature: { type: String, default: "" },
    upiId: { type: String, default: "" },
    bankName: { type: String, default: "" },
    accountNumber: { type: String, default: "" },
    ifscCode: { type: String, default: "" },
    branchName: { type: String, default: "" },
  },
  { _id: false },
);

export default companyProfileSchema;
