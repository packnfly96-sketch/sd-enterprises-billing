export type CompanyProfile = {
  companyName: string;
  gstin: string;
  address: string;
  city: string;
  state: string;
  pincode: string;
  phone: string;
  email: string;
  logo: string;
  signature: string;
  upiId: string;
  bankName: string;
  accountNumber: string;
  ifscCode: string;
  branchName: string;
};

const companyProfileFields: (keyof CompanyProfile)[] = [
  "companyName",
  "gstin",
  "address",
  "city",
  "state",
  "pincode",
  "phone",
  "email",
  "logo",
  "signature",
  "upiId",
  "bankName",
  "accountNumber",
  "ifscCode",
  "branchName",
];

export function isCompanyProfile(value: unknown): value is CompanyProfile {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  const profile = value as Record<string, unknown>;
  return companyProfileFields.every((field) => typeof profile[field] === "string");
}
