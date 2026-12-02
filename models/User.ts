import mongoose, { Schema, type InferSchemaType } from "mongoose";
import companyProfileSchema from "@/models/companyProfileSchema";

const userSchema = new Schema(
  {
    name: { type: String, required: true, trim: true },
    email: { type: String, required: true, unique: true, trim: true, lowercase: true },
    password: { type: String, required: true, select: false },
    role: {
      type: String,
      enum: ["admin", "sub-user"],
      default: "sub-user",
      required: true,
    },
    companyProfile: {
      type: companyProfileSchema,
      default: () => ({}),
    },
  },
  { timestamps: true },
);

export type UserRecord = InferSchemaType<typeof userSchema>;

const User = mongoose.models.User || mongoose.model("User", userSchema);

export default User;
