import { NextResponse } from "next/server";
import { isCompanyProfile } from "@/lib/company-profile";
import { getSessionUser } from "@/lib/auth";
import connectToDatabase from "@/lib/mongodb";
import User from "@/models/User";

export async function GET(request: Request) {
  const sessionUser = getSessionUser(request);
  if (!sessionUser) {
    return NextResponse.json({ error: "Authentication required." }, { status: 401 });
  }

  try {
    await connectToDatabase();
    const user = await User.findOne({ email: sessionUser.email }).select("companyProfile");
    if (!user) {
      return NextResponse.json({ error: "User not found." }, { status: 404 });
    }

    return NextResponse.json({
      companyProfile: user.companyProfile?.toObject() ?? null,
    });
  } catch (error) {
    console.error("Could not fetch the user's company profile.", error);
    return NextResponse.json({ error: "Could not fetch company profile." }, { status: 500 });
  }
}

export async function POST(request: Request) {
  const sessionUser = getSessionUser(request);
  if (!sessionUser) {
    return NextResponse.json({ error: "Authentication required." }, { status: 401 });
  }

  let payload: unknown;
  try {
    payload = await request.json();
  } catch {
    return NextResponse.json({ error: "Invalid JSON request body." }, { status: 400 });
  }

  const companyProfile =
    typeof payload === "object" && payload !== null
      ? (payload as Record<string, unknown>).companyProfile
      : undefined;
  if (!isCompanyProfile(companyProfile)) {
    return NextResponse.json({ error: "Invalid company profile." }, { status: 400 });
  }

  try {
    await connectToDatabase();
    const user = await User.findOneAndUpdate(
      { email: sessionUser.email },
      { $set: { companyProfile } },
      { new: true, runValidators: true },
    ).select("companyProfile");
    if (!user) {
      return NextResponse.json({ error: "User not found." }, { status: 404 });
    }

    return NextResponse.json({
      companyProfile: user.companyProfile?.toObject() ?? null,
    });
  } catch (error) {
    console.error("Could not save the user's company profile.", error);
    if (error instanceof Error && error.name === "ValidationError") {
      return NextResponse.json({ error: error.message }, { status: 400 });
    }
    return NextResponse.json({ error: "Could not save company profile." }, { status: 500 });
  }
}
