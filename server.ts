import express from "express";
import type { NextFunction, Request, Response } from "express";
import path from "path";
import { fileURLToPath } from "url";
import dotenv from "dotenv";
import * as XLSX from "xlsx";
import AdmZip from "adm-zip";
import { GoogleGenAI, Type } from "@google/genai";
import { ADMIN_PROVISION_CODE, AgriStore } from "./server/store.ts";
import {
  MainRole,
  OrderStatus,
  PaymentStatus,
  SpecialistType,
} from "./src/types/agriconnect.ts";
import type {
  ChatMessage,
  ChatThread,
  FarmLedgerEntry,
  MultiFarmerOrder,
  PaymentInvoice,
  PaymentMethodType,
  PriceAlertRule,
  ProcurementRfq,
  RfqQuote,
  SpecialistBooking,
  SpecialistService,
  TransportVehicle,
  UserAccount,
} from "./src/types/agriconnect.ts";
import {
  calculateTransportBreakdown,
  matchVehiclesForOrder,
  normalizeBusinessSubcategory,
  normalizeRoleValue,
} from "./src/utils/pricingAndMatching.ts";

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY is not configured in the server environment.");
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        "User-Agent": "aistudio-build",
      },
    },
  });
}

function extractTextFromOfficeZip(buffer: Buffer, ext: string): string {
  try {
    const zip = new AdmZip(buffer);
    const entries = zip.getEntries();
    const xmlTargets = entries
      .filter((e) => {
        if (ext === "docx") return e.entryName === "word/document.xml";
        if (ext === "pptx") return /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName);
        return false;
      })
      .sort((a, b) => a.entryName.localeCompare(b.entryName));

    if (xmlTargets.length === 0) return "";
    const parts = xmlTargets.map((entry) => {
      const xml = entry.getData().toString("utf8");
      return xml
        .replace(/<\/w:p>/g, "\n")
        .replace(/<\/a:p>/g, "\n")
        .replace(/<[^>]+>/g, " ")
        .replace(/\s+/g, " ")
        .trim();
    });
    return parts.filter(Boolean).join("\n\n").slice(0, 24000);
  } catch {
    return "";
  }
}

function extractTextFromSpreadsheet(buffer: Buffer): string {
  try {
    const wb = XLSX.read(buffer, { type: "buffer" });
    const sections: string[] = [];
    for (const sheetName of wb.SheetNames.slice(0, 4)) {
      const sheet = wb.Sheets[sheetName];
      const csv = XLSX.utils.sheet_to_csv(sheet);
      if (csv.trim()) {
        sections.push(`Sheet: ${sheetName}\n${csv.slice(0, 10000)}`);
      }
    }
    return sections.join("\n\n");
  } catch {
    return "";
  }
}

export function createApp(options?: { dbPath?: string }) {
  const app = express();
  const store = new AgriStore(options?.dbPath);

  app.use(express.json({ limit: "25mb" }));

  const requireAdmin = (req: Request, res: Response, next: NextFunction) => {
    const actorId = (req.header("x-user-id") || req.body?.adminUserId) as string | undefined;
    const actor = store.getUserById(actorId);
    if (!actor || (!actor.roles.includes(MainRole.ADMIN) && actor.activeRole !== MainRole.ADMIN)) {
      return res.status(403).json({
        error: "Forbidden: Admin privileges are strictly required for this endpoint.",
      });
    }
    return next();
  };

  app.get("/api/health", (_req, res) => {
    res.json({
      ok: true,
      service: "agriconnect-ai",
      aiConfigured: Boolean(process.env.GEMINI_API_KEY),
      persistentStore: true,
      timestamp: new Date().toISOString(),
    });
  });

  app.get("/api/state", (_req, res) => {
    return res.json({
      state: store.getState(),
      metrics: store.getLiveMetrics(),
    });
  });

  app.get("/api/metrics", (_req, res) => {
    return res.json(store.getLiveMetrics());
  });

  // ---- Auth & Role Management ----
  app.post("/api/auth/login", (req, res) => {
    const { identifier, userId } = req.body ?? {};
    const users = store.getState().users;
    let found: UserAccount | undefined;
    if (userId) {
      found = users.find((u) => u.id === userId);
    } else if (typeof identifier === "string") {
      const clean = identifier.trim().toLowerCase();
      const digitsOnly = clean.replace(/\D/g, "");
      found = users.find(
        (u) =>
          u.email.toLowerCase() === clean ||
          (digitsOnly.length >= 6 && u.phone.replace(/\D/g, "").includes(digitsOnly))
      );
    }
    if (!found) {
      return res.status(404).json({ error: "Account not found." });
    }
    store.save((prev) => ({
      ...prev,
      securityLogs: [
        {
          id: `sec-${Date.now()}`,
          event: "Account Sign-In",
          detail: `Signed in as ${found!.name} (${found!.activeRole})`,
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.securityLogs,
      ].slice(0, 40),
    }));
    return res.json({ user: found });
  });

  const ALLOWED_REGISTRATION_ROLE_INPUTS = new Set<string>([
    MainRole.FARMER,
    MainRole.BUYER,
    MainRole.TRANSPORTER,
    "Others",
    MainRole.BUSINESS,
    MainRole.ADMIN,
  ]);

  app.post("/api/auth/register", (req, res) => {
    const payload = req.body ?? {};
    if (!Array.isArray(payload.roles) || payload.roles.length === 0) {
      return res.status(400).json({
        error: "Role selection is required. Choose one of: Farmer, Buyer, Transporter, Others, or Admin.",
      });
    }

    const rawRoles = payload.roles.map((r: unknown) => String(r ?? "").trim());
    const invalidRole = rawRoles.find((r: string) => !ALLOWED_REGISTRATION_ROLE_INPUTS.has(r));
    if (invalidRole !== undefined) {
      return res.status(400).json({
        error: `Invalid role "${invalidRole}". Allowed roles are: Farmer, Buyer, Transporter, Others, and Admin.`,
      });
    }

    const requestedRoles: MainRole[] = Array.from(
      new Set<MainRole>(rawRoles.map((r: string) => normalizeRoleValue(r)))
    );
    const currentUsers = store.getState().users;

    // CRITICAL: Block unrestricted public Admin self-registration
    let approvingAdmin: UserAccount | undefined;
    if (requestedRoles.includes(MainRole.ADMIN)) {
      if (payload.adminInviteCode !== ADMIN_PROVISION_CODE) {
        return res.status(403).json({
          error:
            "Public Admin registration is disabled. Admin accounts require authorized provisioning or a valid Admin Provisioning Code.",
        });
      }
      const authorizerEmail = String(payload.authorizedByAdminEmail ?? "").trim().toLowerCase();
      if (authorizerEmail) {
        approvingAdmin = currentUsers.find(
          (u) =>
            u.email.toLowerCase() === authorizerEmail &&
            (u.roles.includes(MainRole.ADMIN) || u.activeRole === MainRole.ADMIN)
        );
        if (!approvingAdmin) {
          return res.status(403).json({
            error:
              "Approving existing Admin email was not found or does not hold Admin authorization.",
          });
        }
      }
    }

    const email = String(payload.email ?? "").trim().toLowerCase();
    const phoneDigits = String(payload.phone ?? "").replace(/\D/g, "");
    if (!payload.name || (!email && phoneDigits.length < 6)) {
      return res.status(400).json({ error: "Name and valid email or phone are required." });
    }

    const existing = currentUsers.find(
      (u) =>
        (email && u.email.toLowerCase() === email) ||
        (phoneDigits.length >= 8 && u.phone.replace(/\D/g, "") === phoneDigits)
    );
    if (existing) {
      return res.status(409).json({ error: "An account with this email or mobile number already exists." });
    }

    const primaryRole = requestedRoles[0];
    const requestedBusinessType = String(
      payload.specialistProfile?.specialistType ?? payload.businessType ?? ""
    ).trim();

    if (requestedRoles.includes(MainRole.BUSINESS) && !requestedBusinessType) {
      return res.status(400).json({
        error: "Business Type selection is required when registering under Others.",
      });
    }

    const newId = `usr-${Date.now()}`;
    const refCode = `AGRI-${String(payload.name)
      .replace(/[^A-Za-z]/g, "")
      .toUpperCase()
      .slice(0, 4) || "USER"}${Math.floor(10 + Math.random() * 89)}`;

    const normalizedProfile = requestedBusinessType
      ? {
          specialistType: normalizeBusinessSubcategory(requestedBusinessType),
          businessName: String(
            payload.specialistProfile?.businessName || `${String(payload.name).trim()} · ${requestedBusinessType}`
          ).trim(),
          licenseNumber: String(payload.specialistProfile?.licenseNumber || "REG-AP-DEMO-2026").trim(),
          capacityLabel: String(payload.specialistProfile?.capacityLabel || "Standard Regional Capacity").trim(),
          serviceRadiusKm: Number(payload.specialistProfile?.serviceRadiusKm) || 50,
          verified: Boolean(payload.specialistProfile?.verified),
          onboardedAt:
            String(payload.specialistProfile?.onboardedAt || "").trim() ||
            new Date().toISOString().slice(0, 10),
        }
      : undefined;

    const newUser: UserAccount = {
      id: newId,
      name: String(payload.name).trim(),
      email: String(payload.email || `${newId}@agriconnect.in`).trim(),
      phone: String(payload.phone || "+91 90000 00000").trim(),
      location: String(payload.location || "Vijayawada").trim(),
      district: String(payload.district || "NTR District").trim(),
      stateName: String(payload.stateName || "Andhra Pradesh").trim(),
      coordinates: { x: 40, y: 45, lat: 16.51, lng: 80.65 },
      roles: requestedRoles,
      activeRole: primaryRole,
      transporterAccountType:
        requestedRoles.includes(MainRole.TRANSPORTER)
          ? payload.transporterAccountType || "Individual Vehicle Owner"
          : undefined,
      specialistProfiles: normalizedProfile ? [normalizedProfile] : [],
      activeSpecialistType: normalizedProfile?.specialistType,
      favoriteListingIds: [],
      profilePhotoUrl: payload.profilePhotoUrl,
      phoneVerified: Boolean(payload.phoneVerified),
      emailVerified: Boolean(payload.emailVerified),
      kycVerified: requestedRoles.includes(MainRole.ADMIN),
      kycStatus: requestedRoles.includes(MainRole.ADMIN) ? "Verified" : "Pending",
      kycDocName: payload.kycDocName || "Registration-Verification.pdf",
      referralCode: refCode,
      isDemoAccount: false,
      codeOfConductAccepted: true,
      rating: 5.0,
      joinedAt: new Date().toISOString().slice(0, 10),
    };

    const logDetail = requestedRoles.includes(MainRole.ADMIN)
      ? `${newUser.name} registered as authorized Admin${approvingAdmin ? ` (approved by ${approvingAdmin.email})` : ""}`
      : normalizedProfile
      ? `${newUser.name} registered under Others (${normalizedProfile.specialistType})`
      : `${newUser.name} registered (${primaryRole})`;

    store.save((prev) => ({
      ...prev,
      users: [newUser, ...prev.users],
      securityLogs: [
        {
          id: `sec-${Date.now()}`,
          event: "Account Registered",
          detail: logDetail,
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.securityLogs,
      ].slice(0, 40),
    }));

    return res.status(201).json({ user: newUser });
  });

  app.post("/api/auth/switch-role", (req, res) => {
    const { userId, role, specialistType } = req.body ?? {};
    const targetRole = normalizeRoleValue(role);
    const user = store.getUserById(userId);
    if (!user) return res.status(404).json({ error: "User not found." });
    if (targetRole === MainRole.ADMIN && !user.roles.includes(MainRole.ADMIN)) {
      return res.status(403).json({ error: "Admin role can only be activated by authorized Admins." });
    }
    const nextState = store.save((prev) => ({
      ...prev,
      users: prev.users.map((u) =>
        u.id === userId
          ? {
              ...u,
              roles: u.roles.includes(targetRole) ? u.roles : [...u.roles, targetRole],
              activeRole: targetRole,
              activeSpecialistType: specialistType
                ? normalizeBusinessSubcategory(specialistType)
                : u.activeSpecialistType,
            }
          : u
      ),
    }));
    const updated = nextState.users.find((u) => u.id === userId);
    return res.json({ user: updated });
  });

  // ---- Listings & Reviews ----
  app.post("/api/listings", (req, res) => {
    const payload = req.body ?? {};
    const seller = store.getUserById(payload.sellerId);
    if (!seller) return res.status(404).json({ error: "Seller not found." });
    const listing = {
      id: `lst-${Date.now().toString().slice(-5)}`,
      sellerId: seller.id,
      sellerName: seller.name,
      sellerLocation: `${seller.location}, ${seller.district}`,
      district: payload.district || seller.district,
      stateName: payload.stateName || seller.stateName || "Andhra Pradesh",
      harvestDate: payload.expectedHarvestDate || new Date().toISOString().slice(0, 10),
      availabilityStatus:
        payload.availabilityStatus || (Number(payload.availableQty) > 0 ? "Available" : "Harvest Soon"),
      isDemoListing: false,
      images: payload.images?.length ? payload.images : [payload.imageUrl],
      reviews: [],
      ...payload,
    };
    store.save((prev) => ({ ...prev, listings: [listing, ...prev.listings] }));
    return res.status(201).json({ listing });
  });

  app.patch("/api/listings/:id", (req, res) => {
    const { id } = req.params;
    const updates = req.body ?? {};
    let updatedListing: unknown = null;
    store.save((prev) => ({
      ...prev,
      listings: prev.listings.map((l) => {
        if (l.id !== id) return l;
        const nextQty = updates.availableQty !== undefined ? Number(updates.availableQty) : l.availableQty;
        updatedListing = {
          ...l,
          ...updates,
          availableQty: nextQty,
          availabilityStatus:
            updates.availabilityStatus ?? (nextQty <= 0 ? "Not Available" : l.availabilityStatus ?? "Available"),
        };
        return updatedListing as typeof l;
      }),
    }));
    if (!updatedListing) return res.status(404).json({ error: "Listing not found." });
    return res.json({ listing: updatedListing });
  });

  app.post("/api/listings/:id/reviews", (req, res) => {
    const { id } = req.params;
    const { reviewerId, reviewerName, rating, comment } = req.body ?? {};
    if (!comment || !rating) return res.status(400).json({ error: "Rating and comment are required." });
    const review = {
      id: `rev-${Date.now()}`,
      reviewerId: reviewerId || "anon",
      reviewerName: reviewerName || "Verified Buyer",
      rating: Math.min(5, Math.max(1, Number(rating))),
      comment: String(comment).trim(),
      createdAt: new Date().toISOString().slice(0, 10),
    };
    let found = false;
    store.save((prev) => ({
      ...prev,
      listings: prev.listings.map((l) => {
        if (l.id !== id) return l;
        found = true;
        return { ...l, reviews: [review, ...(l.reviews ?? [])] };
      }),
    }));
    if (!found) return res.status(404).json({ error: "Listing not found." });
    return res.status(201).json({ review });
  });

  // ---- Orders, Matching, Consolidation & Weighment ----
  app.post("/api/orders/checkout", (req, res) => {
    try {
      const result = store.checkoutCartServer(req.body ?? {});
      return res.status(201).json(result);
    } catch (err: unknown) {
      const status = (err as { statusCode?: number }).statusCode || 500;
      const msg = err instanceof Error ? err.message : "Checkout failed.";
      return res.status(status).json({ error: msg });
    }
  });

  app.post("/api/orders/:id/confirm-farmer", (req, res) => {
    const { id } = req.params;
    const { farmerId } = req.body ?? {};
    const nextState = store.save((prev) => ({
      ...prev,
      orders: prev.orders.map((ord) => {
        if (ord.id !== id) return ord;
        const nextItems = ord.items.map((it) =>
          it.farmerId === farmerId ? { ...it, farmerConfirmed: true } : it
        );
        const allConfirmed = nextItems.every((it) => it.farmerConfirmed);
        return {
          ...ord,
          items: nextItems,
          status: allConfirmed ? OrderStatus.PACKED : OrderStatus.CONFIRMED,
          progressPct: allConfirmed ? 42 : 28,
          etaLabel: allConfirmed ? "Ready for transporter dispatch" : "Partial farmer confirmation",
          updatedAt: new Date().toISOString().slice(0, 16).replace("T", " "),
        };
      }),
    }));
    const order = nextState.orders.find((o) => o.id === id);
    if (!order) return res.status(404).json({ error: "Order not found." });
    return res.json({ order });
  });

  app.post("/api/orders/:id/match-vehicle", (req, res) => {
    try {
      const { id } = req.params;
      const { vehicleId, driverId } = req.body ?? {};
      const result = store.matchAndAssignVehicle(id, vehicleId, driverId);
      return res.json(result);
    } catch (err: unknown) {
      const status = (err as { statusCode?: number }).statusCode || 500;
      const msg = err instanceof Error ? err.message : "Vehicle match failed.";
      return res.status(status).json({ error: msg });
    }
  });

  app.post("/api/orders/:id/advance", (req, res) => {
    const { id } = req.params;
    const { targetStatus, deliveryOtp, deliveryProofPhotoUrl } = req.body ?? {};
    const order = store.getState().orders.find((o) => o.id === id);
    if (!order) return res.status(404).json({ error: "Order not found." });

    const sequence: OrderStatus[] = [
      OrderStatus.PLACED,
      OrderStatus.CONFIRMED,
      OrderStatus.PACKED,
      OrderStatus.TRANSPORTER_ASSIGNED,
      OrderStatus.IN_TRANSIT,
      OrderStatus.DELIVERED,
      OrderStatus.SETTLED,
    ];
    const idx = sequence.indexOf(order.status);
    const nextStatus: OrderStatus =
      targetStatus && sequence.includes(targetStatus)
        ? targetStatus
        : sequence[Math.min(sequence.length - 1, idx + 1)];

    if (nextStatus === OrderStatus.DELIVERED && deliveryOtp && order.deliveryOtp && deliveryOtp !== order.deliveryOtp) {
      return res.status(400).json({ error: "Invalid delivery OTP. Please confirm OTP with Buyer." });
    }

    const progressMap: Record<OrderStatus, number> = {
      [OrderStatus.PLACED]: 14,
      [OrderStatus.CONFIRMED]: 28,
      [OrderStatus.PACKED]: 42,
      [OrderStatus.TRANSPORTER_ASSIGNED]: 56,
      [OrderStatus.IN_TRANSIT]: 74,
      [OrderStatus.DELIVERED]: 94,
      [OrderStatus.SETTLED]: 100,
    };

    const nextState = store.save((prev) => ({
      ...prev,
      orders: prev.orders.map((o) =>
        o.id === id
          ? {
              ...o,
              status: nextStatus,
              progressPct: progressMap[nextStatus],
              deliveryOtpVerified:
                nextStatus === OrderStatus.DELIVERED || nextStatus === OrderStatus.SETTLED
                  ? true
                  : o.deliveryOtpVerified,
              deliveryProofPhotoUrl: deliveryProofPhotoUrl ?? o.deliveryProofPhotoUrl,
              deliveredAt:
                nextStatus === OrderStatus.DELIVERED
                  ? new Date().toISOString().slice(0, 16).replace("T", " ")
                  : o.deliveredAt,
              etaLabel:
                nextStatus === OrderStatus.SETTLED || nextStatus === OrderStatus.DELIVERED
                  ? "Delivered & reconciled (Tracking stopped)"
                  : "Shipment progressing on route (DEMO GPS)",
              items:
                nextStatus === OrderStatus.SETTLED
                  ? o.items.map((it) => ({ ...it, settlementStatus: "Settled" }))
                  : o.items,
              updatedAt: new Date().toISOString().slice(0, 16).replace("T", " "),
            }
          : o
      ),
      vehicles:
        nextStatus === OrderStatus.DELIVERED || nextStatus === OrderStatus.SETTLED
          ? prev.vehicles.map((v) =>
              v.id === order.vehicleId || v.registrationNumber === order.vehicleNumber
                ? { ...v, available: true }
                : v
            )
          : prev.vehicles,
      invoices:
        nextStatus === OrderStatus.SETTLED
          ? prev.invoices.map((inv) =>
              inv.orderId === id && inv.status === PaymentStatus.ESCROW
                ? { ...inv, status: PaymentStatus.PAID }
                : inv
            )
          : prev.invoices,
    }));

    return res.json({ order: nextState.orders.find((o) => o.id === id) });
  });

  app.post("/api/weighments", (req, res) => {
    const { orderId, pickupWeightKg, deliveredWeightKg, recordedBy, deliveryPhotoUrl, notes } = req.body ?? {};
    const order = store.getState().orders.find((o) => o.id === orderId);
    if (!order) return res.status(404).json({ error: "Order not found." });

    const pWt = Number(pickupWeightKg);
    const dWt = Number(deliveredWeightKg);
    const diffKg = Number((dWt - pWt).toFixed(2));
    const shortagePct = pWt > 0 ? Number((((pWt - dWt) / pWt) * 100).toFixed(2)) : 0;
    const disputeTriggered = dWt < pWt && shortagePct > 2;

    const slip = {
      id: `WGH-${Date.now().toString().slice(-4)}`,
      orderId,
      slipNumber: `APMC-WGH-${Math.floor(10000 + Math.random() * 89999)}`,
      pickupWeightKg: pWt,
      deliveredWeightKg: dWt,
      diffKg,
      shortagePct: Math.max(0, shortagePct),
      recordedBy: recordedBy || "Receiving Operator",
      recordedAt: new Date().toISOString().slice(0, 16).replace("T", " "),
      deliveryPhotoUrl,
      disputeTriggered,
      notes: notes || (disputeTriggered ? "Weight shortage exceeds 2% tolerance — dispute flagged" : "Verified"),
    };

    const nextState = store.save((prev) => ({
      ...prev,
      weighments: [slip, ...prev.weighments],
      invoices: disputeTriggered
        ? prev.invoices.map((inv) =>
            inv.orderId === orderId
              ? {
                  ...inv,
                  status: PaymentStatus.REFUND_REQUESTED,
                  refundType: "Partial Refund",
                  refundReason: `Weighment shortage: pickup ${pWt} kg vs delivered ${dWt} kg (${Math.abs(diffKg)} kg short)`,
                  damagedQty: Math.abs(diffKg),
                  refundAmount: Math.round((Math.abs(diffKg) / Math.max(1, pWt)) * inv.subtotal),
                  evidencePhotoUrl: deliveryPhotoUrl,
                  refundDecisionNote: "Auto-flagged by digital weighment discrepancy check",
                }
              : inv
          )
        : prev.invoices,
    }));

    return res.status(201).json({
      slip,
      invoice: nextState.invoices.find((i) => i.orderId === orderId),
    });
  });

  // ---- Vehicles, Drivers & Pricing ----
  app.post("/api/vehicles", (req, res) => {
    const payload = req.body ?? {};
    const reg = String(payload.registrationNumber ?? "").trim().toUpperCase();
    if (!reg || !payload.vehicleModel) {
      return res.status(400).json({ error: "Registration number and vehicle model are required." });
    }
    const duplicate = store.getState().vehicles.find((v) => v.registrationNumber.toUpperCase() === reg);
    if (duplicate) {
      return res.status(409).json({ error: `Vehicle ${reg} is already registered.` });
    }
    const newVehicle: TransportVehicle = {
      id: `veh-${Date.now().toString().slice(-4)}`,
      driverId: payload.driverId || "usr-transporter-1",
      driverName: payload.driverName || "Transporter Owner",
      ownerTransporterId: payload.ownerTransporterId || payload.driverId || "usr-transporter-1",
      assignedDriverId: payload.assignedDriverId,
      assignedDriverName: payload.assignedDriverName,
      vehicleModel: payload.vehicleModel,
      vehicleCategory: payload.vehicleCategory || "Light Commercial Vehicle (LCV)",
      registrationNumber: reg,
      capacityKg: Number(payload.capacityKg) || 3500,
      volumeCapacityCbm: Number(payload.volumeCapacityCbm) || 14,
      refrigerated: Boolean(payload.refrigerated),
      targetTempC: payload.refrigerated ? Number(payload.targetTempC ?? 3.0) : undefined,
      currentTempC: payload.refrigerated ? Number(payload.targetTempC ?? 3.0) : undefined,
      tempSuitability: payload.tempSuitability || "Standard Agricultural Freight",
      cargoCompatibility: Array.isArray(payload.cargoCompatibility)
        ? payload.cargoCompatibility
        : ["General"],
      coverageArea: payload.coverageArea || "NTR – Krishna – Eluru",
      insuranceValidTill: payload.insuranceValidTill || "2027-06-30",
      fitnessValidTill: payload.fitnessValidTill || "2027-06-30",
      pollutionValidTill: payload.pollutionValidTill || "2027-03-30",
      photos: payload.photos ?? [],
      maintenancePeriods: [],
      isDemoVehicle: false,
      available: true,
      region: payload.region || "NTR District",
      safetyCheckedAt: new Date().toISOString().slice(0, 16).replace("T", " "),
      fatigueHoursLogged: 0,
      coordinates: { x: 45, y: 50, lat: 16.51, lng: 80.65 },
    };
    store.save((prev) => ({ ...prev, vehicles: [newVehicle, ...prev.vehicles] }));
    return res.status(201).json({ vehicle: newVehicle });
  });

  app.post("/api/vehicles/:id/maintenance", (req, res) => {
    const { id } = req.params;
    const { startDate, endDate, reason } = req.body ?? {};
    if (!startDate || !endDate) return res.status(400).json({ error: "Start and end dates required." });
    const block = {
      id: `mnt-${Date.now()}`,
      startDate,
      endDate,
      reason: reason || "Scheduled preventive maintenance",
    };
    let updated: TransportVehicle | undefined;
    store.save((prev) => ({
      ...prev,
      vehicles: prev.vehicles.map((v) => {
        if (v.id !== id) return v;
        updated = { ...v, maintenancePeriods: [...(v.maintenancePeriods ?? []), block] };
        return updated;
      }),
    }));
    if (!updated) return res.status(404).json({ error: "Vehicle not found." });
    return res.status(201).json({ vehicle: updated });
  });

  app.post("/api/drivers", (req, res) => {
    const payload = req.body ?? {};
    if (!payload.name || !payload.licenseNumber || !payload.transporterId) {
      return res.status(400).json({ error: "Driver name, license number, and transporterId are required." });
    }
    const duplicate = store
      .getState()
      .drivers.find((d) => d.licenseNumber.toLowerCase() === String(payload.licenseNumber).toLowerCase());
    if (duplicate) {
      return res.status(409).json({ error: "A driver with this license number is already enrolled." });
    }
    const driver = {
      id: `drv-${Date.now().toString().slice(-4)}`,
      transporterId: payload.transporterId,
      name: String(payload.name).trim(),
      phone: String(payload.phone || "+91 90000 12345").trim(),
      licenseNumber: String(payload.licenseNumber).trim().toUpperCase(),
      licenseValidTill: payload.licenseValidTill || "2030-12-31",
      verified: true,
      assignedVehicleId: payload.assignedVehicleId,
      status: "On Duty" as const,
      workspaceCode: `DRV-${Math.floor(200 + Math.random() * 799)}`,
      tripEarningsInr: 0,
      isDemoDriver: false,
    };
    store.save((prev) => ({
      ...prev,
      drivers: [driver, ...prev.drivers],
      vehicles: payload.assignedVehicleId
        ? prev.vehicles.map((v) =>
            v.id === payload.assignedVehicleId
              ? { ...v, assignedDriverId: driver.id, assignedDriverName: driver.name }
              : v
          )
        : prev.vehicles,
    }));
    return res.status(201).json({ driver });
  });

  app.get("/api/driver/workspace/:driverId", (req, res) => {
    const data = store.getDriverWorkspaceData(req.params.driverId);
    if (!data) return res.status(404).json({ error: "Driver not found." });
    return res.json(data);
  });

  app.post("/api/driver/delivery-update", (req, res) => {
    const { driverId, orderId, action, otpCode, proofPhotoUrl } = req.body ?? {};
    const driver = store.getState().drivers.find((d) => d.id === driverId);
    if (!driver) return res.status(404).json({ error: "Driver not found." });
    const order = store.getState().orders.find((o) => o.id === orderId);
    if (!order) return res.status(404).json({ error: "Assigned order not found." });
    if (order.assignedDriverId && order.assignedDriverId !== driverId && order.vehicleId !== driver.assignedVehicleId) {
      return res.status(403).json({ error: "Forbidden: Drivers can only update their own assigned orders." });
    }
    if (action === "deliver") {
      if (order.deliveryOtp && otpCode && otpCode !== order.deliveryOtp) {
        return res.status(400).json({ error: "Incorrect Buyer Delivery OTP." });
      }
      store.save((prev) => ({
        ...prev,
        orders: prev.orders.map((o) =>
          o.id === orderId
            ? {
                ...o,
                status: OrderStatus.DELIVERED,
                progressPct: 95,
                deliveryOtpVerified: true,
                deliveryProofPhotoUrl: proofPhotoUrl || o.deliveryProofPhotoUrl,
                deliveredAt: new Date().toISOString().slice(0, 16).replace("T", " "),
                etaLabel: "Delivered via Driver Workspace (Tracking stopped)",
              }
            : o
        ),
        drivers: prev.drivers.map((d) =>
          d.id === driverId
            ? {
                ...d,
                status: "On Duty",
                tripEarningsInr: d.tripEarningsInr + Math.max(350, Math.round((order.transportFee ?? 1200) * 0.45)),
              }
            : d
        ),
        vehicles: prev.vehicles.map((v) =>
          v.id === order.vehicleId ? { ...v, available: true } : v
        ),
      }));
    } else {
      store.save((prev) => ({
        ...prev,
        orders: prev.orders.map((o) =>
          o.id === orderId
            ? { ...o, status: OrderStatus.IN_TRANSIT, progressPct: 72, etaLabel: "Pickup confirmed by Driver" }
            : o
        ),
        drivers: prev.drivers.map((d) => (d.id === driverId ? { ...d, status: "On Trip" } : d)),
      }));
    }
    return res.json({ workspace: store.getDriverWorkspaceData(driverId) });
  });

  app.put("/api/pricing-rules/:vehicleCategory", (req, res) => {
    const vehicleCategory = decodeURIComponent(req.params.vehicleCategory);
    const updates = req.body ?? {};
    let updatedRule: unknown = null;
    store.save((prev) => ({
      ...prev,
      pricingRules: prev.pricingRules.map((r) => {
        if (r.vehicleCategory !== vehicleCategory) return r;
        updatedRule = { ...r, ...updates };
        return updatedRule as typeof r;
      }),
    }));
    if (!updatedRule) return res.status(404).json({ error: "Pricing rule not found." });
    return res.json({ rule: updatedRule });
  });

  app.patch("/api/vehicles/:id", (req, res) => {
    const { id } = req.params;
    const updates = req.body ?? {};
    let updatedVehicle: TransportVehicle | undefined;
    store.save((prev) => {
      const nextVehicles = prev.vehicles.map((v): TransportVehicle => {
        if (v.id !== id) return v;
        const nextVeh: TransportVehicle = { ...v, ...updates };
        updatedVehicle = nextVeh;
        return nextVeh;
      });
      const currentTemp =
        updates.currentTempC !== undefined ? Number(updates.currentTempC) : undefined;
      const alertMax = prev.settings.coldChainAlertMaxC ?? 5.0;
      const shouldLogTempAlert =
        currentTemp !== undefined && currentTemp > alertMax && updatedVehicle;
      return {
        ...prev,
        vehicles: nextVehicles,
        incidents: shouldLogTempAlert
          ? [
              {
                id: `INC-${Date.now().toString().slice(-4)}`,
                reporterName: updatedVehicle!.driverName,
                category: "Cold-Chain Excursion" as const,
                description: `${updatedVehicle!.vehicleModel} (${updatedVehicle!.registrationNumber}) chamber temperature reached ${currentTemp!.toFixed(1)}°C (above ${alertMax}°C limit).`,
                status: "Open" as const,
                createdAt: new Date().toISOString().slice(0, 16).replace("T", " "),
              },
              ...prev.incidents,
            ]
          : prev.incidents,
      };
    });
    if (!updatedVehicle) return res.status(404).json({ error: "Vehicle not found." });
    return res.json({ vehicle: updatedVehicle });
  });

  // ---- Buyer Procurement RFQs & Seller Quotes ----
  app.get("/api/rfqs", (_req, res) => {
    return res.json({ rfqs: store.getState().rfqs });
  });

  app.post("/api/rfqs", (req, res) => {
    const payload = req.body ?? {};
    const buyer = store.getUserById(payload.buyerId);
    if (!buyer) return res.status(404).json({ error: "Buyer account not found." });
    if (
      !buyer.roles.includes(MainRole.BUYER) &&
      buyer.activeRole !== MainRole.BUYER &&
      buyer.activeRole !== MainRole.ADMIN
    ) {
      return res.status(403).json({ error: "Only Buyers or Admins can post procurement RFQs." });
    }
    if (!payload.title || !Number(payload.quantity) || !Number(payload.targetPricePerUnit)) {
      return res.status(400).json({ error: "Title, quantity, and target price are required." });
    }
    const rfq: ProcurementRfq = {
      id: `RFQ-2026-${Math.floor(200 + Math.random() * 799)}`,
      buyerId: buyer.id,
      buyerName: buyer.name,
      buyerDistrict: buyer.district,
      title: String(payload.title).trim(),
      category: String(payload.category || "Vegetables").trim(),
      quantity: Number(payload.quantity),
      unit: String(payload.unit || "kg").trim(),
      targetPricePerUnit: Number(payload.targetPricePerUnit),
      deliveryLocation: String(payload.deliveryLocation || `${buyer.location}, ${buyer.district}`).trim(),
      neededByDate: String(payload.neededByDate || "2026-11-30").trim(),
      coldChainRequired: Boolean(payload.coldChainRequired),
      notes: String(payload.notes || "").trim(),
      status: "Open",
      createdAt: new Date().toISOString().slice(0, 10),
      quotes: [],
    };
    store.save((prev) => ({
      ...prev,
      rfqs: [rfq, ...prev.rfqs],
    }));
    return res.status(201).json({ rfq });
  });

  app.post("/api/rfqs/:id/quotes", (req, res) => {
    const { id } = req.params;
    const payload = req.body ?? {};
    const rfq = store.getState().rfqs.find((r) => r.id === id);
    if (!rfq) return res.status(404).json({ error: "RFQ not found." });
    if (rfq.status !== "Open") {
      return res.status(400).json({ error: "This RFQ is no longer accepting quotes." });
    }
    const seller = store.getUserById(payload.sellerId);
    if (!seller) return res.status(404).json({ error: "Seller account not found." });
    if (!Number(payload.offeredPricePerUnit) || !Number(payload.offeredQty)) {
      return res.status(400).json({ error: "Offered price and quantity must be positive numbers." });
    }

    const quote: RfqQuote = {
      id: `QT-${Date.now().toString().slice(-5)}`,
      rfqId: rfq.id,
      sellerId: seller.id,
      sellerName: seller.name,
      sellerRole: seller.activeRole,
      sellerDistrict: seller.district,
      offeredPricePerUnit: Number(payload.offeredPricePerUnit),
      offeredQty: Number(payload.offeredQty),
      deliveryIncluded: Boolean(payload.deliveryIncluded),
      notes: String(payload.notes || "Ready for dispatch with digital weighment").trim(),
      submittedAt: new Date().toISOString().slice(0, 16).replace("T", " "),
      status: "Submitted",
    };

    const nextState = store.save((prev) => ({
      ...prev,
      rfqs: prev.rfqs.map((r) => (r.id === id ? { ...r, quotes: [quote, ...r.quotes] } : r)),
    }));
    return res.status(201).json({
      quote,
      rfq: nextState.rfqs.find((r) => r.id === id),
    });
  });

  app.post("/api/rfqs/:id/accept-quote", (req, res) => {
    const { id } = req.params;
    const { quoteId, buyerId } = req.body ?? {};
    const rfq = store.getState().rfqs.find((r) => r.id === id);
    if (!rfq) return res.status(404).json({ error: "RFQ not found." });
    if (rfq.status !== "Open") return res.status(400).json({ error: "RFQ has already been awarded." });
    if (buyerId && rfq.buyerId !== buyerId) {
      const actor = store.getUserById(buyerId);
      if (!actor || actor.activeRole !== MainRole.ADMIN) {
        return res.status(403).json({ error: "Only the posting Buyer or an Admin can award this RFQ." });
      }
    }
    const quote = rfq.quotes.find((q) => q.id === quoteId);
    if (!quote) return res.status(404).json({ error: "Quote not found." });

    const subtotal = Math.round(quote.offeredPricePerUnit * quote.offeredQty);
    const fee = Math.min(300, Math.round(subtotal * 0.0075));
    const defaultRule = store.getState().pricingRules[0];
    const transportBreakdown = calculateTransportBreakdown(defaultRule, {
      distanceKm: 45,
      weightKg: quote.offeredQty,
      requiresRefrigeration: rfq.coldChainRequired,
    });
    const orderId = `ORD-RFQ-${Math.floor(1000 + Math.random() * 8999)}`;
    const deliveryOtp = String(Math.floor(1000 + Math.random() * 8999));

    const nowStamp = new Date().toISOString().slice(0, 16).replace("T", " ");
    const newOrder: MultiFarmerOrder = {
      id: orderId,
      buyerId: rfq.buyerId,
      buyerName: rfq.buyerName,
      destination: rfq.deliveryLocation,
      destinationDistrict: rfq.buyerDistrict,
      scheduledDate: rfq.neededByDate,
      items: [
        {
          listingId: rfq.id,
          title: `${rfq.title} (Awarded Quote)`,
          farmerId: quote.sellerId,
          farmerName: quote.sellerName,
          farmerDistrict: quote.sellerDistrict,
          quantity: quote.offeredQty,
          unit: rfq.unit,
          weightKg: quote.offeredQty,
          unitPrice: quote.offeredPricePerUnit,
          subtotal,
          farmerConfirmed: true,
          portionFee: fee,
          settlementStatus: "In Escrow",
        },
      ],
      totalAmount: subtotal,
      totalWeightKg: quote.offeredQty,
      platformFee: fee,
      transportFee: quote.deliveryIncluded ? 0 : transportBreakdown.subtotalTransport,
      gstAmount: quote.deliveryIncluded ? 0 : transportBreakdown.gstAmount,
      status: OrderStatus.CONFIRMED,
      progressPct: 30,
      etaLabel: "RFQ Quote Awarded — preparing batch for pickup",
      coldChainRequired: rfq.coldChainRequired,
      isMultiFarmerPool: false,
      deliveryOtp,
      deliveryOtpVerified: false,
      createdAt: nowStamp,
      updatedAt: nowStamp,
    };

    const newInvoice: PaymentInvoice = {
      id: `pay-${Date.now()}`,
      invoiceNumber: `INV-2026-${Math.floor(8900 + Math.random() * 999)}`,
      transactionId: `TXN-${Math.floor(10000 + Math.random() * 89999)}-DEMO`,
      orderId,
      payerId: rfq.buyerId,
      payerName: rfq.buyerName,
      payeeId: quote.sellerId,
      payeeName: quote.sellerName,
      subtotal,
      transportCharges: quote.deliveryIncluded ? 0 : transportBreakdown.subtotalTransport,
      charges: fee,
      platformCommission: 0,
      taxGst: quote.deliveryIncluded ? 0 : transportBreakdown.gstAmount,
      gstRuleNote: quote.deliveryIncluded
        ? "Seller-included transport; 0% agri produce GST"
        : "5% GTA GST on transport; 0% agri produce",
      total:
        subtotal +
        fee +
        (quote.deliveryIncluded ? 0 : transportBreakdown.totalTransportPayable),
      method: "Escrow Bank Transfer",
      status: PaymentStatus.ESCROW,
      issuedAt: new Date().toISOString().slice(0, 10),
      shareToken: `SHR-RFQ-${Date.now().toString().slice(-4)}`,
    };

    const nextState = store.save((prev) => ({
      ...prev,
      rfqs: prev.rfqs.map((r) =>
        r.id === id
          ? {
              ...r,
              status: "Awarded",
              awardedQuoteId: quote.id,
              awardedOrderId: orderId,
              quotes: r.quotes.map((q) => ({
                ...q,
                status: q.id === quote.id ? "Accepted" : "Declined",
              })),
            }
          : r
      ),
      orders: [newOrder, ...prev.orders],
      invoices: [newInvoice, ...prev.invoices],
    }));

    return res.status(201).json({
      rfq: nextState.rfqs.find((r) => r.id === id),
      order: newOrder,
      invoice: newInvoice,
    });
  });

  // ---- Crop Price Alerts ----
  app.post("/api/price-alerts", (req, res) => {
    const payload = req.body ?? {};
    if (!payload.userId || !payload.cropKeyword || !Number(payload.maxPricePerUnit)) {
      return res.status(400).json({ error: "User, crop keyword, and target max price are required." });
    }
    const alert: PriceAlertRule = {
      id: `ALT-${Date.now().toString().slice(-5)}`,
      userId: String(payload.userId),
      cropKeyword: String(payload.cropKeyword).trim(),
      category: String(payload.category || "All"),
      maxPricePerUnit: Number(payload.maxPricePerUnit),
      unit: String(payload.unit || "kg"),
      district: payload.district ? String(payload.district) : undefined,
      active: true,
      createdAt: new Date().toISOString().slice(0, 10),
    };
    store.save((prev) => ({
      ...prev,
      priceAlerts: [alert, ...prev.priceAlerts],
    }));
    return res.status(201).json({ alert });
  });

  app.delete("/api/price-alerts/:id", (req, res) => {
    const { id } = req.params;
    store.save((prev) => ({
      ...prev,
      priceAlerts: prev.priceAlerts.filter((a) => a.id !== id),
    }));
    return res.json({ deleted: true });
  });

  // ---- Specialist Services & Bookings ----
  app.post("/api/services", (req, res) => {
    const payload = req.body ?? {};
    const provider = store.getUserById(payload.specialistId);
    if (!provider || !payload.title) {
      return res.status(400).json({ error: "Valid service provider and title are required." });
    }
    const service: SpecialistService = {
      id: payload.id || `srv-${Date.now()}`,
      specialistId: provider.id,
      specialistName: payload.specialistName || provider.name,
      specialistType: normalizeBusinessSubcategory(payload.specialistType),
      title: String(payload.title).trim(),
      rateLabel: String(payload.rateLabel || "INR 1,000 / Unit"),
      rateAmount: Number(payload.rateAmount) || 1000,
      capacityInfo: String(payload.capacityInfo || "Regional service"),
      location: String(payload.location || `${provider.location}, ${provider.district}`),
      district: String(payload.district || provider.district),
      availabilityLabel: String(payload.availabilityLabel || "Available"),
      description: String(payload.description || "Verified business service."),
      imageUrl: String(payload.imageUrl || "/assets/images/agri_specialist_agronomy_1794542167006.jpg"),
      isDemoService: false,
    };
    store.save((prev) => ({
      ...prev,
      services: [service, ...prev.services],
    }));
    return res.status(201).json({ service });
  });

  app.post("/api/bookings", (req, res) => {
    const payload = req.body ?? {};
    const srv = store.getState().services.find((s) => s.id === payload.serviceId);
    const requester = store.getUserById(payload.requesterId);
    if (!srv || !requester) {
      return res.status(404).json({ error: "Service or requester not found." });
    }
    const qty = Math.max(1, Number(payload.quantityOrHours) || 1);
    const bookingId = payload.id || `BKG-2026-${Math.floor(400 + Math.random() * 590)}`;
    const totalAmount = Math.round(srv.rateAmount * qty);
    const serviceCharge = 25;
    const taxGst = Math.round(totalAmount * 0.05);

    const booking: SpecialistBooking = {
      id: bookingId,
      serviceId: srv.id,
      serviceTitle: srv.title,
      specialistType: srv.specialistType,
      specialistId: srv.specialistId,
      specialistName: srv.specialistName,
      requesterId: requester.id,
      requesterName: requester.name,
      scheduledDate: String(payload.scheduledDate || new Date().toISOString().slice(0, 10)),
      quantityOrHours: qty,
      totalAmount,
      status: "Requested",
      notes: String(payload.notes || "").trim(),
    };

    const invoice: PaymentInvoice = {
      id: `pay-${Date.now()}`,
      invoiceNumber: `INV-2026-${Math.floor(8900 + Math.random() * 999)}`,
      transactionId: `TXN-${Math.floor(10000 + Math.random() * 89999)}-DEMO`,
      bookingId,
      payerId: requester.id,
      payerName: requester.name,
      payeeId: srv.specialistId,
      payeeName: srv.specialistName,
      subtotal: totalAmount,
      charges: serviceCharge,
      platformCommission: serviceCharge,
      taxGst,
      gstRuleNote: "5% GST Agricultural Business Service",
      total: totalAmount + serviceCharge + taxGst,
      method: (payload.method as PaymentMethodType) || "Escrow Bank Transfer",
      status: PaymentStatus.PENDING,
      issuedAt: new Date().toISOString().slice(0, 10),
      shareToken: `SHR-BKG-${Date.now().toString().slice(-4)}`,
    };

    store.save((prev) => ({
      ...prev,
      bookings: [booking, ...prev.bookings],
      invoices: [invoice, ...prev.invoices],
    }));

    return res.status(201).json({ booking, invoice });
  });

  app.patch("/api/bookings/:id", (req, res) => {
    const { id } = req.params;
    const { status } = req.body ?? {};
    let updated: SpecialistBooking | undefined;
    store.save((prev) => ({
      ...prev,
      bookings: prev.bookings.map((b) => {
        if (b.id !== id) return b;
        updated = { ...b, status };
        return updated;
      }),
    }));
    if (!updated) return res.status(404).json({ error: "Booking not found." });
    return res.json({ booking: updated });
  });

  // ---- Farm Profit Ledger ----
  app.post("/api/ledger", (req, res) => {
    const payload = req.body ?? {};
    if (!payload.farmerId || !payload.cropOrActivity || !Number(payload.amount)) {
      return res.status(400).json({ error: "Farmer, activity, and positive amount are required." });
    }
    const entry: FarmLedgerEntry = {
      id: payload.id || `led-${Date.now()}`,
      farmerId: String(payload.farmerId),
      date: String(payload.date || new Date().toISOString().slice(0, 10)),
      cropOrActivity: String(payload.cropOrActivity).trim(),
      type: payload.type === "Income" ? "Income" : "Expense",
      category: String(payload.category || "Other"),
      season: payload.season,
      acres: payload.acres !== undefined ? Number(payload.acres) : undefined,
      harvestQtyKg: payload.harvestQtyKg !== undefined ? Number(payload.harvestQtyKg) : undefined,
      remainingStockKg:
        payload.remainingStockKg !== undefined ? Number(payload.remainingStockKg) : undefined,
      amount: Number(payload.amount),
      notes: String(payload.notes || "").trim(),
    };
    store.save((prev) => ({
      ...prev,
      ledger: [entry, ...prev.ledger],
    }));
    return res.status(201).json({ entry });
  });

  app.delete("/api/ledger/:id", (req, res) => {
    const { id } = req.params;
    store.save((prev) => ({
      ...prev,
      ledger: prev.ledger.filter((l) => l.id !== id),
    }));
    return res.json({ deleted: true });
  });

  // ---- Payments & Refunds ----
  app.post("/api/invoices/:id/pay", (req, res) => {
    const { id } = req.params;
    const { method, simulateFailure } = req.body ?? {};
    let updated: PaymentInvoice | undefined;
    store.save((prev) => ({
      ...prev,
      invoices: prev.invoices.map((inv) => {
        if (inv.id !== id) return inv;
        updated = {
          ...inv,
          method: method || inv.method,
          status: simulateFailure ? PaymentStatus.FAILED : PaymentStatus.PAID,
          transactionId: `TXN-${Math.floor(10000 + Math.random() * 89999)}-DEMO`,
        };
        return updated;
      }),
    }));
    if (!updated) return res.status(404).json({ error: "Invoice not found." });
    return res.json({ invoice: updated });
  });

  app.post("/api/invoices/:id/refund", (req, res) => {
    const { id } = req.params;
    const { reason, refundType, damagedQty, refundAmount, evidencePhotoUrl } = req.body ?? {};
    if (!reason || !refundType) {
      return res.status(400).json({ error: "Refund type and reason are required." });
    }
    let updated: PaymentInvoice | undefined;
    store.save((prev) => ({
      ...prev,
      invoices: prev.invoices.map((inv) => {
        if (inv.id !== id) return inv;
        updated = {
          ...inv,
          status: PaymentStatus.REFUND_REQUESTED,
          refundReason: String(reason).trim(),
          refundType,
          damagedQty: damagedQty !== undefined ? Number(damagedQty) : inv.damagedQty,
          refundAmount: refundAmount !== undefined ? Number(refundAmount) : inv.refundAmount,
          evidencePhotoUrl: evidencePhotoUrl || inv.evidencePhotoUrl,
          refundDecisionNote: "Under escrow review — unrelated farmers remain protected",
        };
        return updated;
      }),
    }));
    if (!updated) return res.status(404).json({ error: "Invoice not found." });
    return res.json({ invoice: updated });
  });

  // ---- Direct Chats & Messages ----
  app.post("/api/threads", (req, res) => {
    const { participantIds = [], title, relatedOrderId } = req.body ?? {};
    if (!Array.isArray(participantIds) || participantIds.length < 2) {
      return res.status(400).json({ error: "At least two participants are required." });
    }
    const existing = store.getState().threads.find(
      (th) =>
        participantIds.every((pid: string) => th.participantIds.includes(pid)) &&
        (!relatedOrderId || th.relatedOrderId === relatedOrderId)
    );
    if (existing) return res.json({ thread: existing });

    const users = store.getState().users;
    const names = participantIds.map((pid: string) => users.find((u) => u.id === pid)?.name ?? pid);
    const thread: ChatThread = {
      id: `thr-${Date.now()}`,
      title: String(title || names.join(" & ")),
      participantIds,
      participantNames: names,
      relatedOrderId,
      unreadCount: 0,
      lastMessageAt: "Just now",
    };
    store.save((prev) => ({
      ...prev,
      threads: [thread, ...prev.threads],
    }));
    return res.status(201).json({ thread });
  });

  app.post("/api/threads/:id/messages", (req, res) => {
    const { id } = req.params;
    const { senderId, senderName, senderRole, text, attachment } = req.body ?? {};
    const thread = store.getState().threads.find((th) => th.id === id);
    if (!thread) return res.status(404).json({ error: "Thread not found." });
    if (!text && !attachment) {
      return res.status(400).json({ error: "Message text or attachment required." });
    }
    const timestamp = new Date().toTimeString().slice(0, 5);
    const msg: ChatMessage = {
      id: `msg-${Date.now()}`,
      threadId: id,
      senderId: String(senderId || "usr-system"),
      senderName: String(senderName || "Member"),
      senderRole: String(senderRole || "Member"),
      text: String(text || "").trim(),
      timestamp,
      attachment,
    };
    store.save((prev) => ({
      ...prev,
      messages: [...prev.messages, msg],
      threads: prev.threads.map((th) =>
        th.id === id ? { ...th, lastMessageAt: timestamp, unreadCount: 0 } : th
      ),
    }));
    return res.status(201).json({ message: msg });
  });

  // ---- Admin Protected Routes ----
  app.post("/api/admin/categories", requireAdmin, (req, res) => {
    const { group, name, subcategories, gstRatePct } = req.body ?? {};
    if (!group || !name) return res.status(400).json({ error: "Category group and name required." });
    const category = {
      id: `cat-${Date.now()}`,
      group,
      name: String(name).trim(),
      subcategories: Array.isArray(subcategories) ? subcategories : [],
      active: true,
      gstRatePct: gstRatePct !== undefined ? Number(gstRatePct) : 5,
      createdAt: new Date().toISOString().slice(0, 10),
    };
    store.save((prev) => ({
      ...prev,
      categories: [...prev.categories, category],
      auditLogs: [
        {
          id: `AUD-${Date.now().toString().slice(-4)}`,
          actorName: "Admin Console",
          action: `Created ${group} category`,
          target: category.name,
          details: `GST ${category.gstRatePct}%`,
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.auditLogs,
      ],
    }));
    return res.status(201).json({ category });
  });

  app.patch("/api/admin/categories/:id", requireAdmin, (req, res) => {
    const { id } = req.params;
    let updated: unknown = null;
    store.save((prev) => ({
      ...prev,
      categories: prev.categories.map((c) => {
        if (c.id !== id) return c;
        updated = { ...c, ...(req.body ?? {}) };
        return updated as typeof c;
      }),
    }));
    if (!updated) return res.status(404).json({ error: "Category not found." });
    return res.json({ category: updated });
  });

  app.patch("/api/admin/users/:id/kyc", requireAdmin, (req, res) => {
    const { id } = req.params;
    const { decision, reason } = req.body ?? {};
    let updatedUser: UserAccount | undefined;
    store.save((prev) => ({
      ...prev,
      users: prev.users.map((u) => {
        if (u.id !== id) return u;
        updatedUser = {
          ...u,
          kycVerified: decision === "Verified",
          kycStatus: decision,
          kycRejectionReason: decision === "Rejected" ? reason : undefined,
        };
        return updatedUser;
      }),
      auditLogs: [
        {
          id: `AUD-${Date.now().toString().slice(-4)}`,
          actorName: "Admin Verification Desk",
          action: `KYC ${decision}`,
          target: id,
          details: reason || `KYC marked ${decision}`,
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.auditLogs,
      ],
    }));
    if (!updatedUser) return res.status(404).json({ error: "User not found." });
    return res.json({ user: updatedUser });
  });

  app.post("/api/admin/users/:id/role", requireAdmin, (req, res) => {
    const { id } = req.params;
    const role = normalizeRoleValue(req.body?.role);
    let updatedUser: UserAccount | undefined;
    store.save((prev) => ({
      ...prev,
      users: prev.users.map((u) => {
        if (u.id !== id) return u;
        updatedUser = {
          ...u,
          roles: u.roles.includes(role) ? u.roles : [...u.roles, role],
        };
        return updatedUser;
      }),
      auditLogs: [
        {
          id: `AUD-${Date.now().toString().slice(-4)}`,
          actorName: "Admin Provisioning",
          action: `Granted ${role} Role`,
          target: id,
          details: `Authorized role provisioning applied`,
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.auditLogs,
      ],
    }));
    if (!updatedUser) return res.status(404).json({ error: "User not found." });
    return res.json({ user: updatedUser });
  });

  app.post("/api/admin/disputes/:invoiceId/resolve", requireAdmin, (req, res) => {
    const { invoiceId } = req.params;
    const { action, refundAmount, note } = req.body ?? {};
    let resolvedInvoice: PaymentInvoice | undefined;
    store.save((prev) => ({
      ...prev,
      invoices: prev.invoices.map((inv) => {
        if (inv.id !== invoiceId) return inv;
        const nextStatus =
          action === "approve_full"
            ? PaymentStatus.REFUNDED
            : action === "approve_partial"
            ? PaymentStatus.PARTIALLY_REFUNDED
            : PaymentStatus.PAID;
        resolvedInvoice = {
          ...inv,
          status: nextStatus,
          refundAmount: refundAmount !== undefined ? Number(refundAmount) : inv.refundAmount,
          refundDecisionNote: note || `Resolved by Admin (${action})`,
        };
        return resolvedInvoice;
      }),
      auditLogs: [
        {
          id: `AUD-${Date.now().toString().slice(-4)}`,
          actorName: "Admin Escrow Desk",
          action: `Dispute Resolution (${action})`,
          target: invoiceId,
          details: note || "Verified weighment slip & settled fairly",
          timestamp: new Date().toISOString().slice(0, 16).replace("T", " "),
        },
        ...prev.auditLogs,
      ],
    }));
    if (!resolvedInvoice) return res.status(404).json({ error: "Invoice not found." });
    return res.json({ invoice: resolvedInvoice });
  });

  app.post("/api/admin/announcements", requireAdmin, (req, res) => {
    const { title, message, audience = "All", createdBy = "Admin Desk" } = req.body ?? {};
    if (!title || !message) return res.status(400).json({ error: "Title and message required." });
    const announcement = {
      id: `ann-${Date.now()}`,
      title: String(title).trim(),
      message: String(message).trim(),
      audience,
      createdBy,
      createdAt: new Date().toISOString().slice(0, 16).replace("T", " "),
      active: true,
    };
    store.save((prev) => ({
      ...prev,
      announcements: [announcement, ...prev.announcements],
    }));
    return res.status(201).json({ announcement });
  });

  app.post("/api/admin/reset-demo", requireAdmin, (_req, res) => {
    const reset = store.resetToDemo();
    return res.json({ state: reset, metrics: store.getLiveMetrics() });
  });

  // ---- AI Sessions Persistence ----
  app.post("/api/ai/sessions", (req, res) => {
    const { session } = req.body ?? {};
    if (!session || !session.id) return res.status(400).json({ error: "Valid session object required." });
    store.save((prev) => ({
      ...prev,
      aiSessions: [session, ...prev.aiSessions.filter((s) => s.id !== session.id)].slice(0, 30),
    }));
    return res.status(201).json({ session });
  });

  app.delete("/api/ai/sessions/:id", (req, res) => {
    store.save((prev) => ({
      ...prev,
      aiSessions: prev.aiSessions.filter((s) => s.id !== req.params.id),
    }));
    return res.json({ deleted: true });
  });

  // ---- AI Endpoints (ChatGPT-Style General + Agriculture Multimodal + TTS) ----
  app.post("/api/ai/chat", async (req, res) => {
    try {
      const {
        message,
        history = [],
        mode = "agriculture",
        userRole = "Farmer",
        language = "English",
        region = "NTR & Krishna Districts, Andhra Pradesh",
      } = req.body ?? {};
      if (!message || typeof message !== "string") {
        return res.status(400).json({ error: "A valid prompt message is required." });
      }

      const ai = getGeminiClient();
      const formattedHistory = Array.isArray(history)
        ? history
            .slice(-10)
            .map(
              (item: { sender?: string; text?: string }) =>
                `${item.sender === "user" ? "User" : "Assistant"}: ${item.text ?? ""}`
            )
            .join("\n")
        : "";

      const systemInstruction =
        mode === "general"
          ? `You are a versatile, clear, accurate General AI Assistant embedded in AgriConnect AI. Respond in ${language}. Support general questions, calculations, spreadsheets/documents, writing, reasoning, and technical explanations with structured markdown headings, lists, and tables where helpful. Clearly distinguish estimates or uncertain facts.`
          : `You are the AgriConnect AI Agriculture & Rural Commerce Specialist Assistant. Respond in ${language}. Provide practical, safe, field-ready agronomy, soil/pest advice, livestock/dairy, aquaculture, cold-chain logistics, pricing/GST planning, or market insights tailored for ${userRole} users in ${region}. Keep answers crisp with clear markdown sections/tables and note whenever lab testing or veterinary inspection is recommended.`;

      const prompt = formattedHistory
        ? `Previous conversation:\n${formattedHistory}\n\nCurrent question (${userRole}, ${region}):\n${message}`
        : `Question from ${userRole} in ${region}:\n${message}`;

      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: prompt,
        config: { systemInstruction },
      });

      return res.json({
        reply: response.text ?? "No response generated.",
        mode,
        model: "gemini-4-hydrogen",
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "Failed to contact Gemini AI service.";
      return res.status(500).json({ error: msg });
    }
  });

  app.post("/api/ai/analyze-file", async (req, res) => {
    try {
      const {
        prompt = "Analyze the uploaded file(s), summarize key findings, extract structured tables if present, and suggest practical actions.",
        files = [],
        mode = "agriculture",
        language = "English",
        userRole = "Farmer",
        generateReport = false,
      } = req.body ?? {};

      if (!Array.isArray(files) || files.length === 0) {
        return res.status(400).json({ error: "Upload at least one supported file for analysis." });
      }

      const ai = getGeminiClient();
      const parts: Array<{ text: string } | { inlineData: { mimeType: string; data: string } }> = [];
      const extractedTextBlocks: string[] = [];

      for (const f of files.slice(0, 4)) {
        const name = String(f.name || "attachment");
        const ext = name.split(".").pop()?.toLowerCase() || "";
        const mime = String(f.mimeType || "application/octet-stream");
        const rawBase64 = String(f.base64Data || "").includes(",")
          ? String(f.base64Data).split(",")[1]
          : String(f.base64Data || "");
        if (!rawBase64) continue;
        const buffer = Buffer.from(rawBase64, "base64");

        // Gemini native multimodal types: PDF, Images, Audio, Video
        if (
          mime === "application/pdf" ||
          ext === "pdf" ||
          mime.startsWith("image/") ||
          mime.startsWith("audio/") ||
          mime.startsWith("video/")
        ) {
          parts.push({
            inlineData: {
              mimeType: ext === "pdf" ? "application/pdf" : mime,
              data: rawBase64,
            },
          });
          extractedTextBlocks.push(`Attached binary multimodal file: ${name} (${mime})`);
        } else if (["csv", "xls", "xlsx"].includes(ext) || mime.includes("spreadsheet") || mime === "text/csv") {
          const tableText = extractTextFromSpreadsheet(buffer);
          extractedTextBlocks.push(`=== Spreadsheet: ${name} ===\n${tableText || buffer.toString("utf8").slice(0, 12000)}`);
        } else if (["docx", "pptx"].includes(ext)) {
          const officeText = extractTextFromOfficeZip(buffer, ext);
          extractedTextBlocks.push(`=== Office Document: ${name} ===\n${officeText || "(Could not extract XML paragraphs cleanly)"}`);
        } else {
          // TXT, JSON, Markdown, or DOC fallback
          extractedTextBlocks.push(`=== Text Document: ${name} ===\n${buffer.toString("utf8").slice(0, 18000)}`);
        }
      }

      const reportInstruction = generateReport
        ? "Format your answer as a clean, comprehensive downloadable Markdown Report with Executive Summary, Key Extracted Metrics/Tables, Observations, and Action Checklist."
        : "Respond clearly with markdown sections, bullet points, or extracted comparison tables.";

      parts.push({
        text: `User Role: ${userRole} | Assistant Mode: ${mode} | Language: ${language}\n${reportInstruction}\n\nUser Question:\n${prompt}\n\nExtracted Document Contents:\n${extractedTextBlocks.join("\n\n")}`,
      });

      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: { parts },
      });

      const replyText = response.text ?? "No analysis output generated.";
      return res.json({
        reply: replyText,
        reportMarkdown: generateReport ? replyText : undefined,
        analyzedFileCount: files.length,
        model: "gemini-4-hydrogen",
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "File analysis failed.";
      return res.status(500).json({ error: msg });
    }
  });

  app.post("/api/ai/tts", async (req, res) => {
    try {
      const { text, voiceName = "Kore" } = req.body ?? {};
      if (!text || typeof text !== "string") {
        return res.status(400).json({ error: "Text is required for speech synthesis." });
      }
      const ai = getGeminiClient();
      const response = await ai.models.generateContent({
        model: "gemini-3.8-flash-lite-tts",
        contents: text.slice(0, 2000),
        config: {
          responseModalities: ["AUDIO"],
          speechConfig: {
            voiceConfig: {
              prebuiltVoiceConfig: { voiceName },
            },
          },
        },
      });
      const audioPart = response.candidates?.[0]?.content?.parts?.[0]?.inlineData;
      if (!audioPart?.data) {
        return res.status(502).json({ error: "TTS model returned no audio data." });
      }
      return res.json({
        audioBase64: audioPart.data,
        mimeType: audioPart.mimeType || "audio/wav",
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "TTS synthesis failed.";
      return res.status(500).json({ error: msg });
    }
  });

  app.post("/api/ai/diagnose", async (req, res) => {
    try {
      const { cropName = "Crop", symptoms = "", imageBase64, mimeType = "image/jpeg", region = "Andhra Pradesh" } =
        req.body ?? {};
      if (!symptoms && !imageBase64) {
        return res.status(400).json({ error: "Provide crop symptoms or upload a leaf/crop image for diagnosis." });
      }
      const ai = getGeminiClient();
      const parts: Array<{ text: string } | { inlineData: { mimeType: string; data: string } }> = [];
      if (imageBase64 && typeof imageBase64 === "string") {
        const cleanBase64 = imageBase64.includes(",") ? imageBase64.split(",")[1] : imageBase64;
        parts.push({ inlineData: { mimeType, data: cleanBase64 } });
      }
      parts.push({
        text: `Analyze this ${cropName} crop condition in ${region}. Reported symptoms: ${symptoms || "Visual inspection from image"}. Provide a practical agricultural diagnosis.`,
      });
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: { parts },
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              condition: { type: Type.STRING },
              severity: { type: Type.STRING },
              confidenceNote: { type: Type.STRING },
              organicRemedies: { type: Type.ARRAY, items: { type: Type.STRING } },
              targetedTreatments: { type: Type.ARRAY, items: { type: Type.STRING } },
              preventionSteps: { type: Type.ARRAY, items: { type: Type.STRING } },
            },
            required: ["condition", "severity", "confidenceNote", "organicRemedies", "targetedTreatments", "preventionSteps"],
          },
        },
      });
      return res.json(JSON.parse((response.text ?? "{}").trim()));
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "Crop diagnosis failed.";
      return res.status(500).json({ error: msg });
    }
  });

  app.post("/api/ai/plan", async (req, res) => {
    try {
      const {
        acreage = 5,
        soilType = "Alluvial / Delta Loam",
        waterSource = "Drip + Borewell",
        season = "Rabi",
        budgetInr = 65000,
        region = "NTR / Krishna District",
      } = req.body ?? {};
      const ai = getGeminiClient();
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: `Generate a practical seasonal crop plan for ${acreage} acres in ${region}. Soil: ${soilType}. Water: ${waterSource}. Season: ${season}. Budget: INR ${budgetInr}.`,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              recommendedMix: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    crop: { type: Type.STRING },
                    acresAllocated: { type: Type.NUMBER },
                    expectedYieldQuintals: { type: Type.NUMBER },
                    estimatedNetProfitInr: { type: Type.NUMBER },
                    harvestWindow: { type: Type.STRING },
                  },
                  required: ["crop", "acresAllocated", "expectedYieldQuintals", "estimatedNetProfitInr", "harvestWindow"],
                },
              },
              irrigationSchedule: { type: Type.STRING },
              soilHealthTip: { type: Type.STRING },
              riskMitigation: { type: Type.STRING },
            },
            required: ["recommendedMix", "irrigationSchedule", "soilHealthTip", "riskMitigation"],
          },
        },
      });
      return res.json(JSON.parse((response.text ?? "{}").trim()));
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "Crop planning request failed.";
      return res.status(500).json({ error: msg });
    }
  });

  app.post("/api/ai/market", async (req, res) => {
    try {
      const { commodity = "Tomatoes", marketRegion = "Vijayawada / Nunna APMC", quantityKg = 1500 } =
        req.body ?? {};
      const ai = getGeminiClient();
      const response = await ai.models.generateContent({
        model: "gemini-4-hydrogen",
        contents: `Provide market intelligence for ${quantityKg} kg of ${commodity} near ${marketRegion}. Include price outlook, sell-now vs cold-storage advice, and buyer demand drivers.`,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              estimatedPriceRangeInrPerKg: { type: Type.STRING },
              recommendation: { type: Type.STRING },
              demandTrend: { type: Type.STRING },
              keyDrivers: { type: Type.ARRAY, items: { type: Type.STRING } },
              storageAdvice: { type: Type.STRING },
            },
            required: ["estimatedPriceRangeInrPerKg", "recommendation", "demandTrend", "keyDrivers", "storageAdvice"],
          },
        },
      });
      return res.json(JSON.parse((response.text ?? "{}").trim()));
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "Market intelligence request failed.";
      return res.status(500).json({ error: msg });
    }
  });

  return { app, store };
}

async function startServer() {
  const PORT = Number(process.env.PORT || 3000);
  const { app } = createApp();

  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, "dist");
    app.use(
      "/src/assets/images",
      express.static(path.resolve(__dirname, "public", "assets", "images"))
    );
    app.use(express.static(distPath));
    app.get("*", (_req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`AgriConnect AI server listening on http://0.0.0.0:${PORT}`);
  });
}

const isEntryPoint =
  process.argv[1] && path.resolve(process.argv[1]) === path.resolve(__filename);
if (isEntryPoint) {
  startServer();
}
