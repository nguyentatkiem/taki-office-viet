import { orgProfiles, type PolicyState } from "@taki/core";
import type { CompanyProfile } from "./model";

/** Tiền tố id hồ sơ do tổ chức cấp — không trùng id hồ sơ người dùng (uuid). */
export const ORG_PREFIX = "org:";
export const isOrgProfile = (id: string | null | undefined) => !!id && id.startsWith(ORG_PREFIX);

/** Hồ sơ trong chính sách (ORG-01) → CompanyProfile chỉ đọc. Khóa lạ bị bỏ qua. */
export function orgCompanyProfiles(state: PolicyState): CompanyProfile[] {
  return orgProfiles(state).map((p) => ({
    id: ORG_PREFIX + p.id,
    version: 1,
    name: p.name ?? "",
    taxCode: p.taxCode ?? "",
    address: p.address ?? "",
    phone: p.phone ?? "",
    email: p.email ?? "",
    signer: p.signer ?? "",
    signerTitle: p.signerTitle ?? "",
    color: p.color ?? "",
    logo: null,
    updatedAt: 0,
  }));
}
