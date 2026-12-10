import { beforeEach, describe, expect, it, vi } from "vitest";
import { NextRequest } from "next/server";

vi.mock("@/lib/prisma", () => ({
  prisma: {
    mention: {
      count: vi.fn(),
      findMany: vi.fn(),
      findFirst: vi.fn(),
    },
    topic: {
      findMany: vi.fn(),
    },
  },
}));

vi.mock("@/lib/config/thresholds", () => ({
  getThresholds: vi.fn(),
  saveThresholds: vi.fn(),
}));

import { prisma } from "@/lib/prisma";
import { GET as mentionsGet } from "@/app/api/mentions/route";
import { GET as topicsGet } from "@/app/api/topics/route";

describe("Public read access boundary", () => {
  const host = "localhost:3000";
  const baseUrl = `http://${host}`;

  beforeEach(() => {
    vi.clearAllMocks();
    (prisma.mention.count as any).mockResolvedValue(0);
    (prisma.mention.findMany as any).mockResolvedValue([]);
    (prisma.mention.findFirst as any).mockResolvedValue(null);
    (prisma.topic.findMany as any).mockResolvedValue([
      { nama: "KPR", aktif: true },
    ]);
  });

  it("public topic lookup returns only active topic names, not thresholds", async () => {
    const req = new NextRequest(`${baseUrl}/api/topics`, {
      method: "GET",
      headers: { host },
    });

    const res = await topicsGet(req);
    const body = await res.json();

    expect(res.status).toBe(200);
    expect(body.topics).toEqual([{ nama: "KPR", aktif: true }]);
    expect(body.thresholds).toBeUndefined();
    expect(prisma.topic.findMany).toHaveBeenCalledWith({
      where: { aktif: true },
      select: { nama: true },
      orderBy: { nama: "asc" },
    });
  });

  it("public mention lookup by ID still excludes DRAF", async () => {
    const req = new NextRequest(`${baseUrl}/api/mentions?id=draft-123`, {
      method: "GET",
      headers: { host },
    });

    const res = await mentionsGet(req);
    expect(res.status).toBe(200);
    expect(prisma.mention.findMany).toHaveBeenCalled();
    const args = (prisma.mention.findMany as any).mock.calls[0][0];
    expect(args.where.status).toEqual({ not: "DRAF" });
  });

  it("public mention query cannot request status DRAF", async () => {
    const req = new NextRequest(`${baseUrl}/api/mentions?status=DRAF`, {
      method: "GET",
      headers: { host },
    });

    const res = await mentionsGet(req);
    expect(res.status).toBe(200);
    const args = (prisma.mention.findMany as any).mock.calls[0][0];
    expect(args.where.status).toEqual({ not: "DRAF" });
  });

  it("public duplicate check does not reveal DRAF records", async () => {
    const req = new NextRequest(
      `${baseUrl}/api/mentions?checkUrl=https%3A%2F%2Fwww.threads.net%2F%40user%2Fpost%2F123`,
      { method: "GET", headers: { host } }
    );

    const res = await mentionsGet(req);
    expect(res.status).toBe(200);
    const args = (prisma.mention.findFirst as any).mock.calls[0][0];
    expect(args.where.AND[0]).toEqual({ status: { not: "DRAF" } });
  });
});
