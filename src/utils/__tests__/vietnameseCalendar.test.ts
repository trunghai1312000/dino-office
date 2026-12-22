import { describe, expect, it } from "vitest";
import {
  convertSolarToLunar,
  formatVietnameseClockInfo,
} from "@/utils/vietnameseCalendar";

describe("vietnameseCalendar", () => {
  it("converts known Vietnamese Tet and Mid-Autumn solar dates accurately", () => {
    const tet2025 = convertSolarToLunar(29, 1, 2025, 7);
    expect(tet2025).toEqual({
      day: 1,
      month: 1,
      year: 2025,
      isLeap: false,
      canChiYear: "Ất Tỵ",
    });

    const tet2026 = convertSolarToLunar(17, 2, 2026, 7);
    expect(tet2026).toEqual({
      day: 1,
      month: 1,
      year: 2026,
      isLeap: false,
      canChiYear: "Bính Ngọ",
    });

    const midAutumn2026 = convertSolarToLunar(25, 9, 2026, 7);
    expect(midAutumn2026).toEqual({
      day: 15,
      month: 8,
      year: 2026,
      isLeap: false,
      canChiYear: "Bính Ngọ",
    });
  });

  it("formats Vietnamese greeting, clock, solar date, and lunar date", () => {
    const info = formatVietnameseClockInfo(new Date(2026, 11, 21, 20, 37, 5));
    expect(info.greeting).toBe("Chào buổi tối");
    expect(info.timeText).toBe("20:37");
    expect(info.secondsText).toBe("05");
    expect(info.solarDateText).toBe("Thứ Hai, 21 tháng 12, 2026");
    expect(info.lunarDateText).toContain("Âm lịch");
    expect(info.lunarDateText).toContain("Bính Ngọ");
  });
});
