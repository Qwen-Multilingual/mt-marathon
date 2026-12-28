# Email thread: Wenlark firmware 2.4.0 English documentation (exported 13 November 2026)

---

**From:** Fan Zhiyao (樊芷遥) <fan.zhiyao@cenli-electric.example>
**To:** translation contractor
**Date:** Tue, 3 Nov 2026 09:20 (UTC+8)
**Subject:** Wenlark 2.4.0: English for Australia and New Zealand

Hello,

Firmware 2.4.0 for the WL-H and WL-D60 chargers goes out in Australia and New Zealand with the app update on 23 November, and Quenda Charge want the English documentation in their portal the same day. The Chinese for this release will be final by the end of next week: the installation manual, the user guide, the commissioning checklist, the quick card, the app strings and push messages, the error-code table, the call centre's troubleshooting script and the subtitles for the installer training video. The handbook has a new edition dated 2 November; please work from it.

Zhiyao

---

**From:** Min Yichuan (闵绎川) <min.yichuan@cenli-electric.example>
**To:** Fan Zhiyao; translation contractor
**Date:** Tue, 10 Nov 2026 14:05 (UTC+8)
**Subject:** Re: Wenlark 2.4.0: English for Australia and New Zealand

Hi both,

The 2.4.0 strings are frozen; the file in `ui/` is the release build. A few push messages go out ahead of the release through the push console, and the rest are scheduled from release day; the status of each is in the file. Engineering's change list for 2.4.0 is in `reference/` if you need to check what a behaviour is.

Yichuan

---

**From:** Gan Zhe (甘柘), training team
**To:** Fan Zhiyao; translation contractor
**Date:** Thu, 12 Nov 2026 16:40 (UTC+8)
**Subject:** Re: Wenlark 2.4.0: English for Australia and New Zealand

Hello,

The installer training video is cut and locked. Quenda will host it with burned-in English subtitles, so please follow the text specification and keep the timings as they are.

Gan Zhe

---

**From:** Fan Zhiyao (樊芷遥) <fan.zhiyao@cenli-electric.example>
**To:** translation contractor
**Date:** Fri, 13 Nov 2026 17:30 (UTC+8)
**Subject:** 2.4.0: files final, and one change to the handbook

Hello,

All the Chinese files are final and in the usual folders, and today's correction is in the log. The brief is attached.

One change to the handbook from this release on. Quenda Charge have renamed the commercial account role in the Australian and New Zealand app: what we call 场地运营方 is shown as "site host" there. So in the app strings and the push messages, 场地运营方 (and 运营方 where it means the same role) is "site host", never "site operator". Everywhere else (the manual, the user guide, the checklist, the quick card, the error-code table, the call-centre script and the subtitles) the glossary's "site operator" stands as it is.

When Quenda's reviewer went through our last English release, what she flagged was who does what in the short texts, behaviour given without its firmware version, and figures that ended up attached to the wrong model, so please give those a second look.

Zhiyao
