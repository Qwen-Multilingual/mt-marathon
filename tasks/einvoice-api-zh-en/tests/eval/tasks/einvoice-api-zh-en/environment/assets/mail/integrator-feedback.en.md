From: Zhou Lan, Developer Relations, Qichuan Software
To: v3.0 English documentation team
Date: September 16, 2026
Subject: Fwd: Feedback on the v2.4 English docs

Forwarding Lena's notes on the v2.4 English docs, ahead of the v3.0 translation. Please keep them in mind across all the deliverables. Lena's team integrates our API for around forty foreign-invested clients, so her points reflect what a lot of integrators run into.

Zhou Lan

---------- Forwarded message ----------
From: Lena Vogt, Integration Lead, Brightwater Systems
To: Zhou Lan
Date: September 9, 2026
Subject: Feedback on the v2.4 English docs

Hi Lan,

As promised, here is what my team noted while building against v2.4. None of it was a blocker, but each point cost us time, and a couple cost us bad invoices in testing.

1. Limits and boundaries. Some limits and boundaries in the English drifted from the API's behavior between versions. We code our validation straight from your docs, so we got edge cases wrong.
2. Error messages. Some messages quoted in the guide were not the strings the API actually returns, so our support staff could not find them when users sent screenshots. Some messages were also cut off in your ERP's notification banner.
3. Names drifting. The same thing was sometimes called by different names in the guide, the catalog and the API reference, and after field renames a few passages in the prose still used the old field names.
4. Missing conditions. Where an error resolution or a slide had been shortened, conditions were sometimes lost: who has to act, by when, and in which situations a rule applies. Those are exactly the details we need.
5. Webinar material. We watch the recordings later, and the posted decks' notes are what we work from. Last time the notes left out some of the presenter's steps, and the support number we were given could not be dialed from our office in Munich.
6. Chinese tax concepts. Several of my developers had never met red-letter invoices before. A short explanation where a concept first comes up would have saved a lot of questions.

Looking forward to v3.0.

Best regards,
Lena
