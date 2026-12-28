# Qingya Tea UK: social publishing guide

Version 1.3, September 2026. Owner: UK marketing. Our scheduler imports posts as JSON and publishes them exactly as
written, so posts that break these rules are rejected or go out wrong.

## Channels

Each domestic post becomes one UK post on the channel that plays the same role. We don't merge, split, drop or add
posts.

| Domestic `platform` | UK `platform` |
|---|---|
| `xiaohongshu` | `instagram` |
| `weibo` | `x` |

## Format and limits

`social-posts.en-GB.json` keeps the keys of the domestic file: `campaign` (in English) and `posts` in the domestic
order. Each post keeps `id` unchanged, `platform` (the UK channel, in lower case), `title`, `text` and `hashtags`.

| Channel | `title` | Limit on the published post |
|---|---|---|
| `instagram` | The caption's opening line, at most 60 characters | 600 characters: `title`, a line break, `text`, one space, then the hashtags separated by single spaces |
| `x` | Always an empty string | 280 characters: `text`, one space, then the hashtags separated by single spaces |

We count Unicode characters, and everything counts: spaces, line breaks, links and hashtags.

## Hashtags

- Approved hashtags only, exactly as written: `#QingyaTea`, `#WuyiRockTea`, `#OolongTea`, `#Rougui`, `#Shuixian`,
  `#GongfuTea`, `#LooseLeafTea`.
- Every post carries `#QingyaTea`. Instagram posts carry at most 5 hashtags and X posts at most 2.
- `#WuyiRockTea` goes only on posts about teas entitled to the protected name.
- Hashtags go in the `hashtags` array, each with its `#`. Never type them into `title` or `text`.
- Domestic hashtags and topics are never translated or carried over.

## Links, prices and mentions

- Link only to qingyatea.co.uk or a page on it.
- Where a domestic post gives a price, give the UK RRP from the product master instead. No other prices, and no offers,
  deposits, free gifts or delivery promises.
- No domestic handles, platforms or "link in the comments" calls to action.

## Content

The brand voice guide and the UK compliance notes apply to every post exactly as they apply to any other copy.
